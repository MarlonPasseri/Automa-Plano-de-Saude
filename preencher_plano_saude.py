from __future__ import annotations

import argparse
import csv
import datetime as dt
import difflib
import re
import sys
import unicodedata
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable

LOCAL_VENDOR = Path(__file__).with_name(".vendor")
if LOCAL_VENDOR.exists():
    sys.path.insert(0, str(LOCAL_VENDOR))

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font
    from openpyxl.utils.datetime import from_excel
    from openpyxl.workbook.properties import CalcProperties
    from pypdf import PdfReader
except ModuleNotFoundError as exc:
    missing = exc.name or "dependencia"
    print(
        "Dependencia ausente: "
        f"{missing}. Instale com: pip install openpyxl pypdf",
        file=sys.stderr,
    )
    raise SystemExit(1) from exc

from plano_saude.models import (
    ProcessingOptions as SharedProcessingOptions,
    ProcessingResult as SharedProcessingResult,
)
from plano_saude.processing import (
    run_processing as shared_run_processing,
    suggest_output_path as shared_suggest_output_path,
)


RATEIO_HEADERS = (
    "ID",
    "ID COLABORADOR",
    "NOME COLABORADOR",
    "MES",
    "HORAS MES",
    "GP",
    "HORAS TRABALHADAS",
    "PROPORCAO DE HORA",
    "VALOR PLANO",
    "VALOR FINAL",
)

STOPWORDS = {
    "DA",
    "DE",
    "DO",
    "DAS",
    "DOS",
    "E",
    "DI",
    "DU",
    "DEL",
    "LA",
    "LE",
    "VON",
    "VAN",
    "FILHO",
    "JUNIOR",
}

SULAMERICA_PLAN_WORDS = {
    "NACIONAL",
    "CLASSICO",
    "DIRETO",
    "ESPECIAL",
    "EXECUTIVO",
    "EXATO",
    "MAXI",
    "MASTER",
    "PLUS",
    "PREMIUM",
    "REGIONAL",
    "BASICO",
    "BASICA",
    "100",
    "200",
    "300",
    "400",
    "500",
}

BRADESCO_MEMBER_RE = re.compile(
    r"^(?P<cert>\d+/\d{2})\s+"
    r"(?P<name>.+?)\s+"
    r"(?P<birth>\d{2}/\d{2}/\d{4})\s+"
    r".*?"
    r"(?P<competence>\d{2}/\d{4})\s+"
    r"(?P<premium>[\d.]+,\d{2})\s+0,00(?:MAS|FEM)?$"
)

SULAMERICA_MEMBER_RE = re.compile(
    r"^(?P<ident>\d+)\s+"
    r"(?P<name_block>.+?)\s+"
    r"(?P<cpf>\d{3}\.\d{3}\.\d{3}-\d{2})\s+"
    r"(?P<functional>\d+)\s+"
    r"(?P<birth>\d{2}/\d{2}/\d{4})\s+"
    r"(?P<age>\d+)\s+"
    r"(?P<kinship>\S+)\s+"
    r"(?P<start>\d{2}/\d{2}/\d{4})\s+R\$\s*"
    r"(?P<premium>[\d.,]+)\s*$"
)

TOTAL_FAMILY_RE = re.compile(r"^Total da Familia:\s*R\$\s*(?P<total>[\d.,]+)$", re.I)
COMPETENCE_MM_YYYY_RE = re.compile(r"(\d{2}/\d{4})")
COMPETENCE_RANGE_RE = re.compile(
    r"Compet[ea]n[ct]ia:\s*\d{2}/\d{2}/\d{4}\s*[Aa]\s*(\d{2}/\d{2}/\d{4})",
    re.I,
)
PERIODO_RE = re.compile(
    r"Per[ii]odo de Compet[ea]ncia:\s*\d{2}/\d{2}/\d{4}\s*a\s*(\d{2}/\d{2}/\d{4})",
    re.I,
)


@dataclass
class PlanRecord:
    provider: str
    competence: dt.date
    source_pdf: str
    family_key: str
    family_reference: str
    beneficiary_name: str
    individual_value: float
    family_value: float

    @property
    def beneficiary_tokens(self) -> frozenset[str]:
        return frozenset(name_tokens(self.beneficiary_name))

    @property
    def family_reference_tokens(self) -> frozenset[str]:
        return frozenset(name_tokens(self.family_reference))

    @property
    def match_tokens(self) -> frozenset[str]:
        return self.beneficiary_tokens | self.family_reference_tokens


@dataclass
class MatchResult:
    status: str
    value: float | None = None
    providers: str = ""
    matched_names: str = ""
    source_files: str = ""
    note: str = ""


@dataclass
class ProcessingOptions:
    pdf_root: Path
    output: Path
    template: Path | None = None
    aliases: Path | None = None


@dataclass
class ProcessingResult:
    output_path: Path
    record_count: int
    pdf_count: int
    warnings: list[str]
    updated_rows: int = 0
    target_rows: int = 0
    used_template: bool = False


def strip_accents(text: str) -> str:
    normalized = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in normalized if not unicodedata.combining(ch))


def normalize_spaces(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def normalize_name(text: str) -> str:
    return normalize_spaces(strip_accents(text or "")).upper()


def normalize_header(text: object) -> str:
    raw = normalize_name(str(text or ""))
    return raw.replace("A", "A")


def name_tokens(text: str) -> tuple[str, ...]:
    tokens = re.findall(r"[A-Z0-9]+", normalize_name(text))
    return tuple(tok for tok in tokens if len(tok) > 1 and tok not in STOPWORDS)


def parse_money(raw: str) -> float:
    return float(raw.replace(".", "").replace(",", "."))


def month_from_mm_yyyy(raw: str) -> dt.date:
    month, year = raw.split("/")
    return dt.date(int(year), int(month), 1)


def month_from_range(raw: str) -> dt.date:
    day, month, year = raw.split("/")
    return dt.date(int(year), int(month), 1)


def month_key(value: dt.date) -> tuple[int, int]:
    return value.year, value.month


def normalize_for_matching(text: str) -> str:
    return normalize_name(text)


def emit_log(logger: Callable[[str], None] | None, message: str) -> None:
    if logger is not None:
        logger(message)


def excel_month(value: object) -> dt.date | None:
    if value is None:
        return None
    if isinstance(value, dt.datetime):
        return dt.date(value.year, value.month, 1)
    if isinstance(value, dt.date):
        return dt.date(value.year, value.month, 1)
    if isinstance(value, (int, float)):
        converted = from_excel(value)
        if isinstance(converted, dt.datetime):
            return dt.date(converted.year, converted.month, 1)
        if isinstance(converted, dt.date):
            return dt.date(converted.year, converted.month, 1)
    if isinstance(value, str):
        value = value.strip()
        mm_yyyy = COMPETENCE_MM_YYYY_RE.fullmatch(value)
        if mm_yyyy:
            return month_from_mm_yyyy(mm_yyyy.group(1))
        full_date = re.fullmatch(r"\d{2}/\d{2}/\d{4}", value)
        if full_date:
            return month_from_range(value)
    return None


def detect_provider(first_pages_text: str) -> str | None:
    upper = normalize_name(first_pages_text)
    if "BRADESCO SAUDE - FATURA TECNICA" in upper:
        return "BRADESCO"
    if "SUL AMERICA" in upper or "RELACAO DE SEGURADOS ATIVOS" in upper:
        return "SULAMERICA"
    return None


def read_pages(pdf_path: Path) -> list[str]:
    reader = PdfReader(str(pdf_path))
    return [page.extract_text() or "" for page in reader.pages]


def parse_bradesco(pdf_path: Path, pages: Iterable[str]) -> list[PlanRecord]:
    grouped: dict[tuple[dt.date, str, str], list[dict[str, object]]] = defaultdict(list)
    seen_rows: set[tuple[str, str, str, str, float]] = set()
    current_subfatura = "0000"

    for page_text in pages:
        header_match = re.search(r"(?m)^\s*(\d{4})\s*-\s*(.+?)\s+876\b", page_text)
        if header_match:
            current_subfatura = header_match.group(1)

        for raw_line in page_text.splitlines():
            line = normalize_spaces(raw_line)
            if not re.match(r"^\d+/\d{2}\s+", line):
                continue
            match = BRADESCO_MEMBER_RE.match(line)
            if not match:
                continue

            competence = month_from_mm_yyyy(match.group("competence"))
            cert_full = match.group("cert")
            cert_base, suffix = cert_full.split("/")
            beneficiary = normalize_spaces(match.group("name"))
            individual_value = parse_money(match.group("premium"))
            dedupe_key = (
                str(competence),
                current_subfatura,
                cert_full,
                normalize_name(beneficiary),
                individual_value,
            )
            if dedupe_key in seen_rows:
                continue
            seen_rows.add(dedupe_key)
            grouped[(competence, current_subfatura, cert_base)].append(
                {
                    "beneficiary": beneficiary,
                    "suffix": suffix,
                    "individual_value": individual_value,
                }
            )

    records: list[PlanRecord] = []
    for (competence, subfatura, cert_base), members in grouped.items():
        family_total = round(sum(float(member["individual_value"]) for member in members), 2)
        titular = next(
            (
                str(member["beneficiary"])
                for member in members
                if str(member["suffix"]) == "00"
            ),
            str(members[0]["beneficiary"]),
        )
        family_key = f"{subfatura}:{cert_base}"
        for member in members:
            records.append(
                PlanRecord(
                    provider="BRADESCO",
                    competence=competence,
                    source_pdf=str(pdf_path),
                    family_key=family_key,
                    family_reference=titular,
                    beneficiary_name=str(member["beneficiary"]),
                    individual_value=float(member["individual_value"]),
                    family_value=family_total,
                )
            )
    return records


def cleanup_sulamerica_name(name_block: str) -> str:
    tokens = normalize_spaces(name_block).split()
    if tokens and re.match(r"^\d{5}-", tokens[0]):
        tokens = tokens[1:]
    while tokens and (tokens[0].isdigit() or tokens[0] in SULAMERICA_PLAN_WORDS):
        tokens = tokens[1:]
    return " ".join(tokens) if tokens else normalize_spaces(name_block)


def extract_competence_from_path(pdf_path: Path) -> dt.date | None:
    pattern = re.compile(r"(?<!\d)(?P<yy>\d{2})[-_](?P<mm>\d{2})(?!\d)")
    candidates = [pdf_path.stem, *[part for part in reversed(pdf_path.parts)]]
    for candidate in candidates:
        match = pattern.search(str(candidate))
        if match:
            year = 2000 + int(match.group("yy"))
            month = int(match.group("mm"))
            if 1 <= month <= 12:
                return dt.date(year, month, 1)
    return None


def detect_sulamerica_competence(pdf_path: Path, pages: Iterable[str]) -> dt.date | None:
    for text in pages:
        normalized_text = normalize_for_matching(text)
        match = COMPETENCE_RANGE_RE.search(normalized_text)
        if match:
            return month_from_range(match.group(1))
        match = PERIODO_RE.search(normalized_text)
        if match:
            return month_from_range(match.group(1))
    for text in pages:
        normalized_text = normalize_for_matching(text)
        match = re.search(r"COMPETENCIA.*?(\d{2}/\d{4})", normalized_text, re.I)
        if match:
            return month_from_mm_yyyy(match.group(1))
    return extract_competence_from_path(pdf_path)


def parse_sulamerica(pdf_path: Path, pages: Iterable[str]) -> list[PlanRecord]:
    pages = list(pages)
    competence = detect_sulamerica_competence(pdf_path, pages)
    if competence is None:
        raise ValueError(f"Nao foi possivel identificar a competencia em {pdf_path}")

    records: list[PlanRecord] = []
    current_members: list[dict[str, object]] = []
    seen_rows: set[tuple[str, str, str, float]] = set()

    for page_text in pages:
        for raw_line in page_text.splitlines():
            line = normalize_spaces(raw_line)
            if not line:
                continue

            total_match = TOTAL_FAMILY_RE.match(line)
            if total_match and current_members:
                family_total = parse_money(total_match.group("total"))
                family_reference = next(
                    (
                        str(member["beneficiary"])
                        for member in current_members
                        if str(member["kinship"]).startswith("TITULAR")
                    ),
                    str(current_members[0]["beneficiary"]),
                )
                family_key = str(current_members[0]["family_key"])
                for member in current_members:
                    records.append(
                        PlanRecord(
                            provider="SULAMERICA",
                            competence=competence,
                            source_pdf=str(pdf_path),
                            family_key=family_key,
                            family_reference=family_reference,
                            beneficiary_name=str(member["beneficiary"]),
                            individual_value=float(member["individual_value"]),
                            family_value=family_total,
                        )
                    )
                current_members = []
                continue

            member_match = SULAMERICA_MEMBER_RE.match(line)
            if not member_match:
                continue

            name_block = member_match.group("name_block")
            beneficiary = cleanup_sulamerica_name(name_block)
            individual_value = parse_money(member_match.group("premium"))
            functional_id = member_match.group("functional")
            dedupe_key = (
                str(competence),
                functional_id,
                normalize_name(beneficiary),
                individual_value,
            )
            if dedupe_key in seen_rows:
                continue
            seen_rows.add(dedupe_key)
            current_members.append(
                {
                    "beneficiary": beneficiary,
                    "kinship": member_match.group("kinship"),
                    "individual_value": individual_value,
                    "family_key": functional_id,
                }
            )

    return records


def extract_plan_records(
    pdf_root: Path,
    logger: Callable[[str], None] | None = None,
) -> tuple[list[PlanRecord], list[str], int]:
    all_records: list[PlanRecord] = []
    warnings: list[str] = []
    pdf_files = sorted(pdf_root.rglob("*.pdf"))
    if not pdf_files:
        raise FileNotFoundError(f"Nenhum PDF encontrado em {pdf_root}")

    emit_log(logger, f"{len(pdf_files)} PDF(s) encontrado(s) em {pdf_root}")

    for index, pdf_path in enumerate(pdf_files, start=1):
        emit_log(logger, f"[{index}/{len(pdf_files)}] Lendo {pdf_path.name}")
        try:
            pages = read_pages(pdf_path)
            provider = detect_provider("\n".join(pages[:3]))
            if provider == "BRADESCO":
                records = parse_bradesco(pdf_path, pages)
            elif provider == "SULAMERICA":
                records = parse_sulamerica(pdf_path, pages)
            else:
                warnings.append(f"PDF ignorado (layout nao reconhecido): {pdf_path}")
                continue

            if not records:
                warnings.append(f"PDF lido, mas sem registros extraidos: {pdf_path}")
                continue
            all_records.extend(records)
        except Exception as exc:  # noqa: BLE001
            warnings.append(f"Falha ao processar {pdf_path}: {exc}")

    return all_records, warnings, len(pdf_files)


def load_aliases(path: Path | None) -> dict[str, str]:
    if path is None:
        return {}

    aliases: dict[str, str] = {}
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        lowered = {field.lower(): field for field in (reader.fieldnames or [])}
        left_field = lowered.get("nome_planilha") or lowered.get("planilha") or lowered.get("nome_excel")
        right_field = lowered.get("nome_pdf") or lowered.get("pdf") or lowered.get("nome_beneficiario")
        if not left_field or not right_field:
            raise ValueError(
                "CSV de aliases deve conter colunas nome_planilha e nome_pdf"
            )
        for row in reader:
            left = normalize_spaces(row.get(left_field, ""))
            right = normalize_spaces(row.get(right_field, ""))
            if left and right:
                aliases[normalize_name(left)] = right
    return aliases


def token_similarity(left: str, right: str) -> float:
    if left == right:
        return 1.0
    if len(left) >= 4 and (left in right or right in left):
        return max(0.8, 0.95 - (abs(len(left) - len(right)) * 0.05))
    return difflib.SequenceMatcher(None, left, right).ratio()


def contiguous_prefix_bonus(query_tokens: tuple[str, ...], candidate_tokens: tuple[str, ...]) -> int:
    bonus = 0
    for query_token, candidate_token in zip(query_tokens, candidate_tokens):
        similarity = token_similarity(query_token, candidate_token)
        if similarity < 0.78:
            break
        bonus += int(similarity * 45)
    return bonus


def score_candidate(query_tokens: tuple[str, ...], query_name: str, record: PlanRecord) -> int | None:
    candidate_tokens = tuple(
        dict.fromkeys(name_tokens(record.beneficiary_name) + name_tokens(record.family_reference))
    )
    if not query_tokens:
        return None
    if not candidate_tokens:
        return None
    candidate_token_set = set(candidate_tokens)
    beneficiary_name = normalize_name(record.beneficiary_name)
    family_name = normalize_name(record.family_reference)
    query_normalized = normalize_name(query_name)

    exact_subset = set(query_tokens).issubset(candidate_token_set)
    similarities = [
        max(token_similarity(query_token, candidate_token) for candidate_token in candidate_tokens)
        for query_token in query_tokens
    ]
    min_similarity = min(similarities)
    average_similarity = sum(similarities) / len(similarities)
    exact_matches = sum(1 for similarity in similarities if similarity >= 0.999)
    strong_matches = sum(1 for similarity in similarities if similarity >= 0.84)
    full_ratio = difflib.SequenceMatcher(None, query_normalized, beneficiary_name).ratio()

    ordered_bonus = 0
    if beneficiary_name == query_normalized:
        ordered_bonus += 300
    elif beneficiary_name.startswith(query_normalized):
        ordered_bonus += 220
    elif query_normalized in beneficiary_name:
        ordered_bonus += 150
    elif family_name.startswith(query_normalized):
        ordered_bonus += 120
    elif query_normalized in family_name:
        ordered_bonus += 80

    prefix_bonus = contiguous_prefix_bonus(query_tokens, name_tokens(record.beneficiary_name))
    if exact_subset:
        return (
            820
            + ordered_bonus
            + prefix_bonus
            + int(average_similarity * 60)
            + (exact_matches * 15)
            - max(0, len(candidate_tokens) - len(query_tokens)) * 2
        )

    if (
        len(query_tokens) >= 2
        and min_similarity >= 0.74
        and average_similarity >= 0.87
        and strong_matches >= len(query_tokens) - 1
    ):
        return 620 + ordered_bonus + prefix_bonus + int(average_similarity * 140) + int(full_ratio * 50)

    if (
        len(query_tokens) == 1
        and max(similarities) >= 0.9
    ):
        return 560 + ordered_bonus + int(max(similarities) * 120)

    if (
        query_tokens[0] in candidate_token_set
        and len(query_tokens) >= 2
        and average_similarity >= 0.68
        and strong_matches >= 1
        and full_ratio >= 0.56
    ):
        return 480 + ordered_bonus + int(average_similarity * 130) + int(full_ratio * 70)

    return None


class PlanLookup:
    def __init__(self, records: Iterable[PlanRecord], aliases: dict[str, str] | None = None) -> None:
        self.aliases = aliases or {}
        self.records_by_month: dict[tuple[int, int], list[PlanRecord]] = defaultdict(list)
        for record in records:
            self.records_by_month[month_key(record.competence)].append(record)

    @property
    def available_months(self) -> set[tuple[int, int]]:
        return set(self.records_by_month.keys())

    def match(self, workbook_name: str, competence: dt.date) -> MatchResult:
        alias = self.aliases.get(normalize_name(workbook_name))
        search_name = alias or workbook_name
        tokens = name_tokens(search_name)
        if not tokens:
            return MatchResult(status="sem_nome", note="Nome vazio ou invalido")

        records = self.records_by_month.get(month_key(competence), [])
        family_matches: dict[tuple[str, str], list[tuple[int, PlanRecord]]] = defaultdict(list)

        for record in records:
            score = score_candidate(tokens, search_name, record)
            if score is not None:
                family_matches[(record.provider, record.family_key)].append((score, record))

        if not family_matches:
            return MatchResult(status="nao_encontrado")

        family_scores = {
            key: max(score for score, _ in values)
            for key, values in family_matches.items()
        }
        top_score = max(family_scores.values())
        top_families = [key for key, score in family_scores.items() if score == top_score]

        if len(top_families) == 1:
            return self._build_match_result(family_matches, top_families)

        best_names = {
            normalize_name(
                max(family_matches[key], key=lambda item: item[0])[1].beneficiary_name
            )
            for key in top_families
        }
        if len(best_names) == 1:
            return self._build_match_result(family_matches, top_families)

        note_parts = []
        for key in top_families:
            best_record = max(family_matches[key], key=lambda item: item[0])[1]
            note_parts.append(
                f"{best_record.beneficiary_name} ({best_record.provider}, {best_record.family_value:.2f})"
            )
        return MatchResult(
            status="ambiguo",
            note=" | ".join(note_parts),
        )

    @staticmethod
    def _build_match_result(
        family_matches: dict[tuple[str, str], list[tuple[int, PlanRecord]]],
        family_keys: list[tuple[str, str]],
    ) -> MatchResult:
        selected_records: list[PlanRecord] = []
        seen_families: set[tuple[str, str]] = set()
        for family_key in family_keys:
            if family_key in seen_families:
                continue
            seen_families.add(family_key)
            representative = max(family_matches[family_key], key=lambda item: item[0])[1]
            selected_records.append(representative)

        total_value = round(sum(record.family_value for record in selected_records), 2)
        providers = ", ".join(sorted({record.provider for record in selected_records}))
        names = ", ".join(sorted({record.beneficiary_name for record in selected_records}))
        files = ", ".join(sorted({record.source_pdf for record in selected_records}))
        return MatchResult(
            status="ok",
            value=total_value,
            providers=providers,
            matched_names=names,
            source_files=files,
        )


def looks_like_rateio_sheet(worksheet) -> bool:
    headers = {
        column: normalize_name(str(worksheet.cell(row=1, column=column).value or ""))
        for column in range(1, 11)
    }
    required = {
        1: "ID",
        2: "ID COLABORADOR",
        4: "MES",
        5: "HORAS MES",
        6: "GP",
        7: "HORAS TRABALHADAS",
        8: "PROPORCAO DE HORA",
        9: "VALOR PLANO",
        10: "VALOR FINAL",
    }
    if any(headers[column] != expected for column, expected in required.items()):
        return False
    return headers[3] in {"", "NOME COLABORADOR"}


def write_values_sheet(workbook, records: list[PlanRecord]) -> None:
    if "ValoresPlanos" in workbook.sheetnames:
        del workbook["ValoresPlanos"]
    ws = workbook.create_sheet("ValoresPlanos")
    ws.append(
        [
            "Competencia",
            "Operadora",
            "Grupo Familiar",
            "Referencia da Familia",
            "Beneficiario",
            "Valor Individual",
            "Valor Familia",
            "Arquivo PDF",
        ]
    )
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for record in sorted(
        records,
        key=lambda item: (
            item.competence,
            item.provider,
            item.family_key,
            normalize_name(item.beneficiary_name),
        ),
    ):
        ws.append(
            [
                record.competence,
                record.provider,
                record.family_key,
                record.family_reference,
                record.beneficiary_name,
                record.individual_value,
                record.family_value,
                record.source_pdf,
            ]
        )

    for row in ws.iter_rows(min_row=2):
        row[0].number_format = "mm/yyyy"
        row[5].number_format = 'R$ #,##0.00'
        row[6].number_format = 'R$ #,##0.00'
    ws.freeze_panes = "A2"


def write_family_sheet(workbook, records: list[PlanRecord]) -> None:
    if "FamiliasPlanos" in workbook.sheetnames:
        del workbook["FamiliasPlanos"]
    ws = workbook.create_sheet("FamiliasPlanos")
    ws.append(
        [
            "Competencia",
            "Operadora",
            "Grupo Familiar",
            "Referencia da Familia",
            "Valor Familia",
            "Arquivo PDF",
        ]
    )
    for cell in ws[1]:
        cell.font = Font(bold=True)

    seen: set[tuple[dt.date, str, str]] = set()
    for record in sorted(records, key=lambda item: (item.competence, item.provider, item.family_key)):
        dedupe_key = (record.competence, record.provider, record.family_key)
        if dedupe_key in seen:
            continue
        seen.add(dedupe_key)
        ws.append(
            [
                record.competence,
                record.provider,
                record.family_key,
                record.family_reference,
                record.family_value,
                record.source_pdf,
            ]
        )

    for row in ws.iter_rows(min_row=2):
        row[0].number_format = "mm/yyyy"
        row[4].number_format = 'R$ #,##0.00'
    ws.freeze_panes = "A2"


def write_conference_sheet(workbook, rows: list[list[object]]) -> None:
    if "ConferenciaPlanos" in workbook.sheetnames:
        del workbook["ConferenciaPlanos"]
    ws = workbook.create_sheet("ConferenciaPlanos")
    ws.append(
        [
            "Aba",
            "Linha",
            "Competencia",
            "Nome na planilha",
            "Status",
            "Valor encontrado",
            "Operadora",
            "Nome(s) usado(s)",
            "Arquivo(s)",
            "Observacao",
        ]
    )
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for row in rows:
        ws.append(row)
    for row in ws.iter_rows(min_row=2):
        if isinstance(row[2].value, (dt.date, dt.datetime)):
            row[2].number_format = "mm/yyyy"
        if isinstance(row[5].value, (int, float)):
            row[5].number_format = 'R$ #,##0.00'
    ws.freeze_panes = "A2"


def update_template_workbook(
    template_path: Path,
    output_path: Path,
    lookup: PlanLookup,
    extracted_records: list[PlanRecord],
) -> tuple[int, int]:
    workbook = load_workbook(template_path)
    workbook.calculation = CalcProperties(
        calcMode="auto",
        fullCalcOnLoad=True,
        forceFullCalc=True,
    )
    available_months = lookup.available_months
    updated_rows = 0
    target_rows = 0
    conference_rows: list[list[object]] = []

    for worksheet in workbook.worksheets:
        if not looks_like_rateio_sheet(worksheet):
            continue

        for row_number in range(2, worksheet.max_row + 1):
            workbook_name = worksheet.cell(row=row_number, column=3).value
            competence_value = worksheet.cell(row=row_number, column=4).value
            if not workbook_name or not competence_value:
                continue

            competence = excel_month(competence_value)
            if competence is None:
                continue
            if month_key(competence) not in available_months:
                continue

            target_rows += 1
            match = lookup.match(str(workbook_name), competence)
            if match.status == "ok" and match.value is not None:
                updated_rows += 1
                worksheet.cell(row=row_number, column=9, value=match.value)
                worksheet.cell(
                    row=row_number,
                    column=10,
                    value=f'=IF(AND(ISNUMBER(I{row_number}),ISNUMBER(H{row_number})),I{row_number}*H{row_number},"")',
                )
                worksheet.cell(row=row_number, column=9).number_format = 'R$ #,##0.00'
                worksheet.cell(row=row_number, column=10).number_format = 'R$ #,##0.00'

            conference_rows.append(
                [
                    worksheet.title,
                    row_number,
                    competence,
                    str(workbook_name),
                    match.status,
                    match.value,
                    match.providers,
                    match.matched_names,
                    match.source_files,
                    match.note,
                ]
            )

    write_values_sheet(workbook, extracted_records)
    write_family_sheet(workbook, extracted_records)
    write_conference_sheet(workbook, conference_rows)
    workbook.save(output_path)
    return updated_rows, target_rows


def create_summary_workbook(output_path: Path, extracted_records: list[PlanRecord]) -> None:
    workbook = Workbook()
    workbook.calculation = CalcProperties(
        calcMode="auto",
        fullCalcOnLoad=True,
        forceFullCalc=True,
    )
    default_sheet = workbook.active
    workbook.remove(default_sheet)
    write_values_sheet(workbook, extracted_records)
    write_family_sheet(workbook, extracted_records)
    workbook.save(output_path)


def validate_processing_options(options: ProcessingOptions) -> ProcessingOptions:
    pdf_root = options.pdf_root.expanduser()
    output = options.output.expanduser()
    template = options.template.expanduser() if options.template else None
    aliases = options.aliases.expanduser() if options.aliases else None

    if not pdf_root.exists() or not pdf_root.is_dir():
        raise FileNotFoundError(f"Pasta de PDFs nao encontrada: {pdf_root}")
    if template and (not template.exists() or not template.is_file()):
        raise FileNotFoundError(f"Planilha modelo nao encontrada: {template}")
    if aliases and (not aliases.exists() or not aliases.is_file()):
        raise FileNotFoundError(f"Arquivo de aliases nao encontrado: {aliases}")
    if output.suffix.lower() != ".xlsx":
        raise ValueError("O arquivo de saida deve terminar com .xlsx")

    return ProcessingOptions(
        pdf_root=pdf_root,
        output=output,
        template=template,
        aliases=aliases,
    )


def run_processing(
    options: ProcessingOptions,
    logger: Callable[[str], None] | None = None,
) -> ProcessingResult:
    options = validate_processing_options(options)
    emit_log(logger, f"Pasta de PDFs: {options.pdf_root}")
    if options.template:
        emit_log(logger, f"Planilha modelo: {options.template}")
    else:
        emit_log(logger, "Modo resumo: gerando apenas consolidacao dos valores extraidos")
    if options.aliases:
        emit_log(logger, f"CSV de aliases: {options.aliases}")

    aliases = load_aliases(options.aliases)
    if aliases:
        emit_log(logger, f"{len(aliases)} alias(es) carregado(s)")

    records, warnings, pdf_count = extract_plan_records(options.pdf_root, logger=logger)
    if not records:
        details = "\n".join(f"- {warning}" for warning in warnings)
        message = "Nenhum registro de plano foi extraido."
        if details:
            message = f"{message}\n{details}"
        raise ValueError(message)

    emit_log(logger, f"{len(records)} registro(s) extraido(s) com sucesso")
    lookup = PlanLookup(records, aliases=aliases)
    options.output.parent.mkdir(parents=True, exist_ok=True)

    if options.template:
        emit_log(logger, "Preenchendo planilha modelo...")
        updated_rows, target_rows = update_template_workbook(
            template_path=options.template,
            output_path=options.output,
            lookup=lookup,
            extracted_records=records,
        )
        emit_log(logger, f"Arquivo salvo em: {options.output}")
        emit_log(logger, f"Linhas candidatas na planilha: {target_rows}")
        emit_log(logger, f"Linhas atualizadas com valor de plano: {updated_rows}")
        result = ProcessingResult(
            output_path=options.output,
            record_count=len(records),
            pdf_count=pdf_count,
            warnings=warnings,
            updated_rows=updated_rows,
            target_rows=target_rows,
            used_template=True,
        )
    else:
        emit_log(logger, "Gerando resumo consolidado...")
        create_summary_workbook(options.output, records)
        emit_log(logger, f"Resumo salvo em: {options.output}")
        result = ProcessingResult(
            output_path=options.output,
            record_count=len(records),
            pdf_count=pdf_count,
            warnings=warnings,
            used_template=False,
        )

    if warnings:
        emit_log(logger, "")
        emit_log(logger, "Avisos:")
        for warning in warnings:
            emit_log(logger, f"- {warning}")

    return result


def suggest_output_path(
    pdf_root: Path | None,
    template: Path | None,
    use_template: bool,
) -> Path | None:
    if use_template and template:
        return template.with_name(f"{template.stem}_preenchido.xlsx")
    if pdf_root:
        return pdf_root / "resumo_plano_saude.xlsx"
    return None


def launch_gui_legacy() -> int:
    import queue
    import threading
    import traceback
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext, ttk

    root = tk.Tk()
    root.title("Plano de Saude por PDF")
    root.geometry("920x700")
    root.minsize(860, 620)

    style = ttk.Style(root)
    if "vista" in style.theme_names():
        style.theme_use("vista")

    container = ttk.Frame(root, padding=18)
    container.pack(fill="both", expand=True)

    ttk.Label(
        container,
        text="Plano de Saude por PDF",
        font=("Segoe UI Semibold", 17),
    ).pack(anchor="w")
    ttk.Label(
        container,
        text=(
            "Selecione a pasta com os PDFs, escolha a planilha modelo se quiser "
            "preenchimento automatico e acompanhe a execucao pelo log abaixo."
        ),
        wraplength=820,
        justify="left",
    ).pack(anchor="w", pady=(4, 14))

    mode_var = tk.StringVar(value="template")
    pdf_root_var = tk.StringVar()
    template_var = tk.StringVar()
    output_var = tk.StringVar()
    aliases_var = tk.StringVar()
    status_var = tk.StringVar(value="Pronto para executar")
    result_var = tk.StringVar(
        value="Escolha os arquivos e clique em Executar automacao."
    )

    message_queue: queue.Queue[tuple[str, object]] = queue.Queue()
    is_running = False
    controls: list[tk.Widget] = []

    mode_frame = ttk.LabelFrame(container, text="Modo de execucao", padding=12)
    mode_frame.pack(fill="x")

    template_radio = ttk.Radiobutton(
        mode_frame,
        text="Preencher planilha modelo",
        variable=mode_var,
        value="template",
    )
    template_radio.grid(row=0, column=0, sticky="w", padx=(0, 18))
    summary_radio = ttk.Radiobutton(
        mode_frame,
        text="Gerar apenas resumo consolidado",
        variable=mode_var,
        value="summary",
    )
    summary_radio.grid(row=0, column=1, sticky="w")
    controls.extend([template_radio, summary_radio])

    form_frame = ttk.LabelFrame(container, text="Arquivos", padding=12)
    form_frame.pack(fill="x", pady=(14, 14))
    form_frame.columnconfigure(1, weight=1)

    def maybe_fill_output() -> None:
        if output_var.get().strip():
            return
        pdf_root = Path(pdf_root_var.get()) if pdf_root_var.get().strip() else None
        template = Path(template_var.get()) if template_var.get().strip() else None
        suggestion = suggest_output_path(
            pdf_root=pdf_root,
            template=template,
            use_template=(mode_var.get() == "template"),
        )
        if suggestion is not None:
            output_var.set(str(suggestion))

    def browse_pdf_root() -> None:
        selected = filedialog.askdirectory(
            title="Selecione a pasta raiz com os PDFs",
            initialdir=str(Path.home()),
        )
        if selected:
            pdf_root_var.set(selected)
            maybe_fill_output()

    def browse_template() -> None:
        selected = filedialog.askopenfilename(
            title="Selecione a planilha modelo",
            filetypes=[("Planilhas Excel", "*.xlsx"), ("Todos os arquivos", "*.*")],
            initialdir=str(Path.home()),
        )
        if selected:
            template_var.set(selected)
            maybe_fill_output()

    def browse_aliases() -> None:
        selected = filedialog.askopenfilename(
            title="Selecione o CSV de aliases",
            filetypes=[("Arquivo CSV", "*.csv"), ("Todos os arquivos", "*.*")],
            initialdir=str(Path.home()),
        )
        if selected:
            aliases_var.set(selected)

    def browse_output() -> None:
        initialfile = None
        current_output = output_var.get().strip()
        if current_output:
            initialfile = Path(current_output).name
        else:
            suggestion = suggest_output_path(
                pdf_root=Path(pdf_root_var.get()) if pdf_root_var.get().strip() else None,
                template=Path(template_var.get()) if template_var.get().strip() else None,
                use_template=(mode_var.get() == "template"),
            )
            if suggestion is not None:
                initialfile = suggestion.name
        selected = filedialog.asksaveasfilename(
            title="Escolha o arquivo de saida",
            defaultextension=".xlsx",
            filetypes=[("Planilhas Excel", "*.xlsx"), ("Todos os arquivos", "*.*")],
            initialdir=str(Path.home()),
            initialfile=initialfile,
        )
        if selected:
            output_var.set(selected)

    def add_path_row(
        row_index: int,
        label_text: str,
        variable: tk.StringVar,
        browse_command: Callable[[], None],
    ) -> tuple[ttk.Entry, ttk.Button]:
        ttk.Label(form_frame, text=label_text).grid(
            row=row_index,
            column=0,
            sticky="w",
            padx=(0, 10),
            pady=6,
        )
        entry = ttk.Entry(form_frame, textvariable=variable)
        entry.grid(row=row_index, column=1, sticky="ew", pady=6)
        button = ttk.Button(form_frame, text="Procurar", command=browse_command)
        button.grid(row=row_index, column=2, padx=(10, 0), pady=6)
        controls.extend([entry, button])
        return entry, button

    template_entry, template_button = add_path_row(
        0,
        "Planilha modelo (.xlsx)",
        template_var,
        browse_template,
    )
    add_path_row(1, "Pasta com PDFs", pdf_root_var, browse_pdf_root)
    add_path_row(2, "Arquivo de saida (.xlsx)", output_var, browse_output)
    add_path_row(3, "CSV de aliases (opcional)", aliases_var, browse_aliases)

    hint_label = ttk.Label(
        form_frame,
        text="Se nenhum alias for informado, o script tenta casar os nomes automaticamente.",
    )
    hint_label.grid(row=4, column=1, sticky="w", pady=(2, 0))

    result_frame = ttk.LabelFrame(container, text="Resumo", padding=12)
    result_frame.pack(fill="x", pady=(0, 14))
    ttk.Label(result_frame, textvariable=result_var, wraplength=820, justify="left").pack(
        anchor="w"
    )

    log_frame = ttk.LabelFrame(container, text="Log de execucao", padding=12)
    log_frame.pack(fill="both", expand=True)
    log_text = scrolledtext.ScrolledText(
        log_frame,
        wrap="word",
        height=18,
        font=("Consolas", 10),
    )
    log_text.pack(fill="both", expand=True)
    log_text.configure(state="disabled")

    footer = ttk.Frame(container)
    footer.pack(fill="x", pady=(14, 0))
    status_label = ttk.Label(footer, textvariable=status_var)
    status_label.pack(side="left")
    run_button = ttk.Button(footer, text="Executar automacao")
    run_button.pack(side="right")
    controls.append(run_button)

    def append_log(message: str) -> None:
        timestamp = dt.datetime.now().strftime("%H:%M:%S")
        log_text.configure(state="normal")
        log_text.insert("end", f"[{timestamp}] {message}\n")
        log_text.see("end")
        log_text.configure(state="disabled")

    def clear_log() -> None:
        log_text.configure(state="normal")
        log_text.delete("1.0", "end")
        log_text.configure(state="disabled")

    def refresh_mode_state(*_args) -> None:
        use_template = mode_var.get() == "template"
        state = "normal" if use_template else "disabled"
        template_entry.configure(state=state)
        template_button.configure(state=state)
        if not output_var.get().strip():
            maybe_fill_output()

    def build_options_from_form() -> ProcessingOptions:
        pdf_root_text = pdf_root_var.get().strip()
        output_text = output_var.get().strip()
        template_text = template_var.get().strip()
        aliases_text = aliases_var.get().strip()

        if not pdf_root_text:
            raise ValueError("Selecione a pasta com os PDFs.")
        if mode_var.get() == "template" and not template_text:
            raise ValueError("Selecione a planilha modelo para preencher.")
        if not output_text:
            raise ValueError("Escolha o arquivo de saida.")

        return ProcessingOptions(
            pdf_root=Path(pdf_root_text),
            template=Path(template_text) if mode_var.get() == "template" else None,
            output=Path(output_text),
            aliases=Path(aliases_text) if aliases_text else None,
        )

    def set_running(running: bool) -> None:
        nonlocal is_running
        is_running = running
        for control in controls:
            control.configure(state="disabled" if running else "normal")
        if running:
            template_entry.configure(state="disabled")
            template_button.configure(state="disabled")
            status_var.set("Processando arquivos...")
            run_button.configure(text="Executando...")
        else:
            run_button.configure(text="Executar automacao")
            refresh_mode_state()

    def worker(options: ProcessingOptions) -> None:
        try:
            result = run_processing(
                options,
                logger=lambda message: message_queue.put(("log", message)),
            )
        except Exception as exc:  # noqa: BLE001
            message_queue.put(("error", str(exc)))
            message_queue.put(("trace", traceback.format_exc()))
        else:
            message_queue.put(("success", result))
        finally:
            message_queue.put(("done", None))

    def start_processing() -> None:
        if is_running:
            return
        try:
            options = build_options_from_form()
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Campos obrigatorios", str(exc), parent=root)
            return

        clear_log()
        append_log("Iniciando automacao...")
        append_log(f"Modo selecionado: {'planilha modelo' if options.template else 'resumo consolidado'}")
        result_var.set("Execucao em andamento. Acompanhe o log abaixo.")
        set_running(True)
        threading.Thread(target=worker, args=(options,), daemon=True).start()

    def process_messages() -> None:
        try:
            while True:
                kind, payload = message_queue.get_nowait()
                if kind == "log":
                    append_log(str(payload))
                elif kind == "error":
                    append_log(f"Erro: {payload}")
                    result_var.set("A execucao falhou. Veja os detalhes no log.")
                    status_var.set("Falha na execucao")
                    messagebox.showerror("Falha na automacao", str(payload), parent=root)
                elif kind == "trace":
                    append_log(str(payload).rstrip())
                elif kind == "success":
                    result = payload
                    if isinstance(result, ProcessingResult):
                        if result.used_template:
                            result_var.set(
                                (
                                    f"Concluido. {result.updated_rows} de {result.target_rows} "
                                    f"linha(s) candidata(s) foram atualizadas."
                                )
                            )
                        else:
                            result_var.set(
                                f"Concluido. Resumo gerado com {result.record_count} registro(s)."
                            )
                        status_var.set("Execucao concluida")
                        messagebox.showinfo(
                            "Automacao concluida",
                            f"Arquivo gerado em:\n{result.output_path}",
                            parent=root,
                        )
                elif kind == "done":
                    set_running(False)
        except queue.Empty:
            pass
        root.after(150, process_messages)

    run_button.configure(command=start_processing)
    mode_var.trace_add("write", refresh_mode_state)
    refresh_mode_state()
    root.after(150, process_messages)
    root.mainloop()
    return 0


def launch_gui() -> int:
    import os
    import queue
    import threading
    import traceback
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext, ttk

    palette = {
        "bg": "#F4EFE8",
        "card": "#FFF9F1",
        "panel": "#F1E7D7",
        "panel_alt": "#E7DCC9",
        "hero": "#16323F",
        "hero_border": "#2C4B57",
        "hero_text": "#F8F4EC",
        "accent": "#C26D3A",
        "accent_dark": "#A55629",
        "accent_soft": "#F8E2D3",
        "ink": "#1F2A30",
        "muted": "#5C6A71",
        "border": "#D9CCB8",
        "disabled": "#E6DDD0",
        "disabled_fg": "#8D877F",
        "log_bg": "#182228",
        "log_fg": "#E8F1EF",
    }
    status_tones = {
        "ready": ("#E8F2EC", "#1F6B48"),
        "running": ("#FFF0D1", "#8A5D06"),
        "success": ("#E1F4E6", "#17643E"),
        "error": ("#FDE7E5", "#9A2E2E"),
    }

    root = tk.Tk()
    root.title("Plano de Saude por PDF")
    root.geometry("1180x780")
    root.minsize(920, 620)
    root.configure(bg=palette["bg"])

    style = ttk.Style(root)
    if "clam" in style.theme_names():
        style.theme_use("clam")
    elif "vista" in style.theme_names():
        style.theme_use("vista")

    style.configure("App.TFrame", background=palette["bg"])
    style.configure("Card.TFrame", background=palette["card"])
    style.configure(
        "Footer.TLabel",
        background=palette["panel"],
        foreground=palette["ink"],
        font=("Segoe UI", 10),
    )
    style.configure(
        "Title.TLabel",
        background=palette["card"],
        foreground=palette["ink"],
        font=("Segoe UI Semibold", 11),
    )
    style.configure(
        "Body.TLabel",
        background=palette["card"],
        foreground=palette["muted"],
        font=("Segoe UI", 10),
    )
    style.configure(
        "FieldLabel.TLabel",
        background=palette["card"],
        foreground=palette["ink"],
        font=("Segoe UI Semibold", 9),
    )
    style.configure(
        "FieldHint.TLabel",
        background=palette["card"],
        foreground=palette["muted"],
        font=("Segoe UI", 9),
    )
    style.configure(
        "Action.TButton",
        background=palette["panel"],
        foreground=palette["ink"],
        padding=(12, 10),
        borderwidth=1,
        font=("Segoe UI Semibold", 10),
    )
    style.map(
        "Action.TButton",
        background=[("active", palette["panel_alt"]), ("disabled", palette["disabled"])],
        foreground=[("disabled", palette["disabled_fg"])],
    )
    style.configure(
        "Mode.TButton",
        background=palette["panel"],
        foreground=palette["ink"],
        padding=(18, 12),
        borderwidth=1,
        font=("Segoe UI Semibold", 10),
    )
    style.map(
        "Mode.TButton",
        background=[("active", palette["panel_alt"]), ("disabled", palette["disabled"])],
        foreground=[("disabled", palette["disabled_fg"])],
    )
    style.configure(
        "ModeActive.TButton",
        background=palette["accent_soft"],
        foreground=palette["accent_dark"],
        padding=(18, 12),
        borderwidth=1,
        font=("Segoe UI Semibold", 10),
    )
    style.map(
        "ModeActive.TButton",
        background=[("active", palette["accent_soft"]), ("disabled", palette["disabled"])],
        foreground=[("disabled", palette["disabled_fg"])],
    )
    style.configure(
        "Accent.TButton",
        background=palette["accent"],
        foreground="#FFFFFF",
        padding=(18, 12),
        borderwidth=0,
        font=("Segoe UI Semibold", 11),
    )
    style.map(
        "Accent.TButton",
        background=[("active", palette["accent_dark"]), ("disabled", palette["disabled"])],
        foreground=[("disabled", palette["disabled_fg"])],
    )
    style.configure(
        "Field.TEntry",
        fieldbackground=palette["panel"],
        background=palette["panel"],
        foreground=palette["ink"],
        borderwidth=1,
        padding=8,
    )
    style.map(
        "Field.TEntry",
        fieldbackground=[("disabled", palette["disabled"])],
        foreground=[("disabled", palette["disabled_fg"])],
    )
    style.configure(
        "Status.Horizontal.TProgressbar",
        troughcolor=palette["panel_alt"],
        background=palette["accent"],
        lightcolor=palette["accent"],
        darkcolor=palette["accent"],
        bordercolor=palette["panel_alt"],
    )

    scroll_host = ttk.Frame(root, style="App.TFrame")
    scroll_host.pack(fill="both", expand=True)
    scroll_host.columnconfigure(0, weight=1)
    scroll_host.rowconfigure(0, weight=1)

    canvas = tk.Canvas(
        scroll_host,
        bg=palette["bg"],
        highlightthickness=0,
        bd=0,
    )
    canvas.grid(row=0, column=0, sticky="nsew")

    canvas_scrollbar = ttk.Scrollbar(
        scroll_host,
        orient="vertical",
        command=canvas.yview,
    )
    canvas_scrollbar.grid(row=0, column=1, sticky="ns")
    canvas.configure(yscrollcommand=canvas_scrollbar.set)

    container = ttk.Frame(canvas, style="App.TFrame", padding=24)
    container_window = canvas.create_window((0, 0), window=container, anchor="nw")
    container.columnconfigure(0, weight=5)
    container.columnconfigure(1, weight=3)
    container.rowconfigure(1, weight=1)

    def sync_scroll_region(_event=None) -> None:
        canvas.configure(scrollregion=canvas.bbox("all"))

    def sync_container_width(event) -> None:
        canvas.itemconfigure(container_window, width=event.width)

    def is_log_widget(widget: tk.Widget) -> bool:
        return widget is log_text or widget.winfo_toplevel() is root and widget.winfo_class() == "Text"

    def on_mousewheel(event) -> str | None:
        widget = event.widget
        if is_log_widget(widget):
            return None
        delta = 0
        if getattr(event, "delta", 0):
            delta = -int(event.delta / 120) if abs(event.delta) >= 120 else (-1 if event.delta > 0 else 1)
        elif getattr(event, "num", None) == 4:
            delta = -1
        elif getattr(event, "num", None) == 5:
            delta = 1
        if delta:
            canvas.yview_scroll(delta, "units")
            return "break"
        return None

    container.bind("<Configure>", sync_scroll_region)
    canvas.bind("<Configure>", sync_container_width)
    root.bind_all("<MouseWheel>", on_mousewheel, add="+")
    root.bind_all("<Button-4>", on_mousewheel, add="+")
    root.bind_all("<Button-5>", on_mousewheel, add="+")

    hero = tk.Frame(
        container,
        bg=palette["hero"],
        highlightbackground=palette["hero_border"],
        highlightthickness=1,
        bd=0,
        padx=24,
        pady=22,
    )
    hero.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 18))
    hero.grid_columnconfigure(0, weight=1)
    tk.Frame(hero, bg=palette["accent"], height=5, width=84).grid(
        row=0,
        column=0,
        sticky="w",
        pady=(0, 16),
    )
    tk.Label(
        hero,
        text="Plano de Saude por PDF",
        bg=palette["hero"],
        fg=palette["hero_text"],
        font=("Segoe UI Semibold", 22),
    ).grid(row=1, column=0, sticky="w")
    tk.Label(
        hero,
        text=(
            "Uma interface desktop para consolidar PDFs de plano de saude, "
            "preencher a planilha modelo e acompanhar o processamento em tempo real."
        ),
        bg=palette["hero"],
        fg="#D4E3E7",
        justify="left",
        wraplength=760,
        font=("Segoe UI", 10),
    ).grid(row=2, column=0, sticky="w", pady=(8, 16))

    hero_badges = tk.Frame(hero, bg=palette["hero"])
    hero_badges.grid(row=3, column=0, sticky="w")
    for badge_text in ("BRADESCO", "SULAMERICA", "EXCEL"):
        tk.Label(
            hero_badges,
            text=badge_text,
            bg="#244753",
            fg=palette["hero_text"],
            padx=10,
            pady=5,
            font=("Segoe UI Semibold", 9),
        ).pack(side="left", padx=(0, 8))

    mode_var = tk.StringVar(value="template")
    pdf_root_var = tk.StringVar()
    template_var = tk.StringVar()
    output_var = tk.StringVar()
    aliases_var = tk.StringVar()
    status_var = tk.StringVar(value="Pronto para executar")
    result_var = tk.StringVar(value="Escolha os arquivos e clique em Executar automacao.")
    mode_label_var = tk.StringVar(value="Modelo")
    mode_blurb_var = tk.StringVar(value="Preenche a planilha com VALOR PLANO e VALOR FINAL.")
    pdf_count_var = tk.StringVar(value="--")
    record_count_var = tk.StringVar(value="--")
    warning_count_var = tk.StringVar(value="--")
    last_output_var = tk.StringVar(value="Nenhum arquivo gerado ainda.")

    message_queue: queue.Queue[tuple[str, object]] = queue.Queue()
    is_running = False
    last_output_path: Path | None = None
    last_suggested_output = ""
    controls: list[tk.Widget] = []
    output_action_buttons: list[ttk.Button] = []

    left_column = ttk.Frame(container, style="App.TFrame")
    left_column.grid(row=1, column=0, sticky="nsew", padx=(0, 18))
    left_column.columnconfigure(0, weight=1)
    left_column.rowconfigure(2, weight=1)

    right_column = ttk.Frame(container, style="App.TFrame")
    right_column.grid(row=1, column=1, sticky="nsew")
    right_column.columnconfigure(0, weight=1)

    def make_card(parent: tk.Widget, *, padding: tuple[int, int] = (18, 18)) -> tuple[tk.Frame, ttk.Frame]:
        shell = tk.Frame(
            parent,
            bg=palette["card"],
            highlightbackground=palette["border"],
            highlightthickness=1,
            bd=0,
        )
        inner = ttk.Frame(shell, style="Card.TFrame", padding=padding)
        inner.pack(fill="both", expand=True)
        return shell, inner

    mode_shell, mode_frame = make_card(left_column)
    mode_shell.grid(row=0, column=0, sticky="ew", pady=(0, 16))
    mode_frame.columnconfigure(0, weight=1)
    mode_frame.columnconfigure(1, weight=1)
    ttk.Label(mode_frame, text="Modo de execucao", style="Title.TLabel").grid(
        row=0,
        column=0,
        columnspan=2,
        sticky="w",
    )
    ttk.Label(
        mode_frame,
        text="Escolha se a saida vai preencher uma base existente ou gerar um resumo novo.",
        style="Body.TLabel",
        wraplength=640,
        justify="left",
    ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 14))

    template_mode_button = ttk.Button(
        mode_frame,
        text="Preencher planilha modelo",
        command=lambda: mode_var.set("template"),
    )
    template_mode_button.grid(row=2, column=0, sticky="ew", padx=(0, 8))
    summary_mode_button = ttk.Button(
        mode_frame,
        text="Gerar resumo consolidado",
        command=lambda: mode_var.set("summary"),
    )
    summary_mode_button.grid(row=2, column=1, sticky="ew", padx=(8, 0))
    controls.extend([template_mode_button, summary_mode_button])
    ttk.Label(mode_frame, textvariable=mode_blurb_var, style="Body.TLabel").grid(
        row=3,
        column=0,
        columnspan=2,
        sticky="w",
        pady=(12, 0),
    )

    form_shell, form_frame = make_card(left_column)
    form_shell.grid(row=1, column=0, sticky="ew", pady=(0, 16))
    form_frame.columnconfigure(0, weight=1)
    ttk.Label(form_frame, text="Arquivos e pastas", style="Title.TLabel").grid(row=0, column=0, sticky="w")
    ttk.Label(
        form_frame,
        text=(
            "Defina a pasta dos PDFs, a planilha modelo quando necessario, o "
            "arquivo de saida e um CSV de aliases se houver nomes especiais."
        ),
        style="Body.TLabel",
        wraplength=640,
        justify="left",
    ).grid(row=1, column=0, sticky="w", pady=(4, 14))

    def maybe_fill_output(force: bool = False) -> None:
        nonlocal last_suggested_output
        current_output = output_var.get().strip()
        if current_output and not force and current_output != last_suggested_output:
            return
        pdf_root = Path(pdf_root_var.get()) if pdf_root_var.get().strip() else None
        template = Path(template_var.get()) if template_var.get().strip() else None
        suggestion = suggest_output_path(
            pdf_root=pdf_root,
            template=template,
            use_template=(mode_var.get() == "template"),
        )
        if suggestion is not None:
            last_suggested_output = str(suggestion)
            output_var.set(last_suggested_output)

    def browse_pdf_root() -> None:
        selected = filedialog.askdirectory(
            title="Selecione a pasta raiz com os PDFs",
            initialdir=str(Path.home()),
        )
        if selected:
            pdf_root_var.set(selected)

    def browse_template() -> None:
        selected = filedialog.askopenfilename(
            title="Selecione a planilha modelo",
            filetypes=[("Planilhas Excel", "*.xlsx"), ("Todos os arquivos", "*.*")],
            initialdir=str(Path.home()),
        )
        if selected:
            template_var.set(selected)

    def browse_aliases() -> None:
        selected = filedialog.askopenfilename(
            title="Selecione o CSV de aliases",
            filetypes=[("Arquivo CSV", "*.csv"), ("Todos os arquivos", "*.*")],
            initialdir=str(Path.home()),
        )
        if selected:
            aliases_var.set(selected)

    def browse_output() -> None:
        initialfile = None
        current_output = output_var.get().strip()
        if current_output:
            initialfile = Path(current_output).name
        else:
            suggestion = suggest_output_path(
                pdf_root=Path(pdf_root_var.get()) if pdf_root_var.get().strip() else None,
                template=Path(template_var.get()) if template_var.get().strip() else None,
                use_template=(mode_var.get() == "template"),
            )
            if suggestion is not None:
                initialfile = suggestion.name
        selected = filedialog.asksaveasfilename(
            title="Escolha o arquivo de saida",
            defaultextension=".xlsx",
            filetypes=[("Planilhas Excel", "*.xlsx"), ("Todos os arquivos", "*.*")],
            initialdir=str(Path.home()),
            initialfile=initialfile,
        )
        if selected:
            output_var.set(selected)

    def add_path_row(
        row_index: int,
        label_text: str,
        hint_text: str,
        variable: tk.StringVar,
        browse_command: Callable[[], None],
    ) -> tuple[ttk.Entry, ttk.Button]:
        field = ttk.Frame(form_frame, style="Card.TFrame")
        field.grid(row=row_index, column=0, sticky="ew", pady=(0, 12))
        field.columnconfigure(0, weight=1)
        ttk.Label(field, text=label_text, style="FieldLabel.TLabel").grid(
            row=0,
            column=0,
            sticky="w",
        )
        ttk.Label(
            field,
            text=hint_text,
            style="FieldHint.TLabel",
            wraplength=640,
            justify="left",
        ).grid(row=1, column=0, sticky="w", pady=(2, 8))

        input_row = ttk.Frame(field, style="Card.TFrame")
        input_row.grid(row=2, column=0, sticky="ew")
        input_row.columnconfigure(0, weight=1)

        entry = ttk.Entry(input_row, textvariable=variable, style="Field.TEntry")
        entry.grid(row=0, column=0, sticky="ew")
        button = ttk.Button(
            input_row,
            text="Procurar",
            command=browse_command,
            style="Action.TButton",
        )
        button.grid(row=0, column=1, padx=(10, 0))
        controls.extend([entry, button])
        return entry, button

    template_entry, template_button = add_path_row(
        2,
        "Planilha modelo (.xlsx)",
        "Obrigatorio no modo de preenchimento. A automacao usara esta base para preencher os valores.",
        template_var,
        browse_template,
    )
    add_path_row(
        3,
        "Pasta com PDFs",
        "A busca pelos arquivos PDF e recursiva dentro desta pasta.",
        pdf_root_var,
        browse_pdf_root,
    )
    add_path_row(
        4,
        "Arquivo de saida (.xlsx)",
        "Escolha onde salvar o resultado final da automacao.",
        output_var,
        browse_output,
    )
    add_path_row(
        5,
        "CSV de aliases (opcional)",
        "Use apenas se houver nomes na planilha que precisem de ajuda para casar com os PDFs.",
        aliases_var,
        browse_aliases,
    )
    ttk.Label(
        form_frame,
        text="Sem aliases, o sistema tenta casar os nomes automaticamente.",
        style="Body.TLabel",
    ).grid(row=6, column=0, sticky="w", pady=(2, 0))

    log_shell, log_frame = make_card(left_column)
    log_shell.grid(row=2, column=0, sticky="nsew")
    log_frame.columnconfigure(0, weight=1)
    log_frame.rowconfigure(1, weight=1)

    log_header = ttk.Frame(log_frame, style="Card.TFrame")
    log_header.grid(row=0, column=0, sticky="ew")
    log_header.columnconfigure(0, weight=1)
    ttk.Label(log_header, text="Log de execucao", style="Title.TLabel").grid(row=0, column=0, sticky="w")
    ttk.Label(
        log_header,
        text="Acompanhe aqui cada etapa do processamento.",
        style="Body.TLabel",
    ).grid(row=1, column=0, sticky="w", pady=(4, 0))

    def clear_log() -> None:
        log_text.configure(state="normal")
        log_text.delete("1.0", "end")
        log_text.configure(state="disabled")

    clear_log_button = ttk.Button(
        log_header,
        text="Limpar log",
        command=clear_log,
        style="Action.TButton",
    )
    clear_log_button.grid(row=0, column=1, rowspan=2, sticky="e")
    controls.append(clear_log_button)

    log_text = scrolledtext.ScrolledText(
        log_frame,
        wrap="word",
        height=18,
        font=("Consolas", 10),
        bg=palette["log_bg"],
        fg=palette["log_fg"],
        insertbackground=palette["log_fg"],
        selectbackground=palette["accent"],
        selectforeground="#FFFFFF",
        relief="flat",
        borderwidth=0,
        padx=12,
        pady=12,
        highlightthickness=1,
        highlightbackground=palette["border"],
    )
    log_text.grid(row=1, column=0, sticky="nsew", pady=(14, 0))
    log_text.configure(state="disabled")

    status_shell, status_frame = make_card(right_column)
    status_shell.grid(row=0, column=0, sticky="ew", pady=(0, 16))
    status_frame.columnconfigure(0, weight=1)
    ttk.Label(status_frame, text="Painel rapido", style="Title.TLabel").grid(row=0, column=0, sticky="w")

    status_badge = tk.Label(
        status_frame,
        text="Pronto para executar",
        bg=status_tones["ready"][0],
        fg=status_tones["ready"][1],
        padx=10,
        pady=6,
        font=("Segoe UI Semibold", 10),
    )
    status_badge.grid(row=1, column=0, sticky="w", pady=(12, 12))
    ttk.Label(
        status_frame,
        textvariable=result_var,
        style="Body.TLabel",
        wraplength=300,
        justify="left",
    ).grid(row=2, column=0, sticky="w")
    ttk.Label(
        status_frame,
        text="Ultimo arquivo gerado",
        style="FieldLabel.TLabel",
    ).grid(row=3, column=0, sticky="w", pady=(16, 2))
    ttk.Label(
        status_frame,
        textvariable=last_output_var,
        style="Body.TLabel",
        wraplength=300,
        justify="left",
    ).grid(row=4, column=0, sticky="w")

    summary_shell, summary_frame = make_card(right_column)
    summary_shell.grid(row=1, column=0, sticky="ew", pady=(0, 16))
    summary_frame.columnconfigure(0, weight=1)
    ttk.Label(summary_frame, text="Resumo visual", style="Title.TLabel").grid(row=0, column=0, sticky="w")
    ttk.Label(
        summary_frame,
        text="Indicadores rapidos da ultima execucao.",
        style="Body.TLabel",
    ).grid(row=1, column=0, sticky="w", pady=(4, 14))

    stats_grid = tk.Frame(summary_frame, bg=palette["card"])
    stats_grid.grid(row=2, column=0, sticky="ew")
    stats_grid.grid_columnconfigure(0, weight=1)
    stats_grid.grid_columnconfigure(1, weight=1)

    def create_stat_card(
        parent: tk.Widget,
        row: int,
        column: int,
        title: str,
        value_var: tk.StringVar,
        value_color: str,
    ) -> None:
        stat_card = tk.Frame(
            parent,
            bg=palette["panel"],
            highlightbackground=palette["border"],
            highlightthickness=1,
            bd=0,
            padx=12,
            pady=10,
        )
        stat_card.grid(
            row=row,
            column=column,
            sticky="nsew",
            padx=(0, 8) if column == 0 else (8, 0),
            pady=(0, 8) if row == 0 else (8, 0),
        )
        tk.Label(
            stat_card,
            text=title.upper(),
            bg=palette["panel"],
            fg=palette["muted"],
            font=("Segoe UI Semibold", 8),
        ).pack(anchor="w")
        tk.Label(
            stat_card,
            textvariable=value_var,
            bg=palette["panel"],
            fg=value_color,
            font=("Segoe UI Semibold", 18),
        ).pack(anchor="w", pady=(6, 0))

    create_stat_card(stats_grid, 0, 0, "Modo", mode_label_var, palette["accent_dark"])
    create_stat_card(stats_grid, 0, 1, "PDFs", pdf_count_var, palette["ink"])
    create_stat_card(stats_grid, 1, 0, "Registros", record_count_var, palette["ink"])
    create_stat_card(stats_grid, 1, 1, "Avisos", warning_count_var, palette["accent_dark"])

    tips_shell, tips_frame = make_card(right_column)
    tips_shell.grid(row=2, column=0, sticky="nsew")
    tips_frame.columnconfigure(0, weight=1)
    ttk.Label(tips_frame, text="Acoes e dicas", style="Title.TLabel").grid(row=0, column=0, sticky="w")
    ttk.Label(
        tips_frame,
        text="Use estes atalhos depois da execucao e mantenha o fluxo mais rapido.",
        style="Body.TLabel",
        wraplength=300,
        justify="left",
    ).grid(row=1, column=0, sticky="w", pady=(4, 14))

    def open_generated_file() -> None:
        if last_output_path is None or not last_output_path.exists():
            messagebox.showwarning(
                "Arquivo indisponivel",
                "Nenhum arquivo gerado foi encontrado.",
                parent=root,
            )
            return
        os.startfile(str(last_output_path))

    def open_generated_folder() -> None:
        if last_output_path is None or not last_output_path.exists():
            messagebox.showwarning(
                "Pasta indisponivel",
                "Nenhum arquivo gerado foi encontrado.",
                parent=root,
            )
            return
        os.startfile(str(last_output_path.parent))

    open_file_button = ttk.Button(
        tips_frame,
        text="Abrir arquivo gerado",
        command=open_generated_file,
        style="Accent.TButton",
    )
    open_file_button.grid(row=2, column=0, sticky="ew")
    open_folder_button = ttk.Button(
        tips_frame,
        text="Abrir pasta do arquivo",
        command=open_generated_folder,
        style="Action.TButton",
    )
    open_folder_button.grid(row=3, column=0, sticky="ew", pady=(10, 0))
    output_action_buttons.extend([open_file_button, open_folder_button])

    tips_list = ttk.Frame(tips_frame, style="Card.TFrame")
    tips_list.grid(row=4, column=0, sticky="ew", pady=(16, 0))
    for index, tip_text in enumerate(
        (
            "- Use aliases quando houver nomes abreviados demais na planilha.",
            "- No modo resumo, a saida vira uma consolidacao pronta para conferencia.",
            "- O log mostra avisos de PDFs ignorados ou layouts diferentes.",
        ),
    ):
        ttk.Label(
            tips_list,
            text=tip_text,
            style="Body.TLabel",
            wraplength=300,
            justify="left",
        ).grid(row=index, column=0, sticky="w", pady=(0, 8 if index < 2 else 0))

    footer = tk.Frame(
        container,
        bg=palette["panel"],
        highlightbackground=palette["border"],
        highlightthickness=1,
        bd=0,
        padx=18,
        pady=14,
    )
    footer.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(18, 0))
    footer.grid_columnconfigure(0, weight=1)
    footer.grid_columnconfigure(1, weight=0)
    footer.grid_columnconfigure(2, weight=0)

    ttk.Label(footer, textvariable=status_var, style="Footer.TLabel").grid(
        row=0,
        column=0,
        sticky="w",
    )
    progress = ttk.Progressbar(
        footer,
        style="Status.Horizontal.TProgressbar",
        mode="indeterminate",
        length=220,
    )
    progress.grid(row=0, column=1, sticky="e", padx=(18, 14))
    run_button = ttk.Button(footer, text="Executar automacao", style="Accent.TButton")
    run_button.grid(row=0, column=2, sticky="e")
    controls.append(run_button)

    def set_status_badge(message: str, tone: str) -> None:
        background, foreground = status_tones[tone]
        status_var.set(message)
        status_badge.configure(text=message, bg=background, fg=foreground)

    def update_output_actions_state() -> None:
        state = "disabled"
        if not is_running and last_output_path is not None and last_output_path.exists():
            state = "normal"
        for button in output_action_buttons:
            button.configure(state=state)

    def append_log(message: str) -> None:
        log_text.configure(state="normal")
        if message:
            timestamp = dt.datetime.now().strftime("%H:%M:%S")
            log_text.insert("end", f"[{timestamp}] {message}\n")
        else:
            log_text.insert("end", "\n")
        log_text.see("end")
        log_text.configure(state="disabled")

    def refresh_mode_state(*_args) -> None:
        use_template = mode_var.get() == "template"
        state = "normal" if use_template else "disabled"
        template_entry.configure(state=state)
        template_button.configure(state=state)
        template_mode_button.configure(style="ModeActive.TButton" if use_template else "Mode.TButton")
        summary_mode_button.configure(style="Mode.TButton" if use_template else "ModeActive.TButton")
        mode_label_var.set("Modelo" if use_template else "Resumo")
        mode_blurb_var.set(
            "Preenche a planilha com VALOR PLANO e VALOR FINAL."
            if use_template
            else "Gera um arquivo de conferencia com os valores consolidados."
        )
        maybe_fill_output()

    def build_options_from_form() -> ProcessingOptions:
        pdf_root_text = pdf_root_var.get().strip()
        output_text = output_var.get().strip()
        template_text = template_var.get().strip()
        aliases_text = aliases_var.get().strip()

        if not pdf_root_text:
            raise ValueError("Selecione a pasta com os PDFs.")
        if mode_var.get() == "template" and not template_text:
            raise ValueError("Selecione a planilha modelo para preencher.")
        if not output_text:
            raise ValueError("Escolha o arquivo de saida.")

        return ProcessingOptions(
            pdf_root=Path(pdf_root_text),
            template=Path(template_text) if mode_var.get() == "template" else None,
            output=Path(output_text),
            aliases=Path(aliases_text) if aliases_text else None,
        )

    def set_running(running: bool) -> None:
        nonlocal is_running
        is_running = running
        for control in controls:
            control.configure(state="disabled" if running else "normal")
        if running:
            template_entry.configure(state="disabled")
            template_button.configure(state="disabled")
            progress.start(10)
            set_status_badge("Processando arquivos...", "running")
            run_button.configure(text="Executando...")
        else:
            progress.stop()
            run_button.configure(text="Executar automacao")
            refresh_mode_state()
        update_output_actions_state()

    def worker(options: ProcessingOptions) -> None:
        try:
            result = run_processing(
                options,
                logger=lambda message: message_queue.put(("log", message)),
            )
        except Exception as exc:  # noqa: BLE001
            message_queue.put(("error", str(exc)))
            message_queue.put(("trace", traceback.format_exc()))
        else:
            message_queue.put(("success", result))
        finally:
            message_queue.put(("done", None))

    def start_processing() -> None:
        if is_running:
            return
        try:
            options = build_options_from_form()
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Campos obrigatorios", str(exc), parent=root)
            return

        clear_log()
        append_log("Iniciando automacao...")
        append_log(
            f"Modo selecionado: {'planilha modelo' if options.template else 'resumo consolidado'}"
        )
        result_var.set("Execucao em andamento. Acompanhe o log abaixo.")
        pdf_count_var.set("...")
        record_count_var.set("...")
        warning_count_var.set("...")
        set_running(True)
        threading.Thread(target=worker, args=(options,), daemon=True).start()

    def process_messages() -> None:
        nonlocal last_output_path
        try:
            while True:
                kind, payload = message_queue.get_nowait()
                if kind == "log":
                    append_log(str(payload))
                elif kind == "error":
                    append_log(f"Erro: {payload}")
                    result_var.set("A execucao falhou. Veja os detalhes no log.")
                    set_status_badge("Falha na execucao", "error")
                    pdf_count_var.set("--")
                    record_count_var.set("--")
                    warning_count_var.set("--")
                    messagebox.showerror("Falha na automacao", str(payload), parent=root)
                elif kind == "trace":
                    append_log(str(payload).rstrip())
                elif kind == "success":
                    result = payload
                    if isinstance(result, ProcessingResult):
                        last_output_path = result.output_path
                        last_output_var.set(str(result.output_path))
                        pdf_count_var.set(str(result.pdf_count))
                        record_count_var.set(str(result.record_count))
                        warning_count_var.set(str(len(result.warnings)))
                        if result.used_template:
                            result_var.set(
                                (
                                    f"Concluido. {result.updated_rows} de {result.target_rows} "
                                    f"linha(s) candidata(s) foram atualizadas."
                                )
                            )
                        else:
                            result_var.set(
                                f"Concluido. Resumo gerado com {result.record_count} registro(s)."
                            )
                        set_status_badge("Execucao concluida", "success")
                        messagebox.showinfo(
                            "Automacao concluida",
                            f"Arquivo gerado em:\n{result.output_path}",
                            parent=root,
                        )
                elif kind == "done":
                    set_running(False)
        except queue.Empty:
            pass
        root.after(150, process_messages)

    run_button.configure(command=start_processing)
    mode_var.trace_add("write", refresh_mode_state)
    pdf_root_var.trace_add("write", lambda *_args: maybe_fill_output())
    template_var.trace_add("write", lambda *_args: maybe_fill_output())
    refresh_mode_state()
    update_output_actions_state()
    root.after(150, process_messages)
    root.mainloop()
    return 0


launch_gui_legacy = launch_gui
ProcessingOptions = SharedProcessingOptions
ProcessingResult = SharedProcessingResult
run_processing = shared_run_processing
suggest_output_path = shared_suggest_output_path


def build_argument_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Le PDFs de Bradesco e Sulamerica, consolida os valores familiares e "
            "preenche a planilha de rateio."
        )
    )
    parser.add_argument(
        "--gui",
        action="store_true",
        help="Abre a interface grafica. Sem argumentos, a GUI abre automaticamente.",
    )
    parser.add_argument(
        "--pdf-root",
        type=Path,
        help="Pasta raiz com os PDFs. A busca e recursiva.",
    )
    parser.add_argument(
        "--template",
        type=Path,
        help="Planilha modelo para preencher. Se omitido, gera um resumo novo.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        help="Arquivo .xlsx de saida.",
    )
    parser.add_argument(
        "--aliases",
        type=Path,
        help="CSV opcional com colunas nome_planilha e nome_pdf para casos especiais.",
    )
    return parser


def main() -> int:
    raw_args = sys.argv[1:]
    if not raw_args:
        return launch_gui()

    parser = build_argument_parser()
    args = parser.parse_args(raw_args)

    if args.gui:
        return launch_gui()
    if not args.pdf_root or not args.output:
        parser.error("os argumentos --pdf-root e --output sao obrigatorios no modo CLI")

    try:
        run_processing(
            ProcessingOptions(
                pdf_root=args.pdf_root,
                template=args.template,
                output=args.output,
                aliases=args.aliases,
            ),
            logger=print,
        )
    except Exception as exc:  # noqa: BLE001
        print(str(exc), file=sys.stderr)
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
