from __future__ import annotations

import datetime as dt
import os
import re
from collections import defaultdict
from concurrent.futures import ProcessPoolExecutor, as_completed
from pathlib import Path
from typing import Callable, Iterable

from pypdf import PdfReader

from .models import ParseOutcome, PlanRecord
from .text_utils import (
    emit_log,
    month_from_mm_yyyy,
    month_from_range,
    normalize_for_matching,
    normalize_name,
    normalize_spaces,
    parse_money,
)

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
COMPETENCE_RANGE_RE = re.compile(
    r"Compet[ea]n[ct]ia:\s*\d{2}/\d{2}/\d{4}\s*[Aa]\s*(\d{2}/\d{2}/\d{4})",
    re.I,
)
PERIODO_RE = re.compile(
    r"Per[ii]odo de Compet[ea]ncia:\s*\d{2}/\d{2}/\d{4}\s*a\s*(\d{2}/\d{2}/\d{4})",
    re.I,
)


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


def parse_bradesco(pdf_path: Path, pages: Iterable[str]) -> ParseOutcome:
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
    return ParseOutcome(records=records)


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


def _build_sulamerica_family_records(
    pdf_path: Path,
    competence: dt.date,
    members: list[dict[str, object]],
    family_total: float,
) -> list[PlanRecord]:
    family_reference = next(
        (
            str(member["beneficiary"])
            for member in members
            if str(member["kinship"]).startswith("TITULAR")
        ),
        str(members[0]["beneficiary"]),
    )
    family_key = str(members[0]["family_key"])
    return [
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
        for member in members
    ]


def _flush_sulamerica_family(
    pdf_path: Path,
    competence: dt.date,
    members: list[dict[str, object]],
    *,
    family_total: float | None = None,
    warning_context: str | None = None,
) -> ParseOutcome:
    if not members:
        return ParseOutcome()

    computed_total = round(sum(float(member["individual_value"]) for member in members), 2)
    resolved_total = round(family_total if family_total is not None else computed_total, 2)
    outcome = ParseOutcome(
        records=_build_sulamerica_family_records(
            pdf_path=pdf_path,
            competence=competence,
            members=members,
            family_total=resolved_total,
        )
    )
    if family_total is None and warning_context:
        family_key = str(members[0]["family_key"])
        outcome.warnings.append(
            (
                f"SulAmerica sem 'Total da Familia' {warning_context} em {pdf_path} "
                f"para o grupo {family_key}; usando a soma dos beneficiarios ({computed_total:.2f})."
            )
        )
    return outcome


def parse_sulamerica(pdf_path: Path, pages: Iterable[str]) -> ParseOutcome:
    pages = list(pages)
    competence = detect_sulamerica_competence(pdf_path, pages)
    if competence is None:
        raise ValueError(f"Nao foi possivel identificar a competencia em {pdf_path}")

    records: list[PlanRecord] = []
    warnings: list[str] = []
    current_members: list[dict[str, object]] = []
    seen_rows: set[tuple[str, str, str, float]] = set()

    for page_text in pages:
        for raw_line in page_text.splitlines():
            line = normalize_spaces(raw_line)
            if not line:
                continue

            total_match = TOTAL_FAMILY_RE.match(line)
            if total_match and current_members:
                outcome = _flush_sulamerica_family(
                    pdf_path=pdf_path,
                    competence=competence,
                    members=current_members,
                    family_total=parse_money(total_match.group("total")),
                )
                records.extend(outcome.records)
                warnings.extend(outcome.warnings)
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

            current_family_key = str(current_members[0]["family_key"]) if current_members else None
            if current_family_key and current_family_key != functional_id:
                outcome = _flush_sulamerica_family(
                    pdf_path=pdf_path,
                    competence=competence,
                    members=current_members,
                    warning_context="antes do proximo grupo",
                )
                records.extend(outcome.records)
                warnings.extend(outcome.warnings)
                current_members = []

            seen_rows.add(dedupe_key)
            current_members.append(
                {
                    "beneficiary": beneficiary,
                    "kinship": member_match.group("kinship"),
                    "individual_value": individual_value,
                    "family_key": functional_id,
                }
            )

    if current_members:
        outcome = _flush_sulamerica_family(
            pdf_path=pdf_path,
            competence=competence,
            members=current_members,
            warning_context="no fim do arquivo",
        )
        records.extend(outcome.records)
        warnings.extend(outcome.warnings)

    return ParseOutcome(records=records, warnings=warnings)


def process_single_pdf(pdf_path: Path) -> tuple[list[PlanRecord], list[str]]:
    """Le e interpreta um unico PDF, retornando (registros, avisos).

    Funcao de nivel de modulo (precisa ser "pickneavel") para poder rodar em
    um processo separado no pool de paralelismo.
    """
    try:
        pages = read_pages(pdf_path)
        provider = detect_provider("\n".join(pages[:3]))
        if provider == "BRADESCO":
            outcome = parse_bradesco(pdf_path, pages)
        elif provider == "SULAMERICA":
            outcome = parse_sulamerica(pdf_path, pages)
        else:
            return [], [f"PDF ignorado (layout nao reconhecido): {pdf_path}"]

        file_warnings = list(outcome.warnings)
        if not outcome.records:
            file_warnings.append(f"PDF lido, mas sem registros extraidos: {pdf_path}")
            return [], file_warnings
        return outcome.records, file_warnings
    except Exception as exc:  # noqa: BLE001
        return [], [f"Falha ao processar {pdf_path}: {exc}"]


def extract_plan_records(
    pdf_root: Path,
    logger: Callable[[str], None] | None = None,
    max_workers: int | None = None,
) -> tuple[list[PlanRecord], list[str], int]:
    all_records: list[PlanRecord] = []
    warnings: list[str] = []
    pdf_files = sorted(pdf_root.rglob("*.pdf"))
    if not pdf_files:
        raise FileNotFoundError(f"Nenhum PDF encontrado em {pdf_root}")

    total = len(pdf_files)
    emit_log(logger, f"{total} PDF(s) encontrado(s) em {pdf_root}")

    if max_workers is None:
        max_workers = min(os.cpu_count() or 1, total)

    # Com poucos PDFs o custo de criar processos nao compensa: roda sequencial.
    if max_workers <= 1 or total <= 2:
        for index, pdf_path in enumerate(pdf_files, start=1):
            emit_log(logger, f"[{index}/{total}] Lendo {pdf_path.name}")
            records, file_warnings = process_single_pdf(pdf_path)
            all_records.extend(records)
            warnings.extend(file_warnings)
        return all_records, warnings, total

    # Leitura paralela: cada PDF e independente, entao distribuimos entre os
    # nucleos do processador. Resultados sao agregados conforme cada um termina.
    emit_log(logger, f"Lendo em paralelo com {max_workers} processo(s)...")
    done = 0
    with ProcessPoolExecutor(max_workers=max_workers) as executor:
        future_to_path = {
            executor.submit(process_single_pdf, pdf_path): pdf_path
            for pdf_path in pdf_files
        }
        for future in as_completed(future_to_path):
            done += 1
            pdf_path = future_to_path[future]
            emit_log(logger, f"[{done}/{total}] Lido {pdf_path.name}")
            records, file_warnings = future.result()
            all_records.extend(records)
            warnings.extend(file_warnings)

    return all_records, warnings, total
