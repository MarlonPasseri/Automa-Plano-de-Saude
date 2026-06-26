from __future__ import annotations

import csv
import difflib
from collections import defaultdict
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from typing import Iterable

from .models import MatchResult, PlanRecord
from .text_utils import month_key, name_tokens, normalize_name, normalize_spaces


@dataclass(frozen=True)
class CandidateRecord:
    record: PlanRecord
    beneficiary_name: str
    family_name: str
    beneficiary_tokens: tuple[str, ...]
    candidate_tokens: tuple[str, ...]
    candidate_token_set: frozenset[str]


def build_candidate_record(record: PlanRecord) -> CandidateRecord:
    beneficiary_tokens = name_tokens(record.beneficiary_name)
    family_tokens = name_tokens(record.family_reference)
    candidate_tokens = tuple(dict.fromkeys(beneficiary_tokens + family_tokens))
    return CandidateRecord(
        record=record,
        beneficiary_name=normalize_name(record.beneficiary_name),
        family_name=normalize_name(record.family_reference),
        beneficiary_tokens=beneficiary_tokens,
        candidate_tokens=candidate_tokens,
        candidate_token_set=frozenset(candidate_tokens),
    )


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
            raise ValueError("CSV de aliases deve conter colunas nome_planilha e nome_pdf")
        for row in reader:
            left = normalize_spaces(row.get(left_field, ""))
            right = normalize_spaces(row.get(right_field, ""))
            if left and right:
                aliases[normalize_name(left)] = right
    return aliases


@lru_cache(maxsize=None)
def token_similarity(left: str, right: str) -> float:
    # Funcao pura: o mesmo par de tokens reaparece milhares de vezes durante o
    # casamento de nomes, entao memoizamos para evitar recalcular o
    # SequenceMatcher (parte mais cara de todo o processamento).
    if left == right:
        return 1.0
    if len(left) >= 4 and (left in right or right in left):
        return max(0.8, 0.95 - (abs(len(left) - len(right)) * 0.05))
    return difflib.SequenceMatcher(None, left, right).ratio()


@lru_cache(maxsize=None)
def full_name_ratio(query_normalized: str, beneficiary_name: str) -> float:
    # Igual ao token_similarity, este SequenceMatcher sobre o nome completo
    # repete os mesmos pares (nome da planilha x beneficiario) ao longo das
    # milhares de linhas, entao memoizamos o resultado.
    return difflib.SequenceMatcher(None, query_normalized, beneficiary_name).ratio()


def contiguous_prefix_bonus(query_tokens: tuple[str, ...], candidate_tokens: tuple[str, ...]) -> int:
    bonus = 0
    for query_token, candidate_token in zip(query_tokens, candidate_tokens):
        similarity = token_similarity(query_token, candidate_token)
        if similarity < 0.78:
            break
        bonus += int(similarity * 45)
    return bonus


def score_candidate(query_tokens: tuple[str, ...], query_name: str, candidate: CandidateRecord) -> int | None:
    if not query_tokens:
        return None
    if not candidate.candidate_tokens:
        return None

    query_normalized = normalize_name(query_name)
    exact_subset = set(query_tokens).issubset(candidate.candidate_token_set)
    similarities = [
        max(token_similarity(query_token, candidate_token) for candidate_token in candidate.candidate_tokens)
        for query_token in query_tokens
    ]
    min_similarity = min(similarities)
    average_similarity = sum(similarities) / len(similarities)
    exact_matches = sum(1 for similarity in similarities if similarity >= 0.999)
    strong_matches = sum(1 for similarity in similarities if similarity >= 0.84)
    full_ratio = full_name_ratio(query_normalized, candidate.beneficiary_name)

    ordered_bonus = 0
    if candidate.beneficiary_name == query_normalized:
        ordered_bonus += 300
    elif candidate.beneficiary_name.startswith(query_normalized):
        ordered_bonus += 220
    elif query_normalized in candidate.beneficiary_name:
        ordered_bonus += 150
    elif candidate.family_name.startswith(query_normalized):
        ordered_bonus += 120
    elif query_normalized in candidate.family_name:
        ordered_bonus += 80

    prefix_bonus = contiguous_prefix_bonus(query_tokens, candidate.beneficiary_tokens)
    if exact_subset:
        return (
            820
            + ordered_bonus
            + prefix_bonus
            + int(average_similarity * 60)
            + (exact_matches * 15)
            - max(0, len(candidate.candidate_tokens) - len(query_tokens)) * 2
        )

    if (
        len(query_tokens) >= 2
        and min_similarity >= 0.74
        and average_similarity >= 0.87
        and strong_matches >= len(query_tokens) - 1
    ):
        return 620 + ordered_bonus + prefix_bonus + int(average_similarity * 140) + int(full_ratio * 50)

    if len(query_tokens) == 1 and max(similarities) >= 0.9:
        return 560 + ordered_bonus + int(max(similarities) * 120)

    if (
        query_tokens[0] in candidate.candidate_token_set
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
        self.records_by_month: dict[tuple[int, int], list[CandidateRecord]] = defaultdict(list)
        self.match_cache: dict[tuple[tuple[int, int], str], MatchResult] = {}
        for record in records:
            self.records_by_month[month_key(record.competence)].append(build_candidate_record(record))

    @property
    def available_months(self) -> set[tuple[int, int]]:
        return set(self.records_by_month.keys())

    def match(self, workbook_name: str, competence) -> MatchResult:
        competence_key = month_key(competence)
        cache_key = (competence_key, normalize_name(workbook_name))
        cached = self.match_cache.get(cache_key)
        if cached is not None:
            return cached

        alias = self.aliases.get(normalize_name(workbook_name))
        search_name = alias or workbook_name
        tokens = name_tokens(search_name)
        if not tokens:
            result = MatchResult(status="sem_nome", note="Nome vazio ou invalido")
            self.match_cache[cache_key] = result
            return result

        records = self.records_by_month.get(competence_key, [])
        family_matches: dict[tuple[str, str], list[tuple[int, PlanRecord]]] = defaultdict(list)

        for candidate in records:
            score = score_candidate(tokens, search_name, candidate)
            if score is not None:
                key = (candidate.record.provider, candidate.record.family_key)
                family_matches[key].append((score, candidate.record))

        if not family_matches:
            result = MatchResult(status="nao_encontrado")
            self.match_cache[cache_key] = result
            return result

        family_scores = {
            key: max(score for score, _ in values)
            for key, values in family_matches.items()
        }
        top_score = max(family_scores.values())
        top_families = [key for key, score in family_scores.items() if score == top_score]

        if len(top_families) == 1:
            result = self._build_match_result(family_matches, top_families)
            self.match_cache[cache_key] = result
            return result

        best_names = {
            normalize_name(
                max(family_matches[key], key=lambda item: item[0])[1].beneficiary_name
            )
            for key in top_families
        }
        if len(best_names) == 1:
            result = self._build_match_result(family_matches, top_families)
            self.match_cache[cache_key] = result
            return result

        note_parts = []
        for key in top_families:
            best_record = max(family_matches[key], key=lambda item: item[0])[1]
            note_parts.append(
                f"{best_record.beneficiary_name} ({best_record.provider}, {best_record.family_value:.2f})"
            )
        result = MatchResult(status="ambiguo", note=" | ".join(note_parts))
        self.match_cache[cache_key] = result
        return result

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
