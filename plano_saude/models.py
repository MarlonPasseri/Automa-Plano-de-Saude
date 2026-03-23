from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from pathlib import Path


@dataclass(frozen=True)
class PlanRecord:
    provider: str
    competence: dt.date
    source_pdf: str
    family_key: str
    family_reference: str
    beneficiary_name: str
    individual_value: float
    family_value: float


@dataclass
class ParseOutcome:
    records: list[PlanRecord] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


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
