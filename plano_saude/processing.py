from __future__ import annotations

from pathlib import Path
from typing import Callable

from .matching import PlanLookup, load_aliases
from .models import ProcessingOptions, ProcessingResult
from .parsers import extract_plan_records
from .text_utils import emit_log
from .workbook import create_summary_workbook, update_template_workbook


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
