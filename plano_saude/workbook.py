from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.workbook.properties import CalcProperties

from .matching import PlanLookup
from .models import PlanRecord
from .text_utils import excel_month, month_key, normalize_name


def looks_like_rateio_sheet(worksheet) -> bool:
    headers = {
        column: normalize_name(str(worksheet.cell(row=1, column=column).value or ""))
        for column in range(1, 11)
    }
    # Colunas estruturais que toda aba de rateio precisa ter no cabecalho.
    required = {
        1: "ID",
        2: "ID COLABORADOR",
        4: "MES",
        5: "HORAS MES",
        6: "GP",
        7: "HORAS TRABALHADAS",
        8: "PROPORCAO DE HORA",
    }
    if any(headers[column] != expected for column, expected in required.items()):
        return False
    if headers[3] not in {"", "NOME COLABORADOR"}:
        return False
    # VALOR PLANO (9) e VALOR FINAL (10) sao opcionais: se a aba ainda nao tiver
    # essas colunas, elas serao criadas durante o preenchimento. So rejeitamos
    # quando ja existe um cabecalho diferente nessas posicoes.
    if headers[9] not in {"", "VALOR PLANO"}:
        return False
    if headers[10] not in {"", "VALOR FINAL"}:
        return False
    return True


def ensure_value_headers(worksheet) -> None:
    """Garante os cabecalhos VALOR PLANO/VALOR FINAL nas colunas 9 e 10."""
    if normalize_name(str(worksheet.cell(row=1, column=9).value or "")) != "VALOR PLANO":
        worksheet.cell(row=1, column=9, value="VALOR PLANO")
    if normalize_name(str(worksheet.cell(row=1, column=10).value or "")) != "VALOR FINAL":
        worksheet.cell(row=1, column=10, value="VALOR FINAL")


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


def _resolved_cell_value(worksheet, data_worksheet, row_number: int, column: int):
    """Valor da celula, preferindo o resultado calculado quando for formula.

    Na pasta carregada normalmente uma celula com formula devolve o texto da
    formula (ex.: "=XLOOKUP(...)"). Nesse caso usamos o valor cacheado pelo
    Excel (data_only). Para celulas comuns, mantemos o valor original.
    """
    value = worksheet.cell(row=row_number, column=column).value
    if isinstance(value, str) and value.startswith("="):
        return data_worksheet.cell(row=row_number, column=column).value
    return value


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
    # Copia auxiliar so com os valores calculados das formulas. O nome do
    # colaborador costuma vir de um XLOOKUP/PROCV, entao na pasta normal a
    # celula devolve o texto da formula em vez do nome. Aqui lemos o resultado
    # ja calculado pelo Excel sem perder as formulas da pasta que sera salva.
    data_workbook = load_workbook(template_path, data_only=True)
    available_months = lookup.available_months
    updated_rows = 0
    target_rows = 0
    conference_rows: list[list[object]] = []

    for worksheet in workbook.worksheets:
        if not looks_like_rateio_sheet(worksheet):
            continue

        ensure_value_headers(worksheet)
        data_worksheet = data_workbook[worksheet.title]

        for row_number in range(2, worksheet.max_row + 1):
            workbook_name = _resolved_cell_value(
                worksheet, data_worksheet, row_number, 3
            )
            competence_value = _resolved_cell_value(
                worksheet, data_worksheet, row_number, 4
            )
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
