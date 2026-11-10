from datetime import datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from invoices import COLUMNS, SHEET_NAME, TEMPLATE_PATH

# Até onde vão os formatos e as listas suspensas para o analista preencher
LAST_ROW = 1000
TEXT_FORMAT = "@"
# Fora destas colunas tudo é Texto: é o que preserva os zeros à esquerda e impede o
# Excel de converter "04.12.01" em data. O regime fica em Geral porque a lista
# suspensa grava um número simples
NUMBER_FORMATS = {
    "data_competencia": "dd/mm/yyyy",
    "regime_simples": "General",
    "valor": "#,##0.00",
    "aliquota_simples": "0.00",
}
COLUMN_WIDTHS = {
    "cnpj_emissor": 20, "data_competencia": 16, "documento_tomador": 20, "nome_tomador": 40,
    "municipio_prestacao": 24, "codigo_tributacao_nacional": 26, "codigo_complementar_municipal": 30,
    "codigo_nbs": 16, "descricao_do_servico": 60,
}
DROPDOWNS = {
    "info_ibs_cbs": '"Sim,Não"',
    "iss_retido": '"Sim,Não"',
    "regime_simples": '"1,2,3"',
}
EXAMPLE_ROW = {
    "cnpj_emissor": "00000000000000",
    "data_competencia": datetime(2026, 10, 29),
    "info_ibs_cbs": "Não",
    "regime_simples": 1,
    "documento_tomador": "01685053000156",
    "nome_tomador": "Cliente de Teste",
    "municipio_prestacao": "Rio de Janeiro/RJ",
    "codigo_tributacao_nacional": "04.12.01",
    "codigo_complementar_municipal": "04.12.01.001",
    "codigo_nbs": "1.2301.22.00",
    "descricao_do_servico": "Descrição do serviço prestado no mês.",
    "valor": Decimal("259.71"),
    "iss_retido": "Não",
    "aliquota_simples": Decimal("8.39"),
}


def write_workbook(rows: list[dict[str, object]], path: Path):
    # Grava a planilha no formato lido por load_invoices, com os formatos e as
    # listas suspensas já aplicados nas linhas livres
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET_NAME
    sheet.freeze_panes = "A2"

    for index, column in enumerate(COLUMNS, start=1):
        letter = get_column_letter(index)
        sheet.cell(row=1, column=index, value=column).font = Font(bold=True)
        sheet.column_dimensions[letter].width = COLUMN_WIDTHS.get(column, 14)
        number_format = NUMBER_FORMATS.get(column, TEXT_FORMAT)
        for line in range(2, LAST_ROW + 1):
            sheet.cell(row=line, column=index).number_format = number_format
        if column in DROPDOWNS:
            validation = DataValidation(
                type="list", formula1=DROPDOWNS[column], allow_blank=True,
                showErrorMessage=True, errorTitle=column, error="Escolha uma opção da lista.",
            )
            sheet.add_data_validation(validation)
            validation.add(f"{letter}2:{letter}{LAST_ROW}")

    for line, row in enumerate(rows, start=2):
        for index, column in enumerate(COLUMNS, start=1):
            sheet.cell(row=line, column=index).value = row.get(column)
    workbook.save(path)


if __name__ == "__main__":
    write_workbook([EXAMPLE_ROW], Path(TEMPLATE_PATH))
    print("Modelo gerado em", TEMPLATE_PATH)
