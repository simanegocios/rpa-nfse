from datetime import datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from invoices import (
    COLUMNS, COMPANIES_SHEET_NAME, COMPANIES_TEMPLATE_PATH, COMPANY_COLUMNS, SHEET_NAME, TEMPLATE_PATH,
    COMPANY_WORK_SITE_COLUMNS, WORK_SITE_COLUMNS,
)

# O modelo de notas traz as colunas da obra no fim; ficam vazias nas notas sem obra
INVOICE_COLUMNS = (*COLUMNS, *WORK_SITE_COLUMNS)
# O de empresas traz a razão social logo depois do CNPJ, só para a pessoa reconhecer
# a empresa: o script não lê essa coluna. Da obra, só o CEP e o número, para quem
# emite sempre para a mesma obra
COMPANY_TEMPLATE_COLUMNS = (
    COMPANY_COLUMNS[0], "razao_social", *COMPANY_COLUMNS[1:], *COMPANY_WORK_SITE_COLUMNS,
)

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
    "cnpj_emissor": 20, "razao_social": 40, "data_competencia": 18, "documento_tomador": 20,
    "municipio_prestacao": 24, "codigo_tributacao_nacional": 26, "codigo_complementar_municipal": 30,
    "codigo_nbs": 16, "descricao_do_servico": 60,
    "obra_cep": 12, "obra_numero": 12, "obra_complemento": 20, "obra_bairro": 24, "obra_logradouro": 36,
    "obra_inscricao_imobiliaria": 26,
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
    "municipio_prestacao": "Rio de Janeiro/RJ",
    "codigo_tributacao_nacional": "04.12.01",
    "codigo_complementar_municipal": "04.12.01.001",
    "codigo_nbs": "1.2301.22.00",
    "descricao_do_servico": "Descrição do serviço prestado no mês.",
    "valor": Decimal("259.71"),
    "iss_retido": "Não",
    "aliquota_simples": Decimal("8.39"),
}
# Na planilha de empresas, a mesma linha sem os campos que mudam a cada nota
COMPANY_EXAMPLE_ROW = {
    **{column: EXAMPLE_ROW.get(column) for column in COMPANY_TEMPLATE_COLUMNS},
    "razao_social": "EMPRESA EXEMPLO LTDA",
}


def write_workbook(rows: list[dict[str, object]], path: Path, sheet_name: str = SHEET_NAME, columns: tuple[str, ...] = INVOICE_COLUMNS):
    # Grava a planilha no formato lido por load_invoices (aba Notas ou Empresas),
    # com os formatos e as listas suspensas já aplicados nas linhas livres
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = sheet_name
    sheet.freeze_panes = "A2"

    for index, column in enumerate(columns, start=1):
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
        for index, column in enumerate(columns, start=1):
            sheet.cell(row=line, column=index).value = row.get(column)
    workbook.save(path)


if __name__ == "__main__":
    write_workbook([EXAMPLE_ROW], Path(TEMPLATE_PATH))
    print("Modelo de notas gerado em", TEMPLATE_PATH)
    write_workbook([COMPANY_EXAMPLE_ROW], Path(COMPANIES_TEMPLATE_PATH), COMPANIES_SHEET_NAME, COMPANY_TEMPLATE_COLUMNS)
    print("Modelo de empresas gerado em", COMPANIES_TEMPLATE_PATH)
