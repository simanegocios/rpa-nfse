"""Gera os modelos solicitacoes/notas.exemplo.xlsx e solicitacoes/empresas.exemplo.xlsx.

Uso: python build_templates.py. As colunas e a ordem de cada aba ficam em
INVOICE_COLUMNS, COMPANY_TEMPLATE_COLUMNS e SERVICE_TEMPLATE_COLUMNS; formatos,
larguras e listas suspensas em NUMBER_FORMATS, COLUMN_WIDTHS, DROPDOWNS e
LONG_DROPDOWNS; as linhas de exemplo em *_EXAMPLE_ROW(S); write_workbook grava.

Ninguém importa este módulo. As colunas vêm de invoices.py: ao criar uma
coluna lá, acrescente-a aqui e rode o script de novo.
"""

from datetime import datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from countries import COUNTRIES
from currencies import CURRENCIES
from invoices import (
    COLUMNS, COMPANIES_SHEET_NAME, COMPANIES_TEMPLATE_PATH, FOREIGN_TAKER_COLUMNS, FOREIGN_TRADE_COLUMNS,
    ISS_WITHHELD_BY, ISS_WITHHOLDING_COLUMNS, NIF_REASONS, PARTY_LINKS, PROVIDER_SUPPORT, SERVICE_COUNTRY_COLUMN,
    SERVICE_KEY_COLUMN, SERVICE_MODES, SERVICES_SHEET_NAME, SHEET_NAME, TAKER_LOCATION_COLUMN, TAKER_LOCATIONS,
    TAKER_SUPPORT, TEMPLATE_PATH, TEMPORARY_GOODS, TAKER_COLUMNS, WORK_SITE_COLUMNS,
)


def with_iss_columns(columns: tuple[str, ...]) -> tuple[str, ...]:
    # Quem retém e a alíquota do ISS retido ficam logo depois de iss_retido
    position = columns.index("iss_retido") + 1
    return (*columns[:position], *ISS_WITHHOLDING_COLUMNS, *columns[position:])


# O modelo de notas começa pelo que muda a cada nota, com o serviço (vazio: a nota não usa
# a aba Serviços) e o tomador (no Brasil, só o documento; no exterior, nome e endereço);
# depois os dados fixos do emissor, o país da prestação e o comércio exterior. A obra fica
# no fim. As colunas que não se aplicam ficam vazias
FIRST_COLUMNS = (
    "cnpj_emissor", SERVICE_KEY_COLUMN, "data_competencia", "valor", "descricao_do_servico", TAKER_LOCATION_COLUMN,
    "documento_tomador", *FOREIGN_TAKER_COLUMNS,
)
INVOICE_COLUMNS = with_iss_columns((
    *FIRST_COLUMNS, *(column for column in COLUMNS if column not in FIRST_COLUMNS),
    SERVICE_COUNTRY_COLUMN, *FOREIGN_TRADE_COLUMNS, *WORK_SITE_COLUMNS,
))
# Na planilha de empresas, a aba Empresas fica com o que é do emissor: razão social,
# contato e regime tributário (só para a pessoa reconhecer a empresa; o script não lê
# essas colunas), o regime e as alíquotas, que mudam todo mês pelo RBT12. Qualquer outra
# coluna herdável (exceto o tomador) também é aceita nela
COMPANY_TEMPLATE_COLUMNS = (
    "cnpj_emissor", "razao_social", "contato", "regime_tributario", "regime_simples", "info_ibs_cbs",
    "aliquota_simples", "aliquota_iss_retido",
)
# A aba Serviços fica com o que é de cada serviço. A razão social repete a da aba
# Empresas só para a pessoa reconhecer o emissor (o script não a lê). O valor em moeda
# estrangeira fica na nota, e o tomador (opcional, no fim) só se preenche quando o serviço
# é sempre prestado ao mesmo cliente
SERVICE_TEMPLATE_COLUMNS = with_iss_columns((
    "cnpj_emissor", "razao_social", SERVICE_KEY_COLUMN, "codigo_tributacao_nacional", "codigo_complementar_municipal", "codigo_nbs",
    "descricao_do_servico", "municipio_prestacao", "iss_retido", SERVICE_COUNTRY_COLUMN,
    *(column for column in FOREIGN_TRADE_COLUMNS if column != "valor_moeda_estrangeira"), *WORK_SITE_COLUMNS,
    *TAKER_COLUMNS,
))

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
    "aliquota_iss_retido": "0.00",
    "valor_moeda_estrangeira": "#,##0.00",
}
COLUMN_WIDTHS = {
    "cnpj_emissor": 20, "razao_social": 40, SERVICE_KEY_COLUMN: 28, "contato": 30, "regime_tributario": 22,
    "data_competencia": 18, "documento_tomador": 20,
    "municipio_prestacao": 24, "codigo_tributacao_nacional": 26, "codigo_complementar_municipal": 30,
    "codigo_nbs": 16, "descricao_do_servico": 60,
    "obra_cep": 12, "obra_numero": 12, "obra_complemento": 20, "obra_bairro": 24, "obra_logradouro": 36,
    "obra_inscricao_imobiliaria": 26,
    TAKER_LOCATION_COLUMN: 20, "nome_tomador": 30, "logradouro_tomador": 30, "complemento_tomador": 20,
    "bairro_tomador": 20, "cidade_tomador": 20, "regiao_tomador": 20, "pais_tomador": 22, "motivo_nao_nif": 22,
    SERVICE_COUNTRY_COLUMN: 22, "modo_prestacao": 26, "vinculo_partes": 34, "valor_moeda_estrangeira": 22,
    "mecanismo_apoio_prestador": 40, "mecanismo_apoio_tomador": 40, "movimentacao_temp_bens": 34,
    "compartilhar_mdic": 18, "iss_retido_por": 16, "aliquota_iss_retido": 20,
}
DROPDOWNS = {
    "info_ibs_cbs": '"Sim,Não"',
    "iss_retido": '"Sim,Não"',
    "iss_retido_por": f'"{",".join(ISS_WITHHELD_BY)}"',
    "regime_simples": '"1,2,3"',
    "compartilhar_mdic": '"Sim,Não"',
}
# Listas longas ou com vírgula no texto (a lista escrita na validação tem limite de 255
# caracteres e usa a vírgula como separador): ficam numa aba oculta e a validação
# aponta para o intervalo
LISTS_SHEET_NAME = "Listas"
LONG_DROPDOWNS = {
    TAKER_LOCATION_COLUMN: list(TAKER_LOCATIONS),
    "pais_tomador": list(COUNTRIES.values()),
    "motivo_nao_nif": list(NIF_REASONS),
    SERVICE_COUNTRY_COLUMN: ["Brasil", *COUNTRIES.values()],
    "modo_prestacao": list(SERVICE_MODES),
    "vinculo_partes": list(PARTY_LINKS),
    # Siglas ISO 4217; a leitura também aceita o número (840), de planilhas antigas
    "moeda": list(CURRENCIES),
    "mecanismo_apoio_prestador": list(PROVIDER_SUPPORT),
    "mecanismo_apoio_tomador": list(TAKER_SUPPORT),
    "movimentacao_temp_bens": list(TEMPORARY_GOODS),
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
# Nota para um tomador no exterior sem NIF, com a prestação também no exterior: sem
# documento, município e código complementar, e com o comércio exterior preenchido
FOREIGN_EXAMPLE_ROW = {
    **{column: value for column, value in EXAMPLE_ROW.items()
       if column not in ("documento_tomador", "municipio_prestacao", "codigo_complementar_municipal")},
    "valor": Decimal("5142.04"),
    "descricao_do_servico": "Serviço prestado a cliente no exterior.",
    "codigo_tributacao_nacional": "17.06.01",
    "codigo_nbs": "1.1406.19.00",
    "aliquota_simples": Decimal("9.60"),
    TAKER_LOCATION_COLUMN: "Exterior",
    "nome_tomador": "CLIENTE EXEMPLO LLC",
    "logradouro_tomador": "Main Street",
    "numero_tomador": "100",
    "bairro_tomador": "Downtown",
    "cidade_tomador": "Denver",
    "codigo_postal": "80220",
    "regiao_tomador": "Colorado",
    "pais_tomador": "Estados Unidos",
    "motivo_nao_nif": "Dispensado do NIF",
    SERVICE_COUNTRY_COLUMN: "Estados Unidos",
    "modo_prestacao": "Consumo no Exterior",
    "vinculo_partes": "Sem vínculo com o tomador/ Prestador",
    "moeda": "USD",
    "valor_moeda_estrangeira": Decimal("940.06"),
    "mecanismo_apoio_prestador": "Nenhum",
    "mecanismo_apoio_tomador": "Nenhum",
    "movimentacao_temp_bens": "Não",
    "compartilhar_mdic": "Não",
}
# Nota com o ISS retido pelo tomador: quem retém e a alíquota do ISS retido (1,8% a 5%)
ISS_WITHHELD_EXAMPLE_ROW = {
    **EXAMPLE_ROW,
    "valor": Decimal("500.00"),
    "descricao_do_servico": "Serviço com ISS retido pelo tomador.",
    "codigo_tributacao_nacional": "17.02.02",
    "codigo_complementar_municipal": "17.02.02.001",
    "codigo_nbs": "1.1806.40.00",
    "iss_retido": "Sim",
    "iss_retido_por": "Tomador",
    "aliquota_iss_retido": Decimal("2.00"),
    "aliquota_simples": Decimal("9.35"),
}
# Na planilha de empresas, a mesma empresa dos exemplos de notas
COMPANY_EXAMPLE_ROW = {
    **{column: EXAMPLE_ROW.get(column) for column in COMPANY_TEMPLATE_COLUMNS},
    "razao_social": "EMPRESA EXEMPLO LTDA",
    "contato": "Nome do contato",
    "regime_tributario": "Simples Nacional",
    "aliquota_iss_retido": Decimal("2.00"),
}
# Um serviço para cada nota de exemplo, sem os campos que mudam a cada nota e sem os que
# ficam na empresa. O tomador fica vazio
SERVICE_EXAMPLE_ROWS = [
    {**{column: row.get(column) for column in SERVICE_TEMPLATE_COLUMNS
        if column not in (*TAKER_COLUMNS, "aliquota_iss_retido")},
     SERVICE_KEY_COLUMN: name, "razao_social": COMPANY_EXAMPLE_ROW["razao_social"]}
    for name, row in (("Consultoria", EXAMPLE_ROW), ("Serviço no exterior", FOREIGN_EXAMPLE_ROW),
                      ("Consultoria com ISS retido", ISS_WITHHELD_EXAMPLE_ROW))
]


def write_workbook(path: Path, sheets: list[tuple[str, tuple[str, ...], list[dict[str, object]]]]):
    # Grava a planilha no formato lido por load_invoices, uma aba por (nome, colunas,
    # linhas), com os formatos e as listas suspensas já aplicados nas linhas livres. As
    # abas dividem a aba oculta de listas, que fica por último
    workbook = Workbook()
    data_sheets = []
    for position, (sheet_name, _, _) in enumerate(sheets):
        sheet = workbook.active if position == 0 else workbook.create_sheet(sheet_name)
        sheet.title = sheet_name
        data_sheets.append(sheet)
    lists = None
    list_ranges: dict[str, str] = {}  # coluna -> intervalo da lista na aba oculta

    for sheet, (_, columns, rows) in zip(data_sheets, sheets):
        sheet.freeze_panes = "A2"
        for index, column in enumerate(columns, start=1):
            letter = get_column_letter(index)
            sheet.cell(row=1, column=index, value=column).font = Font(bold=True)
            sheet.column_dimensions[letter].width = COLUMN_WIDTHS.get(column, 14)
            number_format = NUMBER_FORMATS.get(column, TEXT_FORMAT)
            for line in range(2, LAST_ROW + 1):
                sheet.cell(row=line, column=index).number_format = number_format
            formula = DROPDOWNS.get(column)
            if column in LONG_DROPDOWNS:
                if column not in list_ranges:
                    if lists is None:
                        lists = workbook.create_sheet(LISTS_SHEET_NAME)
                        lists.sheet_state = "hidden"
                    list_column = get_column_letter(len(list_ranges) + 1)
                    lists[f"{list_column}1"] = column
                    for line, option in enumerate(LONG_DROPDOWNS[column], start=2):
                        lists[f"{list_column}{line}"] = option
                    last = len(LONG_DROPDOWNS[column]) + 1
                    list_ranges[column] = f"{LISTS_SHEET_NAME}!${list_column}$2:${list_column}${last}"
                formula = list_ranges[column]
            if formula:
                validation = DataValidation(
                    type="list", formula1=formula, allow_blank=True,
                    showErrorMessage=True, errorTitle=column, error="Escolha uma opção da lista.",
                )
                sheet.add_data_validation(validation)
                validation.add(f"{letter}2:{letter}{LAST_ROW}")

        for line, row in enumerate(rows, start=2):
            for index, column in enumerate(columns, start=1):
                sheet.cell(row=line, column=index).value = row.get(column)
    workbook.save(path)


if __name__ == "__main__":
    write_workbook(Path(TEMPLATE_PATH),
                   [(SHEET_NAME, INVOICE_COLUMNS, [EXAMPLE_ROW, FOREIGN_EXAMPLE_ROW, ISS_WITHHELD_EXAMPLE_ROW])])
    print("Modelo de notas gerado em", TEMPLATE_PATH)
    write_workbook(Path(COMPANIES_TEMPLATE_PATH), [
        (COMPANIES_SHEET_NAME, COMPANY_TEMPLATE_COLUMNS, [COMPANY_EXAMPLE_ROW]),
        (SERVICES_SHEET_NAME, SERVICE_TEMPLATE_COLUMNS, SERVICE_EXAMPLE_ROWS),
    ])
    print("Modelo de empresas gerado em", COMPANIES_TEMPLATE_PATH)
