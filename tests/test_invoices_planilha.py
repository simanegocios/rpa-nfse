"""Testes da leitura da planilha inteira (load_invoices).

Partem do modelo versionado (solicitacoes/notas.exemplo.xlsx), mudam uma célula e
conferem que o erro aparece na leitura, antes de abrir o navegador, com a linha e a
coluna para a pessoa corrigir.
"""

from decimal import Decimal

import pytest
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from conftest import EXAMPLE_COMPANIES, EXAMPLE_INVOICES
from invoices import BRAZIL, InvoiceReadError, load_invoices

# Letra de cada coluna no modelo, lida do cabeçalho: os testes não quebram se a ordem mudar
COLUMN_LETTERS = {cell.value: get_column_letter(cell.column) for cell in load_workbook(EXAMPLE_INVOICES)["Notas"][1]}


def edited_example(tmp_path, edits: dict[str, object], row: int = 2, hidden_row: int | None = None) -> str:
    # Copia o modelo com as células trocadas: {coluna: valor} na linha indicada
    workbook = load_workbook(EXAMPLE_INVOICES)
    sheet = workbook["Notas"]
    header = {cell.value: cell.column for cell in sheet[1] if cell.value}
    for column, value in edits.items():
        # Atribuição direta: sheet.cell(..., value=None) não apaga a célula
        sheet.cell(row=row, column=header[column]).value = value
    if hidden_row:
        sheet.row_dimensions[hidden_row].hidden = True
    path = tmp_path / "notas.xlsx"
    workbook.save(path)
    return str(path)


# --- O modelo versionado ----------------------------------------------------------------

def test_example_spreadsheet_has_the_three_cases(example_invoices):
    """O modelo traz uma nota para tomador no Brasil, uma no exterior e uma com ISS retido."""
    brazil, abroad, withheld = example_invoices

    assert brazil.taker_document == "01685053000156"
    assert brazil.amount == Decimal("259.71")
    assert brazil.simples_rate == Decimal("8.39")
    assert (brazil.service_city, brazil.service_state) == ("Rio de Janeiro", "RJ")
    assert brazil.service_code == "04.12.01"
    assert brazil.nbs_code == "123012200"
    assert brazil.competence_date == "29/10/2026"
    assert brazil.iss_withholding is None

    assert abroad.taker_document == ""
    assert abroad.foreign_taker.country == "US"
    assert abroad.taker_label == "CLIENTE EXEMPLO LLC (Estados Unidos)"
    assert abroad.service_country == "US"
    assert abroad.municipal_code == ""  # prestação no exterior não tem código municipal
    assert abroad.foreign_trade.currency == "USD"
    assert abroad.foreign_trade.foreign_amount == Decimal("940.06")

    assert withheld.service_country == BRAZIL
    assert withheld.iss_withholding.rate == Decimal("2.00")


def test_example_spreadsheets_together_fail_on_purpose():
    """Os dois modelos juntos dão erro de propósito (documentado no CLAUDE.md).

    A empresa de exemplo tem 3 serviços e a coluna "servico" das notas está vazia: o RPA
    não escolhe sozinho, pede para a pessoa dizer qual serviço usar.
    """
    with pytest.raises(InvoiceReadError, match="tem 3 serviços na aba Serviços"):
        load_invoices(str(EXAMPLE_INVOICES), str(EXAMPLE_COMPANIES))


# --- Erros com linha e coluna -----------------------------------------------------------

def test_numeric_cnpj_points_to_the_cell(tmp_path):
    path = edited_example(tmp_path, {"cnpj_emissor": 11222333000181})
    letter = COLUMN_LETTERS["cnpj_emissor"]
    with pytest.raises(InvoiceReadError, match=rf"Linha 2, coluna {letter} \(cnpj_emissor\): .*zeros à esquerda"):
        load_invoices(path)


def test_empty_required_cell(tmp_path):
    path = edited_example(tmp_path, {"valor": None})
    letter = COLUMN_LETTERS["valor"]
    with pytest.raises(InvoiceReadError, match=rf"Linha 2, coluna {letter} \(valor\): a célula está vazia"):
        load_invoices(path)


def test_error_in_a_later_row(tmp_path):
    path = edited_example(tmp_path, {"data_competencia": "2026-10-29"}, row=4)
    letter = COLUMN_LETTERS["data_competencia"]
    with pytest.raises(InvoiceReadError, match=rf"Linha 4, coluna {letter} \(data_competencia\): data inválida"):
        load_invoices(path)


def test_formula_without_saved_value(tmp_path):
    """Planilha gerada por script, sem passar pelo Excel, tem fórmula sem valor calculado.

    Ler como vazio seria perigoso (o valor poderia vir da planilha de empresas): é recusada.
    """
    path = edited_example(tmp_path, {"valor": "=100+159.71"})
    with pytest.raises(InvoiceReadError, match="a fórmula não tem valor calculado"):
        load_invoices(path)


def test_hidden_row_is_refused(tmp_path):
    """Linha oculta ou filtrada não é emitida: a pessoa não está vendo essa nota."""
    path = edited_example(tmp_path, {}, hidden_row=3)
    with pytest.raises(InvoiceReadError, match="Linha 3: a linha está oculta ou filtrada"):
        load_invoices(path)


def test_value_in_a_column_without_header(tmp_path):
    workbook = load_workbook(EXAMPLE_INVOICES)
    workbook["Notas"].cell(row=2, column=60, value="anotação solta")
    path = tmp_path / "notas.xlsx"
    workbook.save(path)
    with pytest.raises(InvoiceReadError, match="coluna sem cabeçalho"):
        load_invoices(str(path))


# --- O "-" (vazio de propósito) ---------------------------------------------------------

def test_dash_in_municipal_code_means_no_code(tmp_path):
    """Município sem código complementar (ex.: Nova Lima/MG): "-" segue sem preencher."""
    path = edited_example(tmp_path, {"codigo_complementar_municipal": "-"})
    assert load_invoices(path)[0].municipal_code == ""


def test_empty_municipal_code_is_still_an_error(tmp_path):
    """A célula vazia continua erro, para um código esquecido não passar."""
    path = edited_example(tmp_path, {"codigo_complementar_municipal": None})
    with pytest.raises(InvoiceReadError, match="codigo_complementar_municipal"):
        load_invoices(path)


def test_dash_in_a_required_column_is_an_error(tmp_path):
    path = edited_example(tmp_path, {"descricao_do_servico": "-"})
    with pytest.raises(InvoiceReadError, match="deixa o campo vazio de propósito, mas ele é obrigatório"):
        load_invoices(path)


# --- O arquivo --------------------------------------------------------------------------

def test_only_xlsx_is_accepted(tmp_path):
    path = tmp_path / "notas.csv"
    path.write_text("cnpj_emissor;valor\n", encoding="utf-8")
    with pytest.raises(InvoiceReadError, match="não é aceito; salve a planilha como .xlsx"):
        load_invoices(str(path))


def test_missing_file_names_the_env_variable(tmp_path):
    with pytest.raises(InvoiceReadError, match="confira o INVOICES_PATH"):
        load_invoices(str(tmp_path / "nao-existe.xlsx"))


def test_renamed_csv_is_not_a_valid_xlsx(tmp_path):
    path = tmp_path / "notas.xlsx"
    path.write_text("cnpj_emissor;valor\n", encoding="utf-8")
    with pytest.raises(InvoiceReadError, match="não é um .xlsx válido"):
        load_invoices(str(path))
