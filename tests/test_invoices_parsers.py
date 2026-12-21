"""Testes das regras de cada célula da planilha (parsers do invoices.py).

Cada parser recebe o valor como o openpyxl entrega (texto, número, data) e devolve o
valor pronto para o portal, ou levanta ValueError com a explicação. São as regras que
impedem uma nota errada de ser emitida: por isso cada teste diz qual erro ele evita.
"""

from datetime import date, datetime
from decimal import Decimal

import pytest

from invoices import (
    PARTY_LINKS, SERVICE_MODES, choice_parser, country_parser, normalize_text, number_from_float, parse_amount,
    parse_city_state, parse_cnpj, parse_competence_date, parse_currency_code, parse_iss_rate, parse_municipal_code,
    parse_nbs_code, parse_percent, parse_postal_code, parse_service_code, parse_simples_rate, parse_simples_regime,
    parse_street_number, parse_taker_document, parse_text, parse_two_decimals, parse_yes_no,
)


# --- Documentos (CNPJ e CPF) -----------------------------------------------------------
# Documento errado emite uma nota definitiva para outra pessoa: é a regra mais crítica.

@pytest.mark.parametrize("value", ["11.222.333/0001-81", "11222333000181", " 11.222.333/0001-81 "])
def test_cnpj_with_or_without_punctuation(value):
    """O CNPJ vale com ou sem pontuação e sai só com os 14 caracteres."""
    assert parse_cnpj(value) == "11222333000181"


def test_alphanumeric_cnpj():
    """CNPJ alfanumérico (vigente desde 07/2026), com o exemplo oficial da Receita."""
    assert parse_cnpj("12.ABC.345/01DE-35") == "12ABC34501DE35"
    assert parse_cnpj("12abc34501de35") == "12ABC34501DE35"


def test_cnpj_with_wrong_check_digit():
    """Um dígito trocado na digitação é pego pelo dígito verificador."""
    with pytest.raises(ValueError, match="dígito verificador"):
        parse_cnpj("11.222.333/0001-82")


@pytest.mark.parametrize("value", [11222333000181, 1685053000156.0])
def test_numeric_document_is_refused(value):
    """Documento em célula numérica é recusado e nunca completado com zeros.

    O Excel corta os zeros à esquerda: 01685053000156 vira 1685053000156. Completar seria
    adivinhar, porque 11 dígitos podem ser um CPF ou um CNPJ cortado.
    """
    with pytest.raises(ValueError, match="zeros à esquerda"):
        parse_cnpj(value)
    with pytest.raises(ValueError, match="zeros à esquerda"):
        parse_taker_document(value)


def test_taker_cpf():
    assert parse_taker_document("529.982.247-25") == "52998224725"


def test_taker_cnpj():
    assert parse_taker_document("01.685.053/0001-56") == "01685053000156"


@pytest.mark.parametrize("value, message", [
    ("529.982.247-24", "dígito verificador"),  # último dígito trocado
    ("111.111.111-11", "dígito verificador"),  # passa na conta, mas não existe
    ("1685053000156", "documento inválido"),  # CNPJ colado sem o zero à esquerda (13 dígitos)
])
def test_invalid_taker_document(value, message):
    with pytest.raises(ValueError, match=message):
        parse_taker_document(value)


# --- Valores ----------------------------------------------------------------------------

@pytest.mark.parametrize("value, expected", [
    ("1.234,56", Decimal("1234.56")),
    ("R$ 1.234,56", Decimal("1234.56")),
    ("R$\u00a0259,71", Decimal("259.71")),  # espaço não separável, que o Excel põe na moeda
    ("500", Decimal("500")),
])
def test_amount_in_brazilian_format(value, expected):
    assert parse_amount(value) == expected


def test_amount_with_dot_as_decimal_separator_is_refused():
    """"259.71" viraria 25971 se o ponto fosse tratado como milhar: é recusado."""
    with pytest.raises(ValueError, match="1.234,56"):
        parse_amount("259.71")


def test_float_noise_from_excel_is_removed():
    """O Excel guarda 259,71 como 259.70999999...: isso é ruído e vira 259.71."""
    assert number_from_float(259.70999999999998) == Decimal("259.71")


def test_more_than_two_decimals_is_refused():
    """A máscara do portal tem 2 casas: 0,879 viraria 8,79. Melhor recusar."""
    with pytest.raises(ValueError, match="2 casas"):
        parse_two_decimals(1234.565)
    with pytest.raises(ValueError, match="2 casas"):
        parse_two_decimals("0,879")


def test_numeric_cell_amount():
    assert parse_two_decimals(500) == Decimal("500")
    assert parse_two_decimals(259.71) == Decimal("259.71")


# --- Alíquotas --------------------------------------------------------------------------

def test_percent_as_text():
    assert parse_percent("8,39") == Decimal("8.39")
    assert parse_percent("4,50%") == Decimal("4.50")


def test_percent_cell_stores_a_fraction():
    """Em célula com formato de %, o Excel guarda 8,39% como 0.0839."""
    assert parse_percent(0.0839, is_percent_format=True) == Decimal("8.39")


def test_simples_rate_below_one_is_refused():
    """0,08 sem formato de % quase sempre era 8%: recusar evita uma alíquota 100 vezes menor."""
    with pytest.raises(ValueError, match="alíquota inválida"):
        parse_simples_rate(0.08)


def test_simples_rate_of_100_or_more_is_refused():
    with pytest.raises(ValueError, match="alíquota inválida"):
        parse_simples_rate("100")


@pytest.mark.parametrize("value", ["2", "5", "1,80"])
def test_iss_rate_inside_legal_range(value):
    assert Decimal("1.8") <= parse_iss_rate(value) <= Decimal("5")


def test_iss_rate_catches_simples_rate_in_wrong_column():
    """9,35 é uma alíquota do Simples digitada na coluna do ISS retido."""
    with pytest.raises(ValueError, match="alíquota do ISS inválida"):
        parse_iss_rate("9,35")


def test_iss_rate_fraction_without_percent_format_gives_a_hint():
    with pytest.raises(ValueError, match="formate a célula como %"):
        parse_iss_rate(0.02)
    assert parse_iss_rate(0.02, is_percent_format=True) == Decimal("2.00")


# --- Datas, Sim/Não e regime ------------------------------------------------------------

@pytest.mark.parametrize("value", [date(2026, 11, 3), datetime(2026, 11, 3, 15, 30), "03/11/2026", " 03/11/2026 "])
def test_competence_date(value):
    assert parse_competence_date(value) == "03/11/2026"


@pytest.mark.parametrize("value", ["2026-11-03", "31/02/2026", 46000])
def test_invalid_competence_date(value):
    with pytest.raises(ValueError, match="data inválida"):
        parse_competence_date(value)


@pytest.mark.parametrize("value, expected", [("Sim", True), ("S", True), ("NÃO", False), ("nao", False), ("n", False)])
def test_yes_no(value, expected):
    assert parse_yes_no(value) is expected


def test_yes_no_rejects_anything_else():
    with pytest.raises(ValueError, match="Sim ou Não"):
        parse_yes_no("talvez")


def test_simples_regime_from_numeric_cell():
    """Em célula numérica o regime chega como 1.0, que o <select> do portal não reconhece."""
    assert parse_simples_regime(1.0) == "1"
    with pytest.raises(ValueError, match="regime inválido"):
        parse_simples_regime("4")


# --- Códigos do serviço -----------------------------------------------------------------

@pytest.mark.parametrize("value", ["17.06.01", "170601", " 17.06.01 "])
def test_national_service_code_always_with_dots(value):
    """O portal mostra "17.06.01 - ...": o script procura a opção com os pontos."""
    assert parse_service_code(value) == "17.06.01"


def test_invalid_national_service_code():
    with pytest.raises(ValueError, match="código de tributação nacional inválido"):
        parse_service_code("17.6.1")


def test_municipal_code_without_spaces():
    """Um espaço colado de PDF (até o não separável) fazia a busca no portal esperar até o fim."""
    assert parse_municipal_code("04.12.01\u00a0.001") == "04.12.01.001"
    with pytest.raises(ValueError, match="código complementar municipal inválido"):
        parse_municipal_code("04.12.01")


def test_nbs_code_returns_only_digits():
    """O portal acha o NBS pelos dígitos: 1.2301.22.00 vira 123012200."""
    assert parse_nbs_code("1.2301.22.00") == "123012200"
    assert parse_nbs_code("123012200") == "123012200"
    with pytest.raises(ValueError, match="código NBS inválido"):
        parse_nbs_code("1.2301.22")


def test_text_column_converted_to_date_by_excel():
    """"04.12.01" em célula Geral pode virar data: o original se perdeu, então pede para redigitar."""
    with pytest.raises(ValueError, match="converteu o conteúdo em data"):
        parse_text(date(2001, 12, 4))
    with pytest.raises(ValueError, match="esperava um texto"):
        parse_text(170601)


# --- Endereços --------------------------------------------------------------------------

def test_city_and_state():
    """A busca de município do portal não aceita "/": cidade e UF são separadas."""
    assert parse_city_state("Rio Claro/rj") == ("Rio Claro", "RJ")
    for value in ("Rio Claro", "Rio Claro/ZZ"):
        with pytest.raises(ValueError, match="município inválido"):
            parse_city_state(value)


def test_postal_code():
    assert parse_postal_code("20040-002") == "20040002"
    with pytest.raises(ValueError, match="zeros à esquerda"):
        parse_postal_code(1310100)  # CEP de SP começa com 0 e o Excel cortou
    with pytest.raises(ValueError, match="CEP inválido"):
        parse_postal_code("2004-002")


def test_street_number():
    assert parse_street_number("S/N") == "S/N"
    assert parse_street_number(100.0) == "100"


# --- Listas do portal (país, moeda e opções do comércio exterior) -------------------------

def test_normalize_text_ignores_accents_case_and_hyphens():
    assert normalize_text("São João del-Rei") == normalize_text("sao joao del rei")


def test_choice_without_accents_or_case():
    """A pessoa escreve a opção como vê na tela; o parser devolve o value que o navegador usa."""
    parse_mode = choice_parser(SERVICE_MODES)
    assert parse_mode("transfronteirico") == SERVICE_MODES["Transfronteiriço"]
    with pytest.raises(ValueError, match="opção inválida"):
        choice_parser(PARTY_LINKS)("parente")


def test_country_by_name_or_code():
    parse_country = country_parser(allow_brazil=False)
    assert parse_country("Estados Unidos") == "US"
    assert parse_country("us") == "US"


def test_brazil_is_refused_as_foreign_taker_country():
    """Tomador no exterior com país Brasil é contraditório: a mensagem indica a coluna certa."""
    with pytest.raises(ValueError, match="localizacao_tomador"):
        country_parser(allow_brazil=False)("Brasil")
    assert country_parser(allow_brazil=True)("Brasil") == "BR"


@pytest.mark.parametrize("value, expected", [("usd", "USD"), ("840", "USD"), (840.0, "USD"), (32, "ARS")])
def test_currency_by_code_or_iso_number(value, expected):
    """32 vira 032 (peso argentino): o número ISO 4217 sempre tem 3 dígitos."""
    assert parse_currency_code(value) == expected


def test_unknown_currency():
    with pytest.raises(ValueError, match="moeda inválida"):
        parse_currency_code("XYZ")
