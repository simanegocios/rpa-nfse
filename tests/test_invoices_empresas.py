"""Testes da planilha de empresas (COMPANIES_PATH): herança Notas → Serviço → Empresa.

Com a planilha de empresas, a aba Notas pode trazer só o que muda a cada nota
(emissor, competência, valor e tomador). Cada célula vazia é completada pelo serviço e,
se ainda faltar, pela empresa. Algumas regras protegem contra misturar dados:

- o tomador nunca vem da aba Empresas (seria o mesmo cliente para todas as notas);
- o tomador e a obra vêm "em bloco" de um nível só, para não misturar o documento de
  um cliente com o nome de outro, ou o CEP de uma obra com o número de outra;
- com 2 ou mais serviços cadastrados, a nota precisa dizer qual usar.

As planilhas são montadas do zero em cada teste, só com as colunas que importam.
"""

from decimal import Decimal

import pytest

from conftest import ISSUER_CNPJ, TAKER_CNPJ, write_xlsx
from invoices import InvoiceReadError, load_invoices

COMPANY = {
    "cnpj_emissor": ISSUER_CNPJ, "municipio_prestacao": "Rio de Janeiro/RJ",
    "descricao_do_servico": "Descrição da empresa", "info_ibs_cbs": "Não", "regime_simples": "1",
    "codigo_tributacao_nacional": "04.12.01", "codigo_complementar_municipal": "04.12.01.001",
    "codigo_nbs": "1.2301.22.00", "iss_retido": "Não", "aliquota_simples": "8,39",
}
NOTE = {"cnpj_emissor": ISSUER_CNPJ, "data_competencia": "29/10/2026", "valor": "259,71",
        "documento_tomador": TAKER_CNPJ}
OTHER_TAKER = "52998224725"


def load(tmp_path, notes: list[dict], companies: list[dict], services: list[dict] | None = None):
    sheets = {"Empresas": companies}
    if services is not None:
        sheets["Serviços"] = services
    companies_path = write_xlsx(tmp_path / "empresas.xlsx", sheets)
    notes_path = write_xlsx(tmp_path / "notas.xlsx", {"Notas": notes})
    return load_invoices(notes_path, companies_path)


# --- Herança célula a célula ------------------------------------------------------------

def test_empty_note_cells_come_from_the_company(tmp_path):
    [invoice] = load(tmp_path, [NOTE], [COMPANY])
    assert invoice.description == "Descrição da empresa"
    assert invoice.service_code == "04.12.01"
    assert invoice.simples_rate == Decimal("8.39")
    assert invoice.from_companies is True


def test_filled_note_cell_wins(tmp_path):
    """Uma célula preenchida na nota vence: é assim que se emite, de vez em quando, outra coisa."""
    [invoice] = load(tmp_path, [{**NOTE, "descricao_do_servico": "Texto só desta nota"}], [COMPANY])
    assert invoice.description == "Texto só desta nota"
    assert invoice.service_code == "04.12.01"  # o resto continua vindo da empresa


def test_precedence_note_then_service_then_company(tmp_path):
    service = {"cnpj_emissor": ISSUER_CNPJ, "servico": "Consultoria",
               "descricao_do_servico": "Descrição do serviço", "aliquota_simples": "9,35"}
    notes = [{**NOTE, "servico": "Consultoria"},
             {**NOTE, "servico": "Consultoria", "valor": "100", "aliquota_simples": "6,00"}]
    from_service, from_note = load(tmp_path, notes, [COMPANY], [service])
    assert from_service.description == "Descrição do serviço"  # serviço vence a empresa
    assert from_service.simples_rate == Decimal("9.35")
    assert from_service.service_code == "04.12.01"  # o serviço não tem: vem da empresa
    assert from_service.service_name == "Consultoria"
    assert from_note.simples_rate == Decimal("6.00")  # a nota vence o serviço


def test_dash_turns_off_the_inherited_value(tmp_path):
    """ "-" numa coluna opcional quer dizer "vazio de propósito": a nota sai sem NBS."""
    [invoice] = load(tmp_path, [{**NOTE, "codigo_nbs": "-"}], [COMPANY])
    assert invoice.nbs_code == ""


def test_dash_in_a_required_column_is_an_error(tmp_path):
    """Numa coluna obrigatória, "-" deixaria o campo vazio: continua erro, mesmo com a empresa preenchida."""
    with pytest.raises(InvoiceReadError, match=r"\(descricao_do_servico\): \"-\" deixa o campo vazio de propósito"):
        load(tmp_path, [{**NOTE, "descricao_do_servico": "-"}], [COMPANY])


def test_required_value_missing_in_every_level(tmp_path):
    """A mensagem diz por que não achou o valor em cada nível (nota e empresa)."""
    company = {key: value for key, value in COMPANY.items() if key != "aliquota_simples"}
    company["aliquota_simples"] = None
    with pytest.raises(InvoiceReadError, match=r"\(aliquota_simples\): a coluna não está na aba Notas \(vazia também na aba Empresas"):
        load(tmp_path, [NOTE], [company])


def test_issuer_missing_from_the_companies_sheet(tmp_path):
    other_company = {**COMPANY, "cnpj_emissor": TAKER_CNPJ}
    with pytest.raises(InvoiceReadError, match=f"o CNPJ {ISSUER_CNPJ} não está na aba Empresas"):
        load(tmp_path, [NOTE], [other_company])


def test_error_in_the_companies_sheet_names_the_file_and_tab(tmp_path):
    with pytest.raises(InvoiceReadError, match=r"empresas\.xlsx \(aba Empresas\): Linha 2.*aliquota_simples"):
        load(tmp_path, [NOTE], [{**COMPANY, "aliquota_simples": "0,08"}])


def test_each_company_appears_once(tmp_path):
    with pytest.raises(InvoiceReadError, match="já está na linha 2"):
        load(tmp_path, [NOTE], [COMPANY, {**COMPANY, "descricao_do_servico": "repetida"}])


# --- Tomador: nunca da empresa, em bloco do serviço -------------------------------------

def test_taker_never_comes_from_the_company(tmp_path):
    """Na aba Empresas o tomador seria o mesmo cliente para todas as notas do emissor."""
    with pytest.raises(InvoiceReadError, match="o tomador não vem mais da aba Empresas"):
        load(tmp_path, [NOTE], [{**COMPANY, "documento_tomador": OTHER_TAKER}])


def test_taker_comes_from_the_service_when_the_note_has_none(tmp_path):
    """Serviço com cliente fixo (ex.: um contrato mensal): a nota não precisa repetir o tomador."""
    service = {"cnpj_emissor": ISSUER_CNPJ, "servico": "Contrato", "documento_tomador": OTHER_TAKER}
    note = {key: value for key, value in NOTE.items() if key != "documento_tomador"}
    [invoice] = load(tmp_path, [{**note, "servico": "Contrato", "documento_tomador": None}], [COMPANY], [service])
    assert invoice.taker_document == OTHER_TAKER


def test_taker_in_the_note_replaces_the_service_taker(tmp_path):
    service = {"cnpj_emissor": ISSUER_CNPJ, "servico": "Contrato", "documento_tomador": OTHER_TAKER}
    [invoice] = load(tmp_path, [{**NOTE, "servico": "Contrato"}], [COMPANY], [service])
    assert invoice.taker_document == TAKER_CNPJ


# --- Qual serviço a nota usa ------------------------------------------------------------

def services(*names: str) -> list[dict]:
    return [{"cnpj_emissor": ISSUER_CNPJ, "servico": name, "descricao_do_servico": f"Descrição de {name}"}
            for name in names]


def test_single_service_is_used_automatically(tmp_path):
    [invoice] = load(tmp_path, [{**NOTE, "servico": None}], [COMPANY], services("Consultoria"))
    assert invoice.service_name == "Consultoria"
    assert invoice.description == "Descrição de Consultoria"


def test_two_services_require_choosing_one(tmp_path):
    """O RPA não adivinha: com mais de um serviço, a nota diz qual usar."""
    with pytest.raises(InvoiceReadError, match="tem 2 serviços"):
        load(tmp_path, [{**NOTE, "servico": None}], [COMPANY], services("Consultoria", "Treinamento"))


def test_service_name_ignores_accents_and_case(tmp_path):
    [invoice] = load(tmp_path, [{**NOTE, "servico": "TREINAMENTO"}], [COMPANY],
                     services("Consultoria", "Treinamento"))
    assert invoice.description == "Descrição de Treinamento"


def test_unknown_service_lists_the_registered_ones(tmp_path):
    with pytest.raises(InvoiceReadError, match=r'"Auditoria" não está na aba Serviços.*"Consultoria", "Treinamento"'):
        load(tmp_path, [{**NOTE, "servico": "Auditoria"}], [COMPANY], services("Consultoria", "Treinamento"))


def test_dash_means_no_service(tmp_path):
    [invoice] = load(tmp_path, [{**NOTE, "servico": "-"}], [COMPANY], services("Consultoria", "Treinamento"))
    assert invoice.service_name == ""
    assert invoice.description == "Descrição da empresa"


def test_service_without_the_services_tab(tmp_path):
    with pytest.raises(InvoiceReadError, match="não tem a aba Serviços"):
        load(tmp_path, [{**NOTE, "servico": "Consultoria"}], [COMPANY])


# --- Obra: em bloco, do primeiro nível que tiver alguma coluna da obra ------------------

def test_work_site_from_the_company(tmp_path):
    """Emissor que sempre emite para a mesma obra: CEP e número ficam na empresa."""
    [invoice] = load(tmp_path, [NOTE], [{**COMPANY, "obra_cep": "20040-002", "obra_numero": "100"}])
    assert (invoice.work_site.postal_code, invoice.work_site.number) == ("20040002", "100")


def test_dash_turns_off_the_company_work_site(tmp_path):
    [invoice] = load(tmp_path, [{**NOTE, "obra_cep": "-"}], [{**COMPANY, "obra_cep": "20040-002", "obra_numero": "100"}])
    assert invoice.work_site is None


def test_work_site_is_never_mixed_between_levels(tmp_path):
    """A nota traz só o CEP: o número não é completado com o da empresa, que é de outro endereço."""
    company = {**COMPANY, "obra_cep": "20040-002", "obra_numero": "100"}
    with pytest.raises(InvoiceReadError, match=r"\(obra_numero\).*o endereço da obra precisa de CEP e número"):
        load(tmp_path, [{**NOTE, "obra_cep": "01310-100"}], [company])
