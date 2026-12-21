"""Planilha de análise dos XMLs já emitidos (analyze_xml.py).

O acervo é montado no tmp_path com XMLs fictícios (helpers.archive_note e
archive_event), na mesma estrutura do baixado do portal: uma pasta por empresa, com
as subpastas Emitidas, Recebidas e Eventos. O build_cards.py usa as mesmas funções
(scan, build_services, compare_service, Registry), então o que se testa aqui vale
para as fichas também.
"""

import sys
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook

import analyze_xml
from analyze_xml import (
    ACTIVE, CANCELLED, EMITTED, OTHER, RECEIVED, REPLACED, Registry, apply_events, build_services, check_notes,
    classify, company_cnpjs, comparable, compare_company, compare_service, currency_text, normalize_description,
    option_text, rate_warning, scan, validate_service,
)
from helpers import (
    ISSUER_CNPJ, TAKER_CNPJ, access_key, archive_event, archive_note, write_files, write_xlsx,
)
from invoices import SERVICE_MODES

COMPANY = "EMPRESA EXEMPLO LTDA"
EMITTED_DIR = f"{COMPANY}/2026/11/Emitidas"
CPF = "12345678900"  # dígitos verificadores inválidos de propósito: não é de ninguém


def key(number: int, cnpj: str = ISSUER_CNPJ) -> str:
    return access_key(cnpj, number)


def read_archive(root):
    # A mesma sequência do main() do analyze_xml.py e do build_cards.py
    notes, events, problems = scan(root)
    apply_events(notes, events, root, problems)
    cnpjs = company_cnpjs(notes)
    classify(notes, cnpjs, problems)
    check_notes(notes, problems)
    return notes, cnpjs, problems


def active_emitted(notes):
    return [note for note in notes if note["direcao"] == EMITTED and note["situacao"] == ACTIVE]


def by_number(notes):
    return {note["numero_nfse"]: note for note in notes}


# --- descrição normalizada e códigos -------------------------------------------------

def test_description_ignores_numbers_months_and_accents():
    # "Novembro/2026" e "dezembro/2026" são o mesmo serviço: o que muda a cada nota não separa
    first = normalize_description("Serviços de manutenção - Novembro/2026, contrato 123")
    second = normalize_description("SERVICOS DE MANUTENCAO - dezembro/2026, contrato 4.567")
    assert first == second == "SERVICOS DE MANUTENCAO - #, CONTRATO #"


def test_option_text_accepts_leading_zero_and_marks_unknown_code():
    assert option_text(SERVICE_MODES, "01") == "Transfronteiriço"
    assert option_text(SERVICE_MODES, "7") == "7 (?)"
    assert option_text(SERVICE_MODES, "") == ""


def test_currency_by_central_bank_or_iso_code():
    # 220 é o dólar no código do Banco Central (portal 1.8.0.0), visto também no leiaute 1.01
    assert currency_text("220", "1.02") == currency_text("220", "1.01") == "USD"
    # Antes da 1.8.0.0 o número é ISO 4217; depois, 840 é a rupia de Maurício no código do BC
    assert currency_text("840", "1.01") == "USD"
    assert currency_text("840", "1.02") == "840 (código BC?)"


# --- leitura do acervo ------------------------------------------------------------------

def test_note_fields_in_the_spreadsheet_format(tmp_path):
    write_files(tmp_path, {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1),
        f"{EMITTED_DIR}/2.xml": archive_note(key(2), 2, municipal_code=None, nbs=None, withheld_rate="2.50"),
    })
    notes = by_number(read_archive(tmp_path)[0])
    assert notes["1"]["codigo_tributacao_nacional"] == "17.06.01"
    assert notes["1"]["codigo_complementar_municipal"] == "17.06.01.001"
    assert notes["1"]["codigo_nbs"] == "1.2301.22.00"
    assert notes["1"]["municipio_prestacao"] == "Rio de Janeiro/RJ"
    assert notes["1"]["regime_tributario"] == "Simples Nacional"
    assert (notes["1"]["iss_retido"], notes["1"]["iss_retido_por"]) == ("Não", "")
    assert notes["1"]["valor"] == Decimal("1000.00")
    # Sem código complementar no XML: "-", como o município que não tem o código
    assert notes["2"]["codigo_complementar_municipal"] == "-"
    assert notes["2"]["codigo_nbs"] == ""
    assert (notes["2"]["iss_retido"], notes["2"]["iss_retido_por"]) == ("Sim", "Tomador")
    assert notes["2"]["aliquota_iss_retido"] == Decimal("2.50")


def test_foreign_taker_and_foreign_trade(tmp_path):
    write_files(tmp_path, {f"{EMITTED_DIR}/1.xml": archive_note(
        key(1), 1, taker_country="US", taker_name="ACME INC", service_country="US")})
    note = read_archive(tmp_path)[0][0]
    assert note["localizacao_tomador"] == "Exterior"
    assert note["pais_tomador"] == note["pais_prestacao"] == "Estados Unidos"
    assert note["moeda"] == "USD"
    assert note["modo_prestacao"] == "Transfronteiriço"


def test_file_type_comes_from_the_xml_root_not_the_folder(tmp_path):
    # Um evento na pasta Emitidas continua sendo evento; XML quebrado ou de outro tipo vira problema
    write_files(tmp_path, {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1),
        f"{EMITTED_DIR}/evento-no-lugar-errado.xml": archive_event(key(1)),
        f"{EMITTED_DIR}/quebrado.xml": b"<NFSe><infNFSe>",
        f"{EMITTED_DIR}/outro.xml": b"<?xml version='1.0'?><recibo/>",
    })
    notes, events, problems = scan(tmp_path)
    assert len(notes) == 1
    assert list(events) == [key(1)]
    # O caminho vem com o separador do sistema (\ no Windows): Path pega o nome nos dois
    assert {Path(path).name for path, _ in problems} == {"quebrado.xml", "outro.xml"}


def test_company_folder_when_the_root_is_already_the_company(tmp_path):
    # Raiz já é a pasta da empresa (o primeiro nível é o ano): vale o nome da raiz
    root = tmp_path / COMPANY
    write_files(root, {"2026/11/Emitidas/1.xml": archive_note(key(1), 1)})
    assert scan(root)[0][0].company_folder == COMPANY


# --- situação (eventos) ----------------------------------------------------------------

def test_cancelled_and_replaced_notes(tmp_path):
    write_files(tmp_path, {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1),
        f"{EMITTED_DIR}/2.xml": archive_note(key(2), 2),
        f"{EMITTED_DIR}/3.xml": archive_note(key(3), 3),
        f"{EMITTED_DIR}/4.xml": archive_note(key(4), 4),
        f"{COMPANY}/2026/11/Eventos/c.xml": archive_event(key(2), "101101", "Valor errado"),
        f"{COMPANY}/2026/11/Eventos/s.xml": archive_event(key(3), "105102", "Substituída"),
        # Cancelamento vence a substituição
        f"{COMPANY}/2026/11/Eventos/s4.xml": archive_event(key(4), "105102"),
        f"{COMPANY}/2026/11/Eventos/c4.xml": archive_event(key(4), "101101"),
    })
    notes = by_number(read_archive(tmp_path)[0])
    assert [notes[n]["situacao"] for n in "1234"] == [ACTIVE, CANCELLED, REPLACED, CANCELLED]
    assert notes["2"]["evento_motivo"] == "Valor errado"


def test_event_of_a_note_outside_the_archive_is_a_problem(tmp_path):
    write_files(tmp_path, {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1),
        f"{COMPANY}/2026/11/Eventos/e.xml": archive_event(key(99)),
    })
    problems = read_archive(tmp_path)[2]
    assert any(key(99) in problem and "não está na pasta" in problem for _, problem in problems)


# --- direção: emitida, recebida ou outra ------------------------------------------------

def test_direction_of_each_note(tmp_path):
    other = "33000167000101"
    write_files(tmp_path, {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1),
        f"{EMITTED_DIR}/2.xml": archive_note(key(2), 2),
        # A empresa é a tomadora
        f"{COMPANY}/2026/11/Recebidas/9.xml": archive_note(
            key(9, TAKER_CNPJ), 9, issuer=TAKER_CNPJ, taker_cnpj=ISSUER_CNPJ),
        # A empresa não é prestadora nem tomadora (ex.: intermediária)
        f"{COMPANY}/2026/11/Outros/8.xml": archive_note(key(8, other), 8, issuer=other, taker_cnpj=TAKER_CNPJ),
    })
    notes, cnpjs, problems = read_archive(tmp_path)
    assert cnpjs == {COMPANY: ISSUER_CNPJ}
    assert {n["numero_nfse"]: n["direcao"] for n in notes} == {"1": EMITTED, "2": EMITTED, "9": RECEIVED, "8": OTHER}
    assert problems == []


def test_received_note_in_the_emitted_folder_is_a_problem(tmp_path):
    write_files(tmp_path, {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1),
        f"{EMITTED_DIR}/2.xml": archive_note(key(2), 2),
        f"{EMITTED_DIR}/9.xml": archive_note(key(9, TAKER_CNPJ), 9, issuer=TAKER_CNPJ, taker_cnpj=ISSUER_CNPJ),
    })
    problems = read_archive(tmp_path)[2]
    assert any("nota recebida na pasta Emitidas" in problem for _, problem in problems)


def test_unknown_status_layout_and_repeated_key(tmp_path):
    write_files(tmp_path, {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1, status="999"),
        f"{EMITTED_DIR}/2.xml": archive_note(key(2), 2, layout="9.99"),
        f"{EMITTED_DIR}/3.xml": archive_note(key(3), 3),
        f"{EMITTED_DIR}/copia-da-3.xml": archive_note(key(3), 3),
    })
    problems = " | ".join(problem for _, problem in read_archive(tmp_path)[2])
    assert "cStat desconhecido: '999'" in problems
    assert "leiaute desconhecido: '9.99'" in problems
    assert f"chave {key(3)} repetida" in problems


# --- serviços candidatos ----------------------------------------------------------------

def test_services_are_grouped_by_fiscal_fields_only(tmp_path):
    # Descrição e obra mudam a cada nota e não separam o serviço; o código municipal separa
    write_files(tmp_path, {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1, description="Manutenção - outubro/2026",
                                             competence="2026-10-01", work_site=("20040002", "10")),
        f"{EMITTED_DIR}/2.xml": archive_note(key(2), 2, description="Manutenção - novembro/2026",
                                             work_site=("20040002", "20")),
        f"{EMITTED_DIR}/3.xml": archive_note(key(3), 3, description="Texto diferente"),
        f"{EMITTED_DIR}/4.xml": archive_note(key(4), 4, municipal_code="002"),
    })
    services = build_services(active_emitted(read_archive(tmp_path)[0]))
    assert sorted(row["qtd_notas"] for row in services) == [1, 3]
    main = next(row for row in services if row["qtd_notas"] == 3)
    # A descrição sugerida é a original mais recente do texto mais frequente
    assert main["descricao_do_servico"] == "Manutenção - novembro/2026"
    assert main["qtd_descricoes"] == 2
    # Duas obras diferentes: a obra fica na nota, não vai para o serviço
    assert main["obra_cep"] == "" and main["qtd_obras"] == 2
    assert main["servico"] == ""  # o apelido é decidido na análise
    assert [note["numero_nfse"] for note in main["_notas"]] == ["1", "2", "3"]


def test_only_active_emitted_notes_become_services(tmp_path):
    write_files(tmp_path, {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1),
        f"{EMITTED_DIR}/2.xml": archive_note(key(2), 2, municipal_code="002"),
        f"{COMPANY}/2026/11/Eventos/c.xml": archive_event(key(2)),
        f"{COMPANY}/2026/11/Recebidas/9.xml": archive_note(
            key(9, TAKER_CNPJ), 9, issuer=TAKER_CNPJ, taker_cnpj=ISSUER_CNPJ, municipal_code="003"),
    })
    services = build_services(active_emitted(read_archive(tmp_path)[0]))
    assert [row["codigo_complementar_municipal"] for row in services] == ["17.06.01.001"]


def test_same_site_and_same_taker_go_to_the_service(tmp_path):
    write_files(tmp_path, {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1, work_site=("20040002", "10")),
        f"{EMITTED_DIR}/2.xml": archive_note(key(2), 2, work_site=("20040002", "10")),
    })
    (row,) = build_services(active_emitted(read_archive(tmp_path)[0]))
    assert (row["obra_cep"], row["obra_numero"], row["qtd_obras"]) == ("20040002", "10", 1)
    assert row["tomador_fixo"] == f"{TAKER_CNPJ} - CLIENTE EXEMPLO SA"


def test_old_notes_without_nbs_form_their_own_group(tmp_path):
    write_files(tmp_path, {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1, nbs=None, competence="2026-01-01"),
        f"{EMITTED_DIR}/2.xml": archive_note(key(2), 2),
        f"{EMITTED_DIR}/3.xml": archive_note(key(3), 3),
    })
    services = build_services(active_emitted(read_archive(tmp_path)[0]))
    analyze_xml.advise_services(services)
    without_nbs = next(row for row in services if not row["codigo_nbs"])
    assert "junte com o candidato de NBS 1.2301.22.00" in without_nbs["sugestao_juntar"]


def test_candidate_passes_the_invoices_parsers(tmp_path):
    write_files(tmp_path, {f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1)})
    (row,) = build_services(active_emitted(read_archive(tmp_path)[0]))
    assert validate_service(row) == "ok"
    row["codigo_complementar_municipal"] = ""
    assert validate_service(row) == "codigo_complementar_municipal: vazio"


# --- comparação com a planilha de empresas ---------------------------------------------

SERVICE = {
    "cnpj_emissor": "11.222.333/0001-81", "servico": "Consultoria", "codigo_tributacao_nacional": "170601",
    "codigo_complementar_municipal": "17.06.01.001", "codigo_nbs": "1.2301.22.00",
    "descricao_do_servico": "Consultoria em gestão", "municipio_prestacao": "Rio de Janeiro/RJ", "iss_retido": "Não",
}
COMPANY_ROW = {"cnpj_emissor": "11.222.333/0001-81", "razao_social": COMPANY, "regime_simples": "1",
               "aliquota_simples": "8,39", "info_ibs_cbs": "Não"}


def registry(tmp_path, services=(SERVICE,), company=COMPANY_ROW) -> Registry:
    sheets = {"Empresas": [company]}
    if services:
        sheets["Serviços"] = list(services)
    return Registry.read(write_xlsx(tmp_path / "empresas.xlsx", sheets))


def candidate(tmp_path, **note):
    write_files(tmp_path / "acervo", {f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1, **note)})
    (row,) = build_services(active_emitted(read_archive(tmp_path / "acervo")[0]))
    return row


def test_comparable_uses_the_invoices_parsers():
    assert comparable("codigo_tributacao_nacional", "170601") == comparable("codigo_tributacao_nacional", "17.06.01")
    assert comparable("iss_retido", "nao") == comparable("iss_retido", "Não")
    assert comparable("pais_prestacao", "Brasil") == comparable("pais_prestacao", "") == ""
    assert comparable("pais_prestacao", "US") == comparable("pais_prestacao", "Estados Unidos")
    # Célula com formato de %: o Excel guarda a fração
    assert comparable("aliquota_simples", 0.0839) == comparable("aliquota_simples", "8,39") == Decimal("8.39")


def test_registered_service(tmp_path):
    row = candidate(tmp_path)
    compare_service(row, registry(tmp_path))
    assert (row["mapeamento"], row["servico_cadastrado"], row["diferencas"]) == ("cadastrado", "Consultoria", "")


def test_service_inherits_from_the_company_cell_by_cell(tmp_path):
    # O município está só na aba Empresas: o serviço o herda, como no invoices.py
    service = {**SERVICE, "municipio_prestacao": None}
    row = candidate(tmp_path)
    compare_service(row, registry(tmp_path, [service], {**COMPANY_ROW, "municipio_prestacao": "Rio de Janeiro/RJ"}))
    assert row["mapeamento"] == "cadastrado"


def test_divergent_service_lists_the_differences(tmp_path):
    row = candidate(tmp_path, withheld_rate="2.00")
    compare_service(row, registry(tmp_path))
    assert row["mapeamento"] == "diverge"
    assert row["diferencas"] == "iss_retido: cadastro Não ≠ notas Sim"


def test_empty_withheld_by_in_the_registry_means_taker(tmp_path):
    row = candidate(tmp_path, withheld_rate="2.00")
    compare_service(row, registry(tmp_path, [{**SERVICE, "iss_retido": "Sim"}]))
    assert row["mapeamento"] == "cadastrado"


def test_candidate_without_nbs_is_not_a_difference(tmp_path):
    row = candidate(tmp_path, nbs=None)
    compare_service(row, registry(tmp_path))
    assert row["mapeamento"] == "cadastrado"


def test_same_code_in_another_country_is_a_new_service(tmp_path):
    row = candidate(tmp_path, service_country="US", taker_country="US", taker_name="ACME INC")
    compare_service(row, registry(tmp_path))
    assert row["mapeamento"] == "serviço novo"
    assert "prestação em outro país" in row["diferencas"]


def test_unknown_company_and_unknown_code(tmp_path):
    row = candidate(tmp_path)
    compare_service(row, registry(tmp_path, [], {**COMPANY_ROW, "cnpj_emissor": "01.685.053/0001-56"}))
    assert row["mapeamento"] == "empresa nova"
    other = candidate(tmp_path, municipal_code="009")
    compare_service(other, registry(tmp_path))
    assert other["mapeamento"] == "serviço novo"


def test_old_spreadsheet_without_the_services_tab(tmp_path):
    # Sem a aba Serviços, o serviço mora na linha da empresa
    row = candidate(tmp_path)
    compare_service(row, registry(tmp_path, [], {**COMPANY_ROW, **SERVICE, "servico": None}))
    assert (row["mapeamento"], row["servico_cadastrado"]) == ("cadastrado", "(aba Empresas)")


def test_company_comparison_and_registered_services_without_notes(tmp_path):
    row = candidate(tmp_path)
    company = {"cnpj_emissor": ISSUER_CNPJ, "regime_simples": "1", "aliquota_simples": Decimal("9.10"),
               "info_ibs_cbs": "Não"}
    unused = {**SERVICE, "servico": "Treinamento", "codigo_complementar_municipal": "17.06.01.002"}
    compare_company(company, [row], registry(tmp_path, [SERVICE, unused]))
    assert company["mapeamento"] == "diverge"
    assert company["diferencas"] == "aliquota_simples: cadastro 8,39 ≠ notas 9.10"
    assert company["servicos_cadastrados_sem_notas"] == "Treinamento"


def test_registry_requires_the_key_columns(tmp_path):
    with pytest.raises(ValueError, match="a aba Empresas não existe"):
        Registry.read(write_xlsx(tmp_path / "sem-empresas.xlsx", {"Planilha1": [{"cnpj_emissor": ISSUER_CNPJ}]}))
    with pytest.raises(ValueError, match="faltam as colunas servico"):
        Registry.read(write_xlsx(tmp_path / "sem-servico.xlsx", {
            "Empresas": [COMPANY_ROW], "Serviços": [{"cnpj_emissor": ISSUER_CNPJ, "apelido": "Consultoria"}]}))


def test_registry_warns_about_columns_the_rpa_does_not_read(tmp_path):
    notices = registry(tmp_path, [{**SERVICE, "codigo_servico": "17.06.01"}]).notices
    assert any("colunas que o RPA não lê" in notice and "codigo_servico" in notice for notice in notices)


def test_rate_warning_only_for_old_notes(tmp_path):
    write_files(tmp_path, {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1, competence="2020-01-01"),
        f"{EMITTED_DIR}/2.xml": archive_note(key(2), 2, competence=date.today().replace(day=1).isoformat()),
    })
    notes = by_number(read_archive(tmp_path)[0])
    assert "confira a alíquota do mês" in rate_warning(notes["1"])
    assert rate_warning(notes["2"]) == ""


# --- o script inteiro -------------------------------------------------------------------

def test_main_writes_the_analysis_spreadsheet(tmp_path, monkeypatch):
    archive = write_files(tmp_path / "acervo", {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1),
        f"{EMITTED_DIR}/2.xml": archive_note(key(2), 2, taker_cpf=CPF, taker_name="PESSOA FISICA"),
        f"{EMITTED_DIR}/3.xml": archive_note(key(3), 3, municipal_code="002"),
        f"{COMPANY}/2026/11/Eventos/c.xml": archive_event(key(3)),
    })
    companies = write_xlsx(tmp_path / "empresas.xlsx", {"Empresas": [COMPANY_ROW], "Serviços": [SERVICE]})
    output = tmp_path / "analise.xlsx"
    monkeypatch.setattr(sys, "argv", ["analyze_xml.py", str(archive), "--saida", str(output), "--empresas",
                                      companies, "--certificados", str(tmp_path / "sem-mapa.json")])
    analyze_xml.main()

    workbook = load_workbook(output)
    assert workbook.sheetnames == ["Servicos_candidatos", "Empresas", "Tomadores", "Notas", "Problemas"]
    services = list(workbook["Servicos_candidatos"].iter_rows(values_only=True))
    header = services[0]
    (service,) = [dict(zip(header, row)) for row in services[1:]]
    assert (service["qtd_notas"], service["mapeamento"], service["validacao"]) == (2, "cadastrado", "ok")
    notes = list(workbook["Notas"].iter_rows(values_only=True))
    situations = sorted(dict(zip(notes[0], row))["situacao"] for row in notes[1:])
    assert situations == ["ativa", "ativa", "cancelada"]
    # Nada gravado no acervo: a saída foi para --saida
    assert not (archive / "analise-servicos.xlsx").exists()
