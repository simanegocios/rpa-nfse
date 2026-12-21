"""Testes do registro de notas emitidas (emission_log.py).

O registro é o que impede a mesma nota de sair duas vezes quando uma execução é
interrompida ou a planilha roda de novo. Os testes gravam um registro numa pasta
temporária e conferem como split_pending separa as notas da planilha em:

- pendentes: ainda não emitidas, vão para o portal;
- emitidas: já estão no registro, são puladas;
- possíveis duplicatas: batem com o registro em tudo menos o código municipal, e o
  main.py para antes de abrir o navegador para alguém conferir.
"""

from dataclasses import replace
from datetime import datetime
from decimal import Decimal

import pytest
from openpyxl import Workbook, load_workbook

from emission_log import (
    COLUMNS, LATER_COLUMNS, SHEET_NAME, STATUS_EMITTED, STATUS_UNCONFIRMED, EmissionLog, identity,
)
from invoices import InvoiceReadError, WorkSite


@pytest.fixture
def log_path(tmp_path):
    return tmp_path / "registro-de-nfse-emitidas-homologacao.xlsx"


@pytest.fixture
def invoice(example_invoices):
    # A nota de exemplo com tomador no Brasil
    return example_invoices[0]


def reloaded(path) -> EmissionLog:
    # Como numa nova execução do main.py: lê o registro do disco
    return EmissionLog(path)


# --- O básico: o que foi emitido não sai de novo ----------------------------------------

def test_new_log_has_everything_pending(log_path, example_invoices):
    pending, emitted, suspects = EmissionLog(log_path).split_pending(example_invoices)
    assert pending == example_invoices
    assert emitted == suspects == []


def test_recorded_invoice_is_skipped_on_the_next_run(log_path, invoice):
    EmissionLog(log_path).record(invoice, STATUS_EMITTED, "CHAVE")
    pending, emitted, suspects = reloaded(log_path).split_pending([invoice])
    assert pending == []
    assert [entry for entry, _ in emitted] == [invoice]
    assert emitted[0][1]["access_key"] == "CHAVE"


def test_unconfirmed_invoice_is_also_skipped(log_path, invoice):
    """"a confirmar": o clique em emitir aconteceu, mas o portal não confirmou.

    Emitir de novo poderia duplicar a nota: a pessoa confere no portal antes.
    """
    EmissionLog(log_path).record(invoice, STATUS_UNCONFIRMED)
    pending, emitted, _ = reloaded(log_path).split_pending([invoice])
    assert pending == []
    assert emitted[0][1]["status"] == STATUS_UNCONFIRMED


def test_registry_keeps_one_row_per_invoice(log_path, example_invoices):
    log = EmissionLog(log_path)
    for invoice in example_invoices:
        log.record(invoice, STATUS_EMITTED)
    sheet = load_workbook(log_path)[SHEET_NAME]
    assert sheet.max_row == 1 + len(example_invoices)


# --- O que faz parte (ou não) da identidade da nota -------------------------------------

def test_fixing_the_description_does_not_emit_again(log_path, invoice):
    """Corrigir o texto depois de emitir não pode fazer a nota sair de novo."""
    EmissionLog(log_path).record(invoice, STATUS_EMITTED)
    corrected = replace(invoice, description="Descrição corrigida depois da emissão")
    pending, emitted, _ = reloaded(log_path).split_pending([corrected])
    assert pending == [] and len(emitted) == 1


def test_iss_withholding_is_not_part_of_the_identity(log_path, example_invoices):
    withheld = example_invoices[2]
    EmissionLog(log_path).record(withheld, STATUS_EMITTED)
    pending, _, _ = reloaded(log_path).split_pending([replace(withheld, iss_withholding=None)])
    assert pending == []


@pytest.mark.parametrize("change", [
    {"amount": Decimal("259.72")},
    {"competence_date": "29/11/2026"},
    {"taker_document": "52998224725"},
    {"issuer_cnpj": "11222333000181"},
])
def test_any_identity_field_makes_another_invoice(log_path, invoice, change):
    EmissionLog(log_path).record(invoice, STATUS_EMITTED)
    other = replace(invoice, **change)
    pending, emitted, suspects = reloaded(log_path).split_pending([other])
    assert pending == [other]
    assert emitted == suspects == []


def test_same_client_two_work_sites_are_two_invoices(log_path, invoice):
    """Duas obras do mesmo cliente com o mesmo valor no mês são notas diferentes."""
    site_a = WorkSite("20040002", "100", "", "", "", "")
    site_b = WorkSite("20040002", "200", "", "", "", "")
    EmissionLog(log_path).record(replace(invoice, work_site=site_a), STATUS_EMITTED)
    pending, _, _ = reloaded(log_path).split_pending([replace(invoice, work_site=site_b)])
    assert len(pending) == 1


@pytest.mark.parametrize("change", [{"name": "OUTRO CLIENTE LLC"}, {"country": "CA"}])
def test_two_foreign_takers_are_two_invoices(log_path, example_invoices, change):
    """O tomador no exterior não tem documento: o que separa dois clientes é o país e o nome.

    Sem eles na identidade, a nota do segundo cliente (mesmo valor, data e serviço) seria
    pulada como já emitida.
    """
    abroad = example_invoices[1]
    EmissionLog(log_path).record(abroad, STATUS_EMITTED)
    other = replace(abroad, foreign_taker=replace(abroad.foreign_taker, **change))
    # Só a nota do segundo cliente: junto com a primeira, a linha do registro seria usada por
    # ela, e a outra ficaria pendente mesmo sem o tomador na identidade
    pending, emitted, suspects = reloaded(log_path).split_pending([other])
    assert pending == [other]
    assert emitted == suspects == []


def test_identity_ignores_document_punctuation_and_name_case():
    common = ("11222333000181", "29/10/2026")
    assert identity(*common, "01.685.053/0001-56", "04.12.01.001", Decimal("259.7"), "", "") == \
        identity(*common, "01685053000156", "04.12.01.001", Decimal("259.70"), "", "")
    assert identity(*common, "", "", Decimal("10"), "", "US | Cliente Exemplo LLC") == \
        identity(*common, "", "", Decimal("10"), "", "US | CLIENTE EXEMPLO LLC")


# --- Notas repetidas e possíveis duplicatas ---------------------------------------------

def test_repeated_invoices_consume_one_row_each(log_path, invoice):
    """Duas notas iguais de propósito na planilha: com uma no registro, a outra ainda sai."""
    EmissionLog(log_path).record(invoice, STATUS_EMITTED)
    twin = replace(invoice)
    pending, emitted, _ = reloaded(log_path).split_pending([invoice, twin])
    assert len(emitted) == 1
    assert pending == [twin]


def test_changed_municipal_code_is_a_possible_duplicate(log_path, invoice):
    """Caso típico: o código mudou na planilha de empresas e uma planilha antiga rodou de novo."""
    EmissionLog(log_path).record(invoice, STATUS_EMITTED)
    same_note_new_code = replace(invoice, municipal_code="04.12.01.002")
    pending, emitted, suspects = reloaded(log_path).split_pending([same_note_new_code])
    assert pending == [same_note_new_code]
    assert emitted == []
    assert [entry for entry, _ in suspects] == [same_note_new_code]


def test_legit_pair_differing_only_by_service_is_not_blocked(log_path, invoice):
    """Duas notas legítimas que só diferem no serviço: uma emitida, a outra pendente.

    A linha do registro já foi usada pela emitida, então não sobra nada para marcar a
    outra como duplicata: ela segue normalmente.
    """
    other_service = replace(invoice, municipal_code="04.12.01.002")
    EmissionLog(log_path).record(invoice, STATUS_EMITTED)
    pending, emitted, suspects = reloaded(log_path).split_pending([invoice, other_service])
    assert [entry for entry, _ in emitted] == [invoice]
    assert pending == [other_service]
    assert suspects == []


# --- O arquivo do registro --------------------------------------------------------------

def test_row_without_any_taker_is_refused(log_path, invoice):
    """Uma linha sem documento e sem tomador_exterior não identifica nota nenhuma.

    Ignorá-la faria a nota sair de novo: a leitura para e aponta a linha.
    """
    EmissionLog(log_path).record(invoice, STATUS_EMITTED)
    workbook = load_workbook(log_path)
    sheet = workbook[SHEET_NAME]
    header = {cell.value: cell.column for cell in sheet[1]}
    sheet.cell(row=2, column=header["documento_tomador"]).value = None
    workbook.save(log_path)
    with pytest.raises(InvoiceReadError, match="Linha 2: documento_tomador e tomador_exterior estão vazios"):
        reloaded(log_path)


def test_old_registry_without_later_columns(log_path, invoice, example_invoices):
    """Registro criado antes das colunas obra, tomador_exterior e chave_acesso continua valendo.

    Ele é lido com essas colunas vazias e ganha o cabeçalho delas na próxima gravação.
    """
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET_NAME
    sheet.append([column for attribute, column in COLUMNS.items() if attribute not in LATER_COLUMNS])
    sheet.append(["20/12/2026 10:00:00", STATUS_EMITTED, invoice.issuer_cnpj, datetime(2026, 10, 29),
                  invoice.taker_document, invoice.municipal_code, 259.71, invoice.description])
    workbook.save(log_path)

    log = EmissionLog(log_path)
    pending, emitted, _ = log.split_pending([invoice])
    assert pending == [] and len(emitted) == 1

    log.record(example_invoices[2], STATUS_EMITTED, "CHAVE")
    header = [cell.value for cell in load_workbook(log_path)[SHEET_NAME][1]]
    assert {COLUMNS[attribute] for attribute in LATER_COLUMNS} <= set(header)


def test_ensure_writable_without_a_file_yet(log_path):
    EmissionLog(log_path).ensure_writable()  # primeira execução: ainda não há registro
