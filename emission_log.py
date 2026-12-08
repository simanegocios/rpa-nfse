"""Registro das NFS-e emitidas, para não emitir a mesma nota duas vezes.

Um .xlsx por ambiente em DANFSE_DIR (aba Registro). EmissionLog.split_pending
separa as notas da planilha em pendentes, já registradas e possíveis
duplicatas; EmissionLog.record grava cada nota logo após a emissão. A
identidade da nota fica em identity; as colunas, em COLUMNS e nas constantes
logo abaixo dela.

Importado por: main.py. Regras detalhadas: CLAUDE.md, item emission_log.py.
"""

import os
import re
import time
from collections import defaultdict
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from invoices import (
    Invoice, InvoiceReadError, document_text, is_blank, normalize_text, open_workbook,
    parse_competence_date, parse_text, parse_two_decimals, read_field,
)

# Situação da nota no registro: "a confirmar" = o clique em emitir aconteceu, mas
# o portal não confirmou o sucesso (conferir no portal antes de apagar a linha)
STATUS_EMITTED = "emitida"
STATUS_UNCONFIRMED = "a confirmar"

SHEET_NAME = "Registro"
TIMESTAMP_FORMAT = "%d/%m/%Y %H:%M:%S"
DATE_FORMAT = "%d/%m/%Y"
# Intervalo entre as tentativas de gravar enquanto o Excel segura o arquivo
RETRY_SECONDS = 3

# Atributo -> coluna da planilha, em português como na planilha de notas
COLUMNS = {
    "emitted_at": "emitida_em", "status": "situacao", "issuer_cnpj": "cnpj_emissor",
    "competence_date": "data_competencia", "taker_document": "documento_tomador",
    "municipal_code": "codigo_complementar_municipal", "amount": "valor",
    "description": "descricao_do_servico", "work_site": "obra", "foreign_taker": "tomador_exterior",
    "access_key": "chave_acesso",
}
# Colunas acrescentadas depois da primeira versão do registro: um arquivo antigo sem
# elas continua valendo (lidas como vazias) e ganha o cabeçalho na próxima gravação
LATER_COLUMNS = {"work_site", "foreign_taker", "access_key"}
# Fora destas colunas tudo é Texto, para o Excel não cortar zeros à esquerda se a
# pessoa redigitar um documento
NUMBER_FORMATS = {"emitted_at": "dd/mm/yyyy hh:mm:ss", "competence_date": "dd/mm/yyyy", "amount": "#,##0.00"}
TEXT_FORMAT = "@"
COLUMN_WIDTHS = {
    "emitted_at": 20, "issuer_cnpj": 18, "competence_date": 16, "taker_document": 20,
    "municipal_code": 30, "description": 60, "work_site": 22, "foreign_taker": 36, "access_key": 56,
}
# Só estas colunas podem ficar vazias: as outras formam a identidade da nota, e
# ignorar uma linha incompleta faria a nota ser emitida de novo
# (a obra fica vazia nas notas sem obra). O documento fica vazio com tomador no exterior,
# que é identificado pelo tomador_exterior; load recusa a linha sem nenhum dos dois. O
# código municipal fica vazio com prestação no exterior. A chave de acesso fica vazia nas
# notas "a confirmar" e nas registradas antes da coluna existir; ela não faz parte da
# identidade da nota
OPTIONAL_COLUMNS = {"emitted_at", "status", "description", "work_site", "taker_document", "foreign_taker",
                    "municipal_code", "access_key"}


def timestamp_text(value: object) -> str:
    return value.strftime(TIMESTAMP_FORMAT) if isinstance(value, datetime) else str(value)


PARSERS = {
    "emitted_at": timestamp_text, "status": parse_text, "issuer_cnpj": document_text,
    "competence_date": parse_competence_date, "taker_document": document_text,
    "municipal_code": parse_text, "amount": parse_two_decimals,
    "description": parse_text, "work_site": parse_text, "foreign_taker": parse_text, "access_key": parse_text,
}


def normalize_document(value: str) -> str:
    # CPF/CNPJ do tomador com ou sem pontuação identificam a mesma pessoa
    return re.sub(r"[^0-9A-Z]", "", value.upper())


def identity(issuer_cnpj: str, competence_date: str, taker_document: str, municipal_code: str, amount: Decimal,
             work_site: str, foreign_taker: str) -> tuple:
    # O que identifica uma nota: emissor, competência, tomador, serviço, valor e obra
    # (CEP + número; o mesmo cliente pode ter duas obras com o mesmo valor no mês).
    # A descrição fica de fora de propósito: corrigir um texto depois de emitir
    # não pode fazer a nota ser emitida de novo. O tomador no exterior não tem documento e
    # entra como "país | nome", sem diferenciar acento nem caixa
    return (issuer_cnpj, competence_date, normalize_document(taker_document), municipal_code.strip(),
            amount.quantize(Decimal("0.01")), " ".join(work_site.upper().split()), normalize_text(foreign_taker))


def work_site_key(invoice: Invoice) -> str:
    return invoice.work_site.key() if invoice.work_site else ""


def foreign_taker_key(invoice: Invoice) -> str:
    return invoice.foreign_taker.key() if invoice.foreign_taker else ""


def invoice_identity(invoice: Invoice) -> tuple:
    return identity(invoice.issuer_cnpj, invoice.competence_date, invoice.taker_document, invoice.municipal_code,
                    invoice.amount, work_site_key(invoice), foreign_taker_key(invoice))


def without_municipal_code(key: tuple) -> tuple:
    # Identidade sem o código municipal (4º item), para achar possíveis duplicatas
    return key[:3] + key[4:]


# Nota da planilha com a linha do registro que corresponde a ela
Entry = tuple[Invoice, dict[str, object]]


def read_positions(sheet: Worksheet) -> dict[str, int]:
    # Atributo -> índice da coluna, sem depender da ordem: a pessoa pode reorganizar o registro no Excel.
    # As colunas de LATER_COLUMNS que faltam ficam de fora (registro antigo)
    found = {str(cell.value).strip(): index for index, cell in enumerate(sheet[1]) if cell.value is not None}
    missing = [column for attribute, column in COLUMNS.items() if column not in found and attribute not in LATER_COLUMNS]
    if missing:
        raise InvoiceReadError(f"Linha 1 (cabeçalho): faltam as colunas {', '.join(missing)}")
    return {attribute: found[column] for attribute, column in COLUMNS.items() if column in found}


def add_later_columns(sheet: Worksheet):
    # Registro antigo: acrescenta no fim o cabeçalho das colunas criadas depois
    found = {str(cell.value).strip() for cell in sheet[1] if cell.value is not None}
    for attribute in LATER_COLUMNS:
        if COLUMNS[attribute] not in found:
            index = sheet.max_column + 1
            sheet.cell(row=1, column=index, value=COLUMNS[attribute]).font = Font(bold=True)
            sheet.column_dimensions[get_column_letter(index)].width = COLUMN_WIDTHS.get(attribute, 14)


def new_workbook() -> Workbook:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET_NAME
    sheet.freeze_panes = "A2"
    for index, (attribute, column) in enumerate(COLUMNS.items(), start=1):
        sheet.cell(row=1, column=index, value=column).font = Font(bold=True)
        sheet.column_dimensions[get_column_letter(index)].width = COLUMN_WIDTHS.get(attribute, 14)
    return workbook


def append_row(sheet: Worksheet, row: dict[str, object]):
    add_later_columns(sheet)
    positions = read_positions(sheet)
    line = sheet.max_row + 1
    for attribute, value in row.items():
        cell = sheet.cell(row=line, column=positions[attribute] + 1)
        cell.number_format = NUMBER_FORMATS.get(attribute, TEXT_FORMAT)
        if isinstance(value, str):
            # A nota já saiu quando chega aqui: um caractere de controle na descrição
            # (recusado pelo openpyxl) não pode impedir o registro. O tipo fixo evita
            # que um texto começando com "=" seja gravado como fórmula
            cell.value = ILLEGAL_CHARACTERS_RE.sub("", value) or None
            if cell.value is not None:
                cell.data_type = "s"
        else:
            cell.value = value


def save_workbook(workbook: Workbook, path: Path):
    # Grava em outro arquivo e troca de uma vez: o .xlsx é reescrito inteiro a cada
    # nota, e uma queda no meio da gravação não pode corromper o registro
    temporary = path.with_name(f"{path.name}.tmp")
    workbook.save(temporary)
    os.replace(temporary, path)


class EmissionLog:
    # Registro das notas já emitidas, um arquivo por ambiente: o que foi emitido
    # em homologação não impede a emissão em produção. Cada nota é gravada logo
    # após a emissão, então uma execução interrompida não perde o que já saiu
    def __init__(self, path: Path):
        self.path = path
        # Linhas do registro por identidade; duas notas iguais na planilha
        # consomem duas linhas, então notas repetidas de propósito continuam funcionando
        self.entries: dict[tuple, list[dict[str, object]]] = defaultdict(list)
        if path.is_file():
            self.load()

    def load(self):
        workbook = open_workbook(str(self.path), data_only=True)
        if SHEET_NAME not in workbook.sheetnames:
            raise InvoiceReadError(f"{self.path}: a aba {SHEET_NAME} não existe (abas encontradas: {', '.join(workbook.sheetnames)})")
        sheet = workbook[SHEET_NAME]
        try:
            positions = read_positions(sheet)
            for cells in sheet.iter_rows(min_row=2):
                if is_blank(cells, cells):  # linha só limpa no Excel, sem ser excluída
                    continue
                row = {attribute: "" for attribute in LATER_COLUMNS}
                row.update({
                    attribute: read_field(cells[index], cells[index], COLUMNS[attribute], PARSERS[attribute], attribute not in OPTIONAL_COLUMNS)
                    for attribute, index in positions.items()
                })
                if not row["taker_document"] and not row["foreign_taker"]:
                    # Sem tomador a linha não identifica nota nenhuma: ignorá-la faria a nota sair de novo
                    raise InvoiceReadError(f"Linha {cells[0].row}: documento_tomador e tomador_exterior estão vazios; "
                                           f"preencha um deles")
                key = identity(row["issuer_cnpj"], row["competence_date"], row["taker_document"], row["municipal_code"],
                               row["amount"], row["work_site"], row["foreign_taker"])
                self.entries[key].append(row)
        except InvoiceReadError as error:
            raise InvoiceReadError(f"{self.path}: {error}") from error

    def rows(self) -> list[dict[str, object]]:
        # Todas as linhas do registro (download_xml.py), agrupadas por identidade da nota
        return [row for rows in self.entries.values() for row in rows]

    def ensure_writable(self):
        # O Excel trava o arquivo aberto. Melhor descobrir antes de abrir o navegador
        # do que depois de uma nota emitida
        if not self.path.is_file():
            return
        try:
            self.path.open("r+b").close()
        except PermissionError:
            raise InvoiceReadError(f"{self.path}: não é possível gravar no registro: feche o arquivo no Excel e rode de novo") from None

    def split_pending(self, invoices: list[Invoice]) -> tuple[list[Invoice], list[Entry], list[Entry]]:
        # Separa as notas da planilha em pendentes e já registradas (com a linha do
        # registro). Devolve também as pendentes que parecem duplicatas
        available = {key: list(rows) for key, rows in self.entries.items()}
        pending, emitted = [], []
        for invoice in invoices:
            rows = available.get(invoice_identity(invoice))
            if rows:
                emitted.append((invoice, rows.pop(0)))
            else:
                pending.append(invoice)

        # Possível duplicata: a nota bate com uma linha não usada do registro em tudo
        # menos o código municipal. Acontece quando o código muda na planilha de
        # empresas e uma planilha de notas antiga roda de novo. Só as linhas que
        # sobraram contam, para duas notas legítimas que só diferem no serviço
        # (uma emitida, outra pendente) não serem confundidas
        leftovers: dict[tuple, list[dict[str, object]]] = defaultdict(list)
        for key, rows in available.items():
            leftovers[without_municipal_code(key)].extend(rows)
        suspects = []
        for invoice in pending:
            rows = leftovers.get(without_municipal_code(invoice_identity(invoice)))
            if rows:
                suspects.append((invoice, rows.pop(0)))
        return pending, emitted, suspects

    def record(self, invoice: Invoice, status: str, access_key: str = ""):
        row = {
            "emitted_at": datetime.now().replace(microsecond=0),
            "status": status,
            "issuer_cnpj": invoice.issuer_cnpj,
            "competence_date": datetime.strptime(invoice.competence_date, DATE_FORMAT),
            "taker_document": invoice.taker_document,
            "municipal_code": invoice.municipal_code,
            "amount": invoice.amount,
            "description": invoice.description,
            "work_site": work_site_key(invoice),
            "foreign_taker": foreign_taker_key(invoice),
            "access_key": access_key,
        }
        # A nota já foi emitida: desistir de gravar faria ela sair de novo na próxima
        # execução, então espera a pessoa fechar o arquivo no Excel
        warned = False
        while True:
            try:
                self.append(row)
                return
            except PermissionError:
                if not warned:
                    print(f"NÃO INTERROMPA: a nota para {invoice.taker_label} já foi emitida, mas {self.path} está aberto "
                          f"no Excel. Feche o arquivo para a nota ser registrada")
                    warned = True
                time.sleep(RETRY_SECONDS)

    def append(self, row: dict[str, object]):
        # Relê o arquivo a cada nota para manter o que a pessoa tenha alterado no Excel
        # durante a execução; grava na hora para a nota estar no disco mesmo se o script cair
        workbook = load_workbook(self.path) if self.path.is_file() else new_workbook()
        append_row(workbook[SHEET_NAME], row)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        save_workbook(workbook, self.path)
