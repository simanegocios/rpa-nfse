import csv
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
    Invoice, InvoiceReadError, document_text, is_blank, open_workbook, parse_amount,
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
    "taker_name": "nome_tomador", "description": "descricao_do_servico",
}
# Fora destas colunas tudo é Texto, para o Excel não cortar zeros à esquerda se a
# pessoa redigitar um documento
NUMBER_FORMATS = {"emitted_at": "dd/mm/yyyy hh:mm:ss", "competence_date": "dd/mm/yyyy", "amount": "#,##0.00"}
TEXT_FORMAT = "@"
COLUMN_WIDTHS = {
    "emitted_at": 20, "issuer_cnpj": 18, "competence_date": 16, "taker_document": 20,
    "municipal_code": 30, "taker_name": 40, "description": 60,
}
# Só estas colunas podem ficar vazias: as outras formam a identidade da nota, e
# ignorar uma linha incompleta faria a nota ser emitida de novo
OPTIONAL_COLUMNS = {"emitted_at", "status", "taker_name", "description"}


def timestamp_text(value: object) -> str:
    return value.strftime(TIMESTAMP_FORMAT) if isinstance(value, datetime) else str(value)


PARSERS = {
    "emitted_at": timestamp_text, "status": parse_text, "issuer_cnpj": document_text,
    "competence_date": parse_competence_date, "taker_document": document_text,
    "municipal_code": parse_text, "amount": parse_two_decimals,
    "taker_name": parse_text, "description": parse_text,
}


def normalize_document(value: str) -> str:
    # CPF/CNPJ do tomador com ou sem pontuação identificam a mesma pessoa
    return re.sub(r"[^0-9A-Z]", "", value.upper())


def identity(issuer_cnpj: str, competence_date: str, taker_document: str, municipal_code: str, amount: Decimal) -> tuple:
    # O que identifica uma nota: emissor, competência, tomador, serviço e valor.
    # A descrição fica de fora de propósito: corrigir um texto depois de emitir
    # não pode fazer a nota ser emitida de novo
    return (issuer_cnpj, competence_date, normalize_document(taker_document), municipal_code.strip(), amount.quantize(Decimal("0.01")))


def invoice_identity(invoice: Invoice) -> tuple:
    return identity(invoice.issuer_cnpj, invoice.competence_date, invoice.taker_document, invoice.municipal_code, invoice.amount)


def read_positions(sheet: Worksheet) -> dict[str, int]:
    # Atributo -> índice da coluna, sem depender da ordem: a pessoa pode reorganizar o registro no Excel
    found = {str(cell.value).strip(): index for index, cell in enumerate(sheet[1]) if cell.value is not None}
    missing = [column for column in COLUMNS.values() if column not in found]
    if missing:
        raise InvoiceReadError(f"Linha 1 (cabeçalho): faltam as colunas {', '.join(missing)}")
    return {attribute: found[column] for attribute, column in COLUMNS.items()}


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


def row_from_csv(row: dict[str, str]) -> dict[str, object]:
    # O horário só é informativo: se o Excel mudou o formato no .csv, fica como texto
    try:
        emitted_at: object = datetime.strptime(row["emitted_at"].strip(), TIMESTAMP_FORMAT)
    except ValueError:
        emitted_at = row["emitted_at"]
    return {
        **{attribute: row[attribute] for attribute in COLUMNS},
        "emitted_at": emitted_at,
        "competence_date": datetime.strptime(parse_competence_date(row["competence_date"]), DATE_FORMAT),
        "amount": parse_amount(row["amount"]),
    }


class EmissionLog:
    # Registro das notas já emitidas, um arquivo por ambiente: o que foi emitido
    # em homologação não impede a emissão em produção. Cada nota é gravada logo
    # após a emissão, então uma execução interrompida não perde o que já saiu
    def __init__(self, path: Path, legacy_csv_path: Path):
        self.path = path
        # Linhas do registro por identidade; duas notas iguais na planilha
        # consomem duas linhas, então notas repetidas de propósito continuam funcionando
        self.entries: dict[tuple, list[dict[str, object]]] = defaultdict(list)
        self.migrate_legacy_csv(legacy_csv_path)
        if path.is_file():
            self.load()

    def migrate_legacy_csv(self, legacy_path: Path):
        # Um .csv antigo ignorado faria as notas dele serem emitidas de novo, então
        # ele é convertido; com os dois arquivos não dá para saber qual vale, e o script para
        if not legacy_path.is_file():
            return
        if self.path.is_file():
            raise InvoiceReadError(
                f"{legacy_path}: existe junto com {self.path}. Passe para o .xlsx as notas que faltarem "
                f"e renomeie ou apague o .csv, para nenhuma nota ser emitida de novo")
        with legacy_path.open(newline="", encoding="utf-8-sig") as f:
            rows = [row_from_csv(row) for row in csv.DictReader(f, delimiter=";")]
        workbook = new_workbook()
        for row in rows:
            append_row(workbook[SHEET_NAME], row)
        save_workbook(workbook, self.path)
        # Só renomeia depois de o .xlsx estar salvo; o .csv fica como cópia de segurança
        backup = legacy_path.with_name(f"{legacy_path.name}.migrado")
        legacy_path.replace(backup)
        print(f"Registro convertido: {len(rows)} nota(s) de {legacy_path} para {self.path} (original mantido em {backup})")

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
                row = {
                    attribute: read_field(cells[index], cells[index], COLUMNS[attribute], PARSERS[attribute], attribute not in OPTIONAL_COLUMNS)
                    for attribute, index in positions.items()
                }
                key = identity(row["issuer_cnpj"], row["competence_date"], row["taker_document"], row["municipal_code"], row["amount"])
                self.entries[key].append(row)
        except InvoiceReadError as error:
            raise InvoiceReadError(f"{self.path}: {error}") from error

    def ensure_writable(self):
        # O Excel trava o arquivo aberto. Melhor descobrir antes de abrir o navegador
        # do que depois de uma nota emitida
        if not self.path.is_file():
            return
        try:
            self.path.open("r+b").close()
        except PermissionError:
            raise InvoiceReadError(f"{self.path}: não é possível gravar no registro: feche o arquivo no Excel e rode de novo") from None

    def split_pending(self, invoices: list[Invoice]) -> tuple[list[Invoice], list[tuple[Invoice, dict[str, object]]]]:
        # Separa as notas da planilha em pendentes e já registradas (com a linha do registro)
        available = {key: list(rows) for key, rows in self.entries.items()}
        pending, emitted = [], []
        for invoice in invoices:
            rows = available.get(invoice_identity(invoice))
            if rows:
                emitted.append((invoice, rows.pop(0)))
            else:
                pending.append(invoice)
        return pending, emitted

    def record(self, invoice: Invoice, status: str):
        row = {
            "emitted_at": datetime.now().replace(microsecond=0),
            "status": status,
            "issuer_cnpj": invoice.issuer_cnpj,
            "competence_date": datetime.strptime(invoice.competence_date, DATE_FORMAT),
            "taker_document": invoice.taker_document,
            "municipal_code": invoice.municipal_code,
            "amount": invoice.amount,
            "taker_name": invoice.taker_name,
            "description": invoice.description,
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
                    print(f"NÃO INTERROMPA: a nota de {invoice.taker_name} já foi emitida, mas {self.path} está aberto "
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
