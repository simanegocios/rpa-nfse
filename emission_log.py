import csv
import re
from collections import defaultdict
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from invoices import Invoice, parse_amount

# Situação da nota no registro: "a confirmar" = o clique em emitir aconteceu, mas
# o portal não confirmou o sucesso (conferir no portal antes de apagar a linha)
STATUS_EMITTED = "emitida"
STATUS_UNCONFIRMED = "a confirmar"

COLUMNS = (
    "emitted_at", "status", "issuer_cnpj", "competence_date", "taker_document",
    "municipal_code", "amount", "taker_name", "description",
)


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


class EmissionLog:
    # Registro das notas já emitidas, um arquivo por ambiente: o que foi emitido
    # em homologação não impede a emissão em produção. Cada nota é gravada logo
    # após a emissão, então uma execução interrompida não perde o que já saiu
    def __init__(self, path: Path):
        self.path = path
        # Linhas do registro por identidade; duas notas iguais na planilha
        # consomem duas linhas, então notas repetidas de propósito continuam funcionando
        self.entries: dict[tuple, list[dict[str, str]]] = defaultdict(list)
        if path.is_file():
            with path.open(newline="", encoding="utf-8-sig") as f:
                for row in csv.DictReader(f, delimiter=";"):
                    key = identity(row["issuer_cnpj"], row["competence_date"], row["taker_document"], row["municipal_code"], parse_amount(row["amount"]))
                    self.entries[key].append(row)

    def split_pending(self, invoices: list[Invoice]) -> tuple[list[Invoice], list[tuple[Invoice, dict[str, str]]]]:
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
        # Abre, grava e fecha a cada nota para o registro estar no disco mesmo se o script cair em seguida
        new_file = not self.path.is_file()
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with self.path.open("a", newline="", encoding="utf-8-sig" if new_file else "utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=COLUMNS, delimiter=";")
            if new_file:
                writer.writeheader()
            writer.writerow({
                "emitted_at": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
                "status": status,
                "issuer_cnpj": invoice.issuer_cnpj,
                "competence_date": invoice.competence_date,
                "taker_document": invoice.taker_document,
                "municipal_code": invoice.municipal_code,
                "amount": f"{invoice.amount:.2f}".replace(".", ","),
                "taker_name": invoice.taker_name,
                "description": invoice.description,
            })
