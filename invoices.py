import csv
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
from pathlib import Path

# Códigos aceitos no campo "Regime de apuração dos tributos no Simples Nacional"
SIMPLES_REGIMES = {"1", "2", "3"}

# UFs aceitas na coluna service_city (formato Cidade/UF)
STATES = {
    "AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA", "MG", "MS", "MT", "PA",
    "PB", "PE", "PI", "PR", "RJ", "RN", "RO", "RR", "RS", "SC", "SE", "SP", "TO",
}


@dataclass
class Invoice:
    # Uma linha da planilha = uma NFS-e a emitir
    issuer_cnpj: str
    competence_date: str  # dd/mm/aaaa, formato do campo DataCompetencia
    ibs_cbs_info: bool  # "Sim"/"Não": preencher informações de IBS/CBS
    simples_regime: str  # 1, 2 ou 3 (value do <select> no portal)
    taker_document: str
    taker_name: str
    service_city: str  # município de prestação, sem a UF (é o texto digitado na busca)
    service_state: str  # UF do município, usada para escolher o resultado exato
    service_code: str  # código de tributação nacional, ex.: 04.12.01
    municipal_code: str  # código complementar municipal, ex.: 04.12.01.001
    description: str
    amount: Decimal


def parse_amount(value: str) -> Decimal:
    # Converte o formato pt-BR "1.234,56" para Decimal("1234.56")
    return Decimal(value.strip().replace(".", "").replace(",", "."))


def parse_competence_date(value: str) -> str:
    # Valida a data e devolve no formato dd/mm/aaaa esperado pelo portal
    return datetime.strptime(value.strip(), "%d/%m/%Y").strftime("%d/%m/%Y")


def parse_yes_no(value: str) -> bool:
    # Aceita Sim/Não da planilha, com ou sem acento e em qualquer caixa
    answer = value.strip().lower()
    if answer in {"sim", "s"}:
        return True
    if answer in {"não", "nao", "n"}:
        return False
    raise ValueError(f"valor inválido: {value!r} (use Sim ou Não)")


def parse_simples_regime(value: str) -> str:
    # Garante que o código existe entre as opções do portal
    code = value.strip()
    if code not in SIMPLES_REGIMES:
        raise ValueError(f"simples_regime inválido: {code!r} (use 1, 2 ou 3)")
    return code


def parse_city_state(value: str) -> tuple[str, str]:
    # Separa "Rio Claro/RJ" em ("Rio Claro", "RJ"); a busca do portal não aceita a "/"
    city, sep, state = value.strip().rpartition("/")
    city, state = city.strip(), state.strip().upper()
    if not sep or not city or state not in STATES:
        raise ValueError(f"service_city inválido: {value!r} (use Cidade/UF, ex.: Rio Claro/RJ)")
    return city, state


def parse_row(row: dict[str, str]) -> Invoice:
    service_city, service_state = parse_city_state(row["service_city"])
    return Invoice(
        issuer_cnpj=row["issuer_cnpj"].strip(),
        competence_date=parse_competence_date(row["competence_date"]),
        ibs_cbs_info=parse_yes_no(row["ibs_cbs_info"]),
        simples_regime=parse_simples_regime(row["simples_regime"]),
        taker_document=row["taker_document"].strip(),
        taker_name=row["taker_name"].strip(),
        service_city=service_city,
        service_state=service_state,
        service_code=row["service_code"].strip(),
        municipal_code=row["municipal_code"].strip(),
        description=row["description"].strip(),
        amount=parse_amount(row["amount"]),
    )


def load_invoices(path: str) -> list[Invoice]:
    # utf-8-sig aceita o BOM que o Excel grava; ";" é o separador do Excel pt-BR
    with Path(path).open(newline="", encoding="utf-8-sig") as f:
        return [parse_row(row) for row in csv.DictReader(f, delimiter=";")]
