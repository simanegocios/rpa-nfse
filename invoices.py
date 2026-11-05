import csv
import re
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Callable

# Códigos aceitos no campo "Regime de apuração dos tributos no Simples Nacional"
SIMPLES_REGIMES = {"1", "2", "3"}

# UFs aceitas na coluna municipio_prestacao (formato Cidade/UF)
STATES = {
    "AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA", "MG", "MS", "MT", "PA",
    "PB", "PE", "PI", "PR", "RJ", "RN", "RO", "RR", "RS", "SC", "SE", "SP", "TO",
}

# Colunas obrigatórias no cabeçalho da planilha, na ordem da tela do portal
COLUMNS = (
    "cnpj_emissor", "data_competencia", "info_ibs_cbs", "regime_simples", "documento_tomador",
    "nome_tomador", "municipio_prestacao", "codigo_tributacao_nacional", "codigo_complementar_municipal", "descricao",
    "valor", "iss_retido", "aliquota_simples",
)


class InvoiceReadError(ValueError):
    # Erro de leitura da planilha com a posição (linha e coluna) da célula com problema
    pass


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
    iss_withheld: bool  # "Sim"/"Não": há retenção do ISSQN pelo tomador/intermediário
    simples_rate: Decimal  # alíquota do Simples Nacional em %, ex.: 8,79


def parse_amount(value: str) -> Decimal:
    # Converte o formato pt-BR "1.234,56" para Decimal("1234.56"). Aceita "R$" e
    # espaços (inclusive o não separável), que o Sheets/Excel incluem ao formatar como moeda
    text = "".join(value.replace("R$", "").split())
    try:
        return Decimal(text.replace(".", "").replace(",", "."))
    except InvalidOperation:
        raise ValueError(f"número inválido: {value!r} (use o formato 1.234,56)") from None


def parse_two_decimals(value: str) -> Decimal:
    # Os campos de valor e percentual do portal têm máscara de 2 casas: com mais
    # casas a máscara desloca os dígitos ("0,879" vira "8,79"), então recusamos
    number = parse_amount(value)
    if number != number.quantize(Decimal("0.01")):
        raise ValueError(f"valor inválido: {value!r} (use no máximo 2 casas decimais)")
    return number


def parse_simples_rate(value: str) -> Decimal:
    # Alíquota em %: maior que zero e menor que 100; aceita "4,50%" (formato de percentual do Sheets)
    rate = parse_two_decimals(value.replace("%", ""))
    if not 0 < rate < 100:
        raise ValueError(f"alíquota inválida: {value!r} (use um percentual entre 0 e 100)")
    return rate


def parse_competence_date(value: str) -> str:
    # Valida a data e devolve no formato dd/mm/aaaa esperado pelo portal
    try:
        return datetime.strptime(value.strip(), "%d/%m/%Y").strftime("%d/%m/%Y")
    except ValueError:
        raise ValueError(f"data inválida: {value!r} (use dd/mm/aaaa)") from None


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
        raise ValueError(f"regime inválido: {code!r} (use 1, 2 ou 3)")
    return code


def parse_city_state(value: str) -> tuple[str, str]:
    # Separa "Rio Claro/RJ" em ("Rio Claro", "RJ"); a busca do portal não aceita a "/"
    city, sep, state = value.strip().rpartition("/")
    city, state = city.strip(), state.strip().upper()
    if not sep or not city or state not in STATES:
        raise ValueError(f"município inválido: {value!r} (use Cidade/UF, ex.: Rio Claro/RJ)")
    return city, state


def cnpj_check_digit(base: str) -> str:
    # Módulo 11 da Receita; no CNPJ alfanumérico cada caractere vale o código ASCII - 48
    # (dígitos continuam valendo 0-9, letras A-Z valem 17-42)
    weights = [(index % 8) + 2 for index in range(len(base))][::-1]
    remainder = sum((ord(char) - 48) * weight for char, weight in zip(base, weights)) % 11
    return "0" if remainder < 2 else str(11 - remainder)


def parse_cnpj(value: str) -> str:
    # Aceita com ou sem pontuação ("24.796.022/0001-78") e o CNPJ alfanumérico
    # (vigente desde 07/2026); devolve só os 14 caracteres em maiúsculas
    cnpj = re.sub(r"[\s./-]", "", value).upper()
    if not re.fullmatch(r"[0-9A-Z]{12}[0-9]{2}", cnpj):
        raise ValueError(f"CNPJ inválido: {value!r} (use 14 caracteres, com ou sem pontuação)")
    first = cnpj_check_digit(cnpj[:12])
    if cnpj[12:] != first + cnpj_check_digit(cnpj[:12] + first):
        raise ValueError(f"CNPJ inválido: {value!r} (dígito verificador não confere)")
    return cnpj


def parse_text(value: str) -> str:
    return value.strip()


def read_field(row: dict[str, str], line: int, column: str, parser: Callable[[str], object]):
    # Aplica o parser na célula e, em caso de erro, informa a linha e a coluna
    try:
        return parser(row[column])
    except ValueError as error:
        raise InvoiceReadError(f"Linha {line}, coluna {column}: {error}") from error


def parse_row(row: dict[str, str], line: int) -> Invoice:
    # Com menos células que o cabeçalho o DictReader preenche com None; com mais,
    # guarda as sobras na chave None. Os dois casos costumam ser ";" a mais ou a
    # menos (ex.: um ";" dentro da descrição)
    if None in row.values():
        raise InvoiceReadError(f"Linha {line}: a linha tem menos colunas que o cabeçalho (confira os ;)")
    if None in row:
        raise InvoiceReadError(f"Linha {line}: a linha tem mais colunas que o cabeçalho (confira os ;)")

    def field(column: str, parser: Callable[[str], object] = parse_text):
        return read_field(row, line, column, parser)

    service_city, service_state = field("municipio_prestacao", parse_city_state)
    return Invoice(
        issuer_cnpj=field("cnpj_emissor", parse_cnpj),
        competence_date=field("data_competencia", parse_competence_date),
        ibs_cbs_info=field("info_ibs_cbs", parse_yes_no),
        simples_regime=field("regime_simples", parse_simples_regime),
        taker_document=field("documento_tomador"),
        taker_name=field("nome_tomador"),
        service_city=service_city,
        service_state=service_state,
        service_code=field("codigo_tributacao_nacional"),
        municipal_code=field("codigo_complementar_municipal"),
        description=field("descricao"),
        amount=field("valor", parse_two_decimals),
        iss_withheld=field("iss_retido", parse_yes_no),
        simples_rate=field("aliquota_simples", parse_simples_rate),
    )


def is_blank(row: dict[str, str]) -> bool:
    # Linhas só com separadores (";;;;"), comuns ao colar do Sheets/Excel
    return all(not (value or "").strip() for key, value in row.items() if key is not None)


def load_invoices(path: str) -> list[Invoice]:
    # utf-8-sig aceita o BOM que o Excel grava; ";" é o separador do Excel pt-BR
    with Path(path).open(newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f, delimiter=";")
        # Cabeçalho incompleto costuma ser separador errado (ex.: "," no CSV exportado do Sheets)
        missing = [column for column in COLUMNS if column not in (reader.fieldnames or [])]
        if missing:
            raise InvoiceReadError(f"Linha 1 (cabeçalho): faltam as colunas {', '.join(missing)} (confira se o separador é ;)")
        invoices = []
        for row in reader:
            if is_blank(row):
                continue
            # line_num é a linha do arquivo onde o registro termina (conta descrições com quebra de linha)
            invoices.append(parse_row(row, reader.line_num))
        return invoices
