import re
from dataclasses import dataclass
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path
from typing import Callable
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.worksheet import Worksheet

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
    "nome_tomador", "municipio_prestacao", "codigo_tributacao_nacional", "codigo_complementar_municipal", "codigo_nbs",
    "descricao_do_servico", "valor", "iss_retido", "aliquota_simples",
)

# Aba lida da planilha: pelo nome, porque a aba ativa depende de onde o analista
# parou ao salvar e a primeira muda se ele reordenar as abas
SHEET_NAME = "Notas"
TEMPLATE_PATH = "solicitacoes/nfse-a-emitir.exemplo.xlsx"

CENTS = Decimal("0.01")
# Diferença tratada como ruído de ponto flutuante do Excel (259.70999999 = 259,71).
# Acima disso é uma casa decimal de verdade, que não pode ser arredondada em silêncio
FLOAT_NOISE = Decimal("0.000001")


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
    nbs_code: str  # código NBS só com os dígitos, ex.: 123012200; vazio se a nota não tiver
    description: str
    amount: Decimal
    iss_withheld: bool  # "Sim"/"Não": há retenção do ISSQN pelo tomador/intermediário
    simples_rate: Decimal  # alíquota do Simples Nacional em %, ex.: 8,79


# O Excel não converte o que já está na célula ao mudar o formato para Texto: o valor
# continua número até ser digitado de novo, e a célula parece certa para quem olha
TEXT_FORMAT_HINT = (
    "formatar como Texto não converte o que já foi digitado. Depois de formatar, entre em cada célula "
    "com F2 e Enter, ou selecione a coluna e use Dados > Texto para Colunas > Avançar > Avançar > Texto > Concluir"
)


def is_number(value: object) -> bool:
    return isinstance(value, (int, float))


def parse_text(value: object) -> str:
    # O Excel pode ter convertido o conteúdo sozinho ("04.12.01" em célula Geral vira
    # data): o valor original se perdeu, então pede para digitar de novo em vez de adivinhar
    if isinstance(value, date):
        raise ValueError(f"o Excel converteu o conteúdo em data ({value:%d/%m/%Y}): formate a coluna como Texto e digite de novo")
    if not isinstance(value, str):
        raise ValueError(f"esperava um texto, mas a célula guarda o número {value}: {TEXT_FORMAT_HINT}")
    return value.strip()


def parse_amount(value: str) -> Decimal:
    # Converte o formato pt-BR "1.234,56" para Decimal("1234.56"). Aceita "R$" e
    # espaços (inclusive o não separável), que o Sheets/Excel incluem ao formatar como moeda.
    # O ponto só vale como milhar: "259.71" viraria 25971 se fosse apenas removido
    text = "".join(value.replace("R$", "").split())
    if not re.fullmatch(r"(\d{1,3}(\.\d{3})+|\d+)(,\d+)?", text):
        raise ValueError(f"número inválido: {value!r} (use o formato 1.234,56)")
    return Decimal(text.replace(".", "").replace(",", "."))


def number_from_float(value: int | float, multiplier: int = 1) -> Decimal:
    # repr() dá o menor decimal que representa o float. O ruído só é removido de células
    # numéricas: um texto traz exatamente os dígitos que a pessoa escreveu
    number = Decimal(repr(value)) * multiplier
    try:
        rounded = number.quantize(CENTS, rounding=ROUND_HALF_UP)
    except InvalidOperation:
        raise ValueError(f"número grande demais: {value}") from None
    return rounded if abs(number - rounded) < FLOAT_NOISE else number


def parse_number(value: object) -> Decimal:
    if isinstance(value, str):
        return parse_amount(value)
    if is_number(value):
        return number_from_float(value)
    raise ValueError(f"número inválido: a célula tem uma data ({value}), confira o formato da coluna")


def check_two_decimals(number: Decimal, value: object) -> Decimal:
    # Os campos de valor e percentual do portal têm máscara de 2 casas: com mais
    # casas a máscara desloca os dígitos ("0,879" vira "8,79"), então recusamos
    try:
        is_valid = number == number.quantize(CENTS)
    except InvalidOperation:
        raise ValueError(f"número grande demais: {value}") from None
    if not is_valid:
        raise ValueError(f"valor inválido: {value!r} (use no máximo 2 casas decimais)")
    return number


def parse_two_decimals(value: object) -> Decimal:
    return check_two_decimals(parse_number(value), value)


def parse_simples_rate(value: object, is_percent_format: bool = False) -> Decimal:
    # Alíquota em %. Em célula com formato de percentual o Excel guarda a fração:
    # 8,39% chega como 0.0839, por isso o formato da célula decide a escala
    if isinstance(value, str):
        number = parse_amount(value.replace("%", ""))  # "4,50%" é o formato de percentual do Sheets
    elif is_percent_format and is_number(value):
        number = number_from_float(value, 100)
    else:
        number = parse_number(value)
    rate = check_two_decimals(number, value)
    # Abaixo de 1 quase sempre é fração sem o formato de %: 0,08 seria 8%, não 0,08%
    if not 1 <= rate < 100:
        raise ValueError(f"alíquota inválida: {rate}% (use um percentual de 1 a 100, ex.: 8,39)")
    return rate


def parse_competence_date(value: object) -> str:
    # Valida a data e devolve no formato dd/mm/aaaa esperado pelo portal
    if isinstance(value, date):  # datetime também é date
        return value.strftime("%d/%m/%Y")
    if not isinstance(value, str):
        raise ValueError(f"data inválida: {value!r} (a célula é um número; use o formato de data ou o texto dd/mm/aaaa)")
    try:
        return datetime.strptime(value.strip(), "%d/%m/%Y").strftime("%d/%m/%Y")
    except ValueError:
        raise ValueError(f"data inválida: {value!r} (use dd/mm/aaaa)") from None


def parse_yes_no(value: object) -> bool:
    # Aceita Sim/Não da planilha, com ou sem acento e em qualquer caixa
    answer = parse_text(value).lower()
    if answer in {"sim", "s"}:
        return True
    if answer in {"não", "nao", "n"}:
        return False
    raise ValueError(f"valor inválido: {value!r} (use Sim ou Não)")


def parse_simples_regime(value: object) -> str:
    # Garante que o código existe entre as opções do portal. Em célula numérica o
    # regime pode chegar como 1.0, que o <select> do portal não reconhece
    code = str(int(value)) if isinstance(value, float) and value.is_integer() else str(value).strip()
    if code not in SIMPLES_REGIMES:
        raise ValueError(f"regime inválido: {code!r} (use 1, 2 ou 3)")
    return code


def parse_city_state(value: object) -> tuple[str, str]:
    # Separa "Rio Claro/RJ" em ("Rio Claro", "RJ"); a busca do portal não aceita a "/"
    city, sep, state = parse_text(value).rpartition("/")
    city, state = city.strip(), state.strip().upper()
    if not sep or not city or state not in STATES:
        raise ValueError(f"município inválido: {value!r} (use Cidade/UF, ex.: Rio Claro/RJ)")
    return city, state


def parse_nbs_code(value: object) -> str:
    # Aceita o código com ou sem pontos e devolve só os dígitos, que é como o portal
    # o encontra. Confere o formato aqui para o erro aparecer antes de abrir o navegador
    code = parse_text(value)
    if code and not re.fullmatch(r"\d\.\d{4}\.\d{2}\.\d{2}|\d{9}", code):
        raise ValueError(f"código NBS inválido: {value!r} (use o formato 1.2301.22.00 ou 123012200)")
    return code.replace(".", "")


def document_text(value: object) -> str:
    # Documento em célula numérica já perdeu os zeros à esquerda. Não completa com
    # zeros: 11 dígitos podem ser um CPF ou um CNPJ cortado, e errar emitiria uma
    # nota definitiva para outro tomador
    if is_number(value):
        raise ValueError(
            f"a célula guarda o número {value}, e um documento em número pode ter perdido zeros à esquerda: {TEXT_FORMAT_HINT}. "
            f"Confira se o documento ficou completo")
    return re.sub(r"[\s./-]", "", parse_text(value)).upper()


def cnpj_check_digit(base: str) -> str:
    # Módulo 11 da Receita; no CNPJ alfanumérico cada caractere vale o código ASCII - 48
    # (dígitos continuam valendo 0-9, letras A-Z valem 17-42)
    weights = [(index % 8) + 2 for index in range(len(base))][::-1]
    remainder = sum((ord(char) - 48) * weight for char, weight in zip(base, weights)) % 11
    return "0" if remainder < 2 else str(11 - remainder)


def parse_cnpj(value: object) -> str:
    # Aceita com ou sem pontuação ("24.796.022/0001-78") e o CNPJ alfanumérico
    # (vigente desde 07/2026); devolve só os 14 caracteres em maiúsculas
    cnpj = document_text(value)
    if not re.fullmatch(r"[0-9A-Z]{12}[0-9]{2}", cnpj):
        raise ValueError(f"CNPJ inválido: {value!r} (use 14 caracteres, com ou sem pontuação)")
    first = cnpj_check_digit(cnpj[:12])
    if cnpj[12:] != first + cnpj_check_digit(cnpj[:12] + first):
        raise ValueError(f"CNPJ inválido: {value!r} (dígito verificador não confere)")
    return cnpj


def cpf_check_digit(base: str) -> str:
    # Módulo 11 com pesos decrescentes que terminam em 2 (10 a 2 e depois 11 a 2)
    remainder = sum(int(char) * weight for char, weight in zip(base, range(len(base) + 1, 1, -1))) % 11
    return "0" if remainder < 2 else str(11 - remainder)


def parse_taker_document(value: object) -> str:
    # Confere o tamanho e os dígitos verificadores: um documento colado sem os zeros
    # à esquerda ("1685053000156") só seria percebido na busca do portal
    document = document_text(value)
    if len(document) == 14:
        return parse_cnpj(document)
    if len(document) != 11 or not document.isdigit():
        raise ValueError(f"documento inválido: {value!r} (use um CPF de 11 dígitos ou um CNPJ de 14 caracteres, com os zeros à esquerda)")
    first = cpf_check_digit(document[:9])
    if len(set(document)) == 1 or document[9:] != first + cpf_check_digit(document[:9] + first):
        raise ValueError(f"CPF inválido: {value!r} (dígito verificador não confere)")
    return document


def is_percent_format(cell: Cell) -> bool:
    # Ignora "%" escrito como texto no formato (0.00"%"), que só muda a exibição
    return "%" in re.sub(r'"[^"]*"|\\.', "", cell.number_format)


def read_cell(cell: Cell, formula_cell: Cell, required: bool) -> object:
    # Regras comuns a todas as colunas, antes do parser específico
    if cell.data_type == "e":
        raise ValueError(f"a célula tem o erro {cell.value} do Excel: corrija a fórmula")
    if cell.value is None and formula_cell.data_type == "f":
        # Sem valor salvo a fórmula é lida como vazia (ex.: arquivo que não foi salvo pelo Excel)
        raise ValueError("a fórmula não tem valor calculado: abra o arquivo no Excel e salve")
    if isinstance(cell.value, bool):  # testado antes de número porque bool é int em Python
        raise ValueError(f"a célula tem o valor lógico {cell.value}: digite o conteúdo da coluna")
    if cell.value is None or (isinstance(cell.value, str) and not cell.value.strip()):
        if required:
            raise ValueError("a célula está vazia")
        return ""
    return cell.value


def read_field(cell: Cell, formula_cell: Cell, column: str, parser: Callable[[object], object], required: bool = True):
    # Aplica o parser na célula e, em caso de erro, informa a linha e a coluna
    try:
        return parser(read_cell(cell, formula_cell, required))
    except ValueError as error:
        raise InvoiceReadError(f"Linha {cell.row}, coluna {cell.column_letter} ({column}): {error}") from error


def parse_row(row: tuple[Cell, ...], formula_row: tuple[Cell, ...], header: dict[str, int]) -> Invoice:
    def field(column: str, parser: Callable[[object], object] = parse_text, required: bool = True):
        index = header[column]
        return read_field(row[index], formula_row[index], column, parser, required)

    rate_cell = row[header["aliquota_simples"]]
    service_city, service_state = field("municipio_prestacao", parse_city_state)
    return Invoice(
        issuer_cnpj=field("cnpj_emissor", parse_cnpj),
        competence_date=field("data_competencia", parse_competence_date),
        ibs_cbs_info=field("info_ibs_cbs", parse_yes_no),
        simples_regime=field("regime_simples", parse_simples_regime),
        taker_document=field("documento_tomador", parse_taker_document),
        # O portal preenche o nome a partir da busca do documento: na planilha é opcional
        taker_name=field("nome_tomador", required=False),
        service_city=service_city,
        service_state=service_state,
        service_code=field("codigo_tributacao_nacional"),
        municipal_code=field("codigo_complementar_municipal"),
        nbs_code=field("codigo_nbs", parse_nbs_code, required=False),
        description=field("descricao_do_servico"),
        amount=field("valor", parse_two_decimals),
        iss_withheld=field("iss_retido", parse_yes_no),
        simples_rate=field("aliquota_simples", lambda value: parse_simples_rate(value, is_percent_format(rate_cell))),
    )


def is_blank(row: tuple[Cell, ...], formula_row: tuple[Cell, ...]) -> bool:
    # Linhas vazias, comuns ao colar no Excel. Uma linha só com fórmulas sem valor salvo
    # também parece vazia na leitura de valores, por isso olha as duas leituras
    has_value = any(str(cell.value).strip() for cell in row if cell.value is not None)
    return not has_value and not any(cell.data_type == "f" for cell in formula_row)


def read_header(sheet: Worksheet) -> dict[str, int]:
    # Devolve a posição de cada coluna, sem depender da ordem na planilha
    header: dict[str, int] = {}
    for index, cell in enumerate(sheet[1]):
        name = str(cell.value).strip() if cell.value is not None else ""
        if name in header:
            raise InvoiceReadError(f"Linha 1 (cabeçalho), coluna {cell.column_letter}: a coluna {name} está repetida")
        if name:
            header[name] = index
    missing = [column for column in COLUMNS if column not in header]
    if missing:
        raise InvoiceReadError(f"Linha 1 (cabeçalho): faltam as colunas {', '.join(missing)} (use o modelo {TEMPLATE_PATH})")
    return header


def open_workbook(path: str, data_only: bool):
    try:
        return load_workbook(path, data_only=data_only)
    except FileNotFoundError:
        raise InvoiceReadError(f"{path}: planilha não encontrada (confira o INVOICES_PATH no .env)") from None
    except PermissionError:
        raise InvoiceReadError(f"{path}: não foi possível abrir a planilha: feche o arquivo no Excel e rode de novo") from None
    except (BadZipFile, InvalidFileException, KeyError):
        raise InvoiceReadError(f"{path}: o arquivo não é um .xlsx válido (pode ser um .csv renomeado ou uma planilha protegida por senha)") from None


def load_invoices(path: str) -> list[Invoice]:
    if Path(path).suffix.lower() != ".xlsx":
        raise InvoiceReadError(f"{path}: o formato {Path(path).suffix or 'sem extensão'} não é aceito; salve a planilha como .xlsx a partir do modelo {TEMPLATE_PATH}")
    # data_only=True traz o valor calculado das fórmulas, mas não diferencia fórmula sem
    # valor salvo de célula vazia; a segunda leitura, com as fórmulas, resolve isso
    workbook = open_workbook(path, data_only=True)
    if SHEET_NAME not in workbook.sheetnames:
        raise InvoiceReadError(f"{path}: a aba {SHEET_NAME} não existe (abas encontradas: {', '.join(workbook.sheetnames)})")
    sheet = workbook[SHEET_NAME]
    formula_sheet = open_workbook(path, data_only=False)[SHEET_NAME]
    header = read_header(sheet)
    named_columns = set(header.values())

    invoices = []
    for row, formula_row in zip(sheet.iter_rows(min_row=2), formula_sheet.iter_rows(min_row=2)):
        if is_blank(row, formula_row):
            continue
        line = row[0].row
        # Linha oculta ou filtrada é recusada para não emitir uma nota que a pessoa não está vendo
        if sheet.row_dimensions[line].hidden:
            raise InvoiceReadError(f"Linha {line}: a linha está oculta ou filtrada; mostre a linha ou apague o conteúdo dela")
        for index, cell in enumerate(row):
            if index not in named_columns and cell.value is not None and str(cell.value).strip():
                raise InvoiceReadError(f"Linha {line}, coluna {cell.column_letter}: há um valor em coluna sem cabeçalho")
        invoices.append(parse_row(row, formula_row, header))
    return invoices
