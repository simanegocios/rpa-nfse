"""Leitura e validação da planilha de notas (e da planilha de empresas).

Transforma cada linha da aba Notas num Invoice, completado pelas abas Serviços e
Empresas (Notas -> Serviço -> Empresa). Todo erro de formato sai aqui, antes de
abrir o navegador, com a linha e a coluna da célula.

Partes principais, na ordem do arquivo:
- catálogo de colunas (COLUMNS e os grupos *_COLUMNS) e listas do portal
  (texto exibido -> value da opção);
- modelos: WorkSite, ForeignTaker, ForeignTrade, IssWithholding, Invoice;
- parsers de um valor de célula (parse_*, choice_parser, country_parser) e a
  tabela PARSERS / column_parser;
- regras comuns da célula: read_cell, read_field (acrescentam a posição ao erro);
- planilha de empresas: KeyedSheet, CompanySheet, ServiceSheet, Companies;
- montagem da nota: parse_row (herança por nível), parse_work_site,
  choose_service;
- abertura do arquivo e ponto de entrada: open_workbook(s), load_invoices.

Importado por: main.py, emission_log.py, certificates.py (parse_cnpj),
build_templates.py e portal_session.py. Para adicionar uma coluna, veja o
roteiro no CLAUDE.md.
"""

import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path
from typing import Callable
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.worksheet import Worksheet

from countries import BRAZIL, COUNTRIES
from currencies import CURRENCIES

# Códigos aceitos no campo "Regime de apuração dos tributos no Simples Nacional"
SIMPLES_REGIMES = {"1", "2", "3"}

# UFs aceitas na coluna municipio_prestacao (formato Cidade/UF)
STATES = {
    "AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA", "MG", "MS", "MT", "PA",
    "PB", "PE", "PI", "PR", "RJ", "RN", "RO", "RR", "RS", "SC", "SE", "SP", "TO",
}

# Colunas obrigatórias no cabeçalho da planilha. A ordem é a do modelo: primeiro o que
# muda a cada nota, depois os dados fixos do emissor. A leitura não depende da ordem
COLUMNS = (
    "cnpj_emissor", "documento_tomador", "data_competencia", "valor", "municipio_prestacao",
    "descricao_do_servico", "info_ibs_cbs", "regime_simples", "codigo_tributacao_nacional",
    "codigo_complementar_municipal", "codigo_nbs", "iss_retido", "aliquota_simples",
)

# Endereço da obra (seção "Informações para Obra", opção "Endereço no Brasil"). Ficam
# fora de COLUMNS porque são opcionais também no cabeçalho: planilhas sem obra
# continuam valendo. Município, bairro e logradouro vêm do CEP; bairro e logradouro
# só servem para sobrescrever o portal ou completar um CEP genérico de cidade
WORK_SITE_COLUMNS = (
    "obra_cep", "obra_numero", "obra_complemento", "obra_bairro", "obra_logradouro", "obra_inscricao_imobiliaria",
)

# Tomador no exterior (etapa Pessoas) e país da prestação (etapa Serviço). Também são
# opcionais no cabeçalho. localizacao_tomador vazia = Brasil, o comportamento de antes
TAKER_LOCATION_COLUMN = "localizacao_tomador"
FOREIGN_TAKER_COLUMNS = (
    "nome_tomador", "logradouro_tomador", "numero_tomador", "complemento_tomador", "bairro_tomador",
    "cidade_tomador", "codigo_postal", "regiao_tomador", "pais_tomador", "motivo_nao_nif",
)
# Opcionais mesmo com tomador no exterior (no portal, sem "*")
OPTIONAL_FOREIGN_TAKER_COLUMNS = ("complemento_tomador",)
SERVICE_COUNTRY_COLUMN = "pais_prestacao"
# Seção "Informações para Comércio Exterior": exigida quando o tomador ou o local da
# prestação está no exterior
FOREIGN_TRADE_COLUMNS = (
    "modo_prestacao", "vinculo_partes", "moeda", "valor_moeda_estrangeira",
    "mecanismo_apoio_prestador", "mecanismo_apoio_tomador", "movimentacao_temp_bens", "compartilhar_mdic",
)
# Opcionais mesmo com a seção exigida: desde a 1.8.0.0 o "Valor Total da Fatura de
# Serviços" não tem "*" (ex.: tomador no exterior pagando em reais, moeda BRL)
OPTIONAL_FOREIGN_TRADE_COLUMNS = ("valor_moeda_estrangeira",)
# Retenção do ISSQN: só com iss_retido = Sim. Opcionais no cabeçalho (planilhas antigas
# continuam valendo) e herdadas de Empresas célula a célula, como o comércio exterior
ISS_WITHHOLDING_COLUMNS = ("iss_retido_por", "aliquota_iss_retido")

# Opções das listas do portal: texto exibido -> value da <option> (ou do radio). A
# planilha usa o texto; o navegador seleciona pelo value, que não muda com a grafia
LOCATION_BRAZIL, LOCATION_ABROAD, LOCATION_NOT_INFORMED = "1", "2", "0"
TAKER_LOCATIONS = {"Brasil": LOCATION_BRAZIL, "Exterior": LOCATION_ABROAD, "Não informado": LOCATION_NOT_INFORMED}
NIF_REASONS = {"Dispensado do NIF": "1", "Não exigência do NIF": "2"}
SERVICE_MODES = {
    "Transfronteiriço": "1", "Consumo no Brasil": "2", "Movimento Temporário de Pessoas Físicas": "3",
    "Consumo no Exterior": "4",
}
PARTY_LINKS = {
    "Sem vínculo com o tomador/ Prestador": "0", "Controlada": "1", "Controladora": "2", "Coligada": "3",
    "Matriz": "4", "Filial ou sucursal": "5", "Outro vínculo": "6", "Desconhecido": "9",
}
PROVIDER_SUPPORT = {
    "Nenhum": "1",
    "ACC - Adiantamento sobre Contrato de Câmbio – Redução a Zero do IR e do IOF": "2",
    "ACE – Adiantamento sobre Cambiais Entregues - Redução a Zero do IR e do IOF": "3",
    "BNDES-Exim Pós-Embarque – Serviços": "4",
    "BNDES-Exim Pré-Embarque - Serviços": "5",
    "FGE - Fundo de Garantia à Exportação": "6",
    "PROEX - Equalização": "7",
    "PROEX - Financiamento": "8",
}
TAKER_SUPPORT = {
    "Nenhum": "1",
    "Adm.Pública e Repr.Internacional": "2",
    "Alugueis e Arrend.Mercantil de maquinas, equip., embarc.e aeronaves": "3",
    "Arrendamento Mercantil de aeronave para empresa de transporte aéreo público": "4",
    "Comissão a agentes externos na exportação": "5",
    "Despesas de armazenagem, mov.e transporte de carga no exterior": "6",
    "Eventos FIFA(subsidiária)": "7",
    "Eventos FIFA": "8",
    "Fretes, arrendamentos de embarcações ou aeronaves e outros": "9",
    "Material Aeronáutico": "10",
    "Promoção de Bens no Exterior": "11",
    "Promoção de Dest.Turísticos Brasileiros": "12",
    "Promoção do Brasil no Exterior": "13",
    "Promoção Serviços no Exterior": "14",
    "RECINE": "15",
    "RECOPA": "16",
    "Registro e Manutenção de marcas, patentes e cultivares": "17",
    "REICOMP": "18",
    "REIDI": "19",
    "REPENEC": "20",
    "REPES": "21",
    "RETAERO": "22",
    "RETID": "23",
    "Royalties, Assistência Técnica, Científica e Assemelhados": "24",
    "Serviços de avaliação da conformidade vinculados aos Acordos da OMC": "25",
    "ZPE": "26",
}
TEMPORARY_GOODS = {
    "Não": "1", "Vinculada - Declaração de Importação": "2", "Vinculada - Declaração de Exportação": "3",
}
# Radio ISSQN.TipoRetencao; os values são os do tpRetISSQN do XML (1 = não retido)
WITHHELD_BY_TAKER, WITHHELD_BY_INTERMEDIARY = "2", "3"
ISS_WITHHELD_BY = {"Tomador": WITHHELD_BY_TAKER, "Intermediário": WITHHELD_BY_INTERMEDIARY}
# Faixa aceita para a alíquota do ISS retido. O máximo é o da LC 116/2003 (art. 8º, II).
# O mínimo fica abaixo dos 2% da lei (art. 8º-A) para aceitar alíquotas menores
ISS_RATE_RANGE = (Decimal("1.8"), Decimal("5"))

# Colunas que mudam a cada nota e por isso ficam só na aba Notas. As demais podem
# vir da planilha de empresas (COMPANIES_PATH) quando a célula da nota está vazia
PER_INVOICE_COLUMNS = ("cnpj_emissor", "data_competencia", "valor")
# O tomador é herdado em bloco (TAKER_COLUMNS), nunca célula a célula
INHERITABLE_COLUMNS = tuple(column for column in COLUMNS if column not in (*PER_INVOICE_COLUMNS, "documento_tomador"))
# Obrigatórias no cabeçalho de Empresas (as de antes, para as planilhas atuais valerem)
COMPANY_COLUMNS = ("cnpj_emissor", *INHERITABLE_COLUMNS)
# Tomador: herdado inteiro, só quando todas estas células estão vazias na nota, para
# nunca misturar o nome de um cliente com o endereço ou o documento de outro
TAKER_COLUMNS = (TAKER_LOCATION_COLUMN, "documento_tomador", *FOREIGN_TAKER_COLUMNS)
# Opcionais no cabeçalho de Empresas: tomador e obra (em bloco), país da prestação e
# comércio exterior (célula a célula)
COMPANY_OPTIONAL_COLUMNS = (*TAKER_COLUMNS, SERVICE_COUNTRY_COLUMN, *FOREIGN_TRADE_COLUMNS, *ISS_WITHHOLDING_COLUMNS,
                            *WORK_SITE_COLUMNS)
# Colunas opcionais no cabeçalho herdadas célula a célula (as demais, em bloco)
CELL_INHERITED_OPTIONAL_COLUMNS = (SERVICE_COUNTRY_COLUMN, *FOREIGN_TRADE_COLUMNS, *ISS_WITHHOLDING_COLUMNS)
# Colunas que podem ficar vazias: nem toda nota tem NBS
OPTIONAL_COLUMNS = ("codigo_nbs",)
# Vazio de propósito: com a planilha de empresas, a célula vazia herda o valor do serviço
# ou da empresa, então "-" é o jeito de dizer "esta nota não tem NBS"
EXPLICIT_EMPTY = "-"
# Colunas obrigatórias em que "-" também vale: o código complementar municipal só existe
# nos municípios que o cadastraram (em Nova Lima/MG o portal nem mostra o campo). A
# célula vazia continua sendo erro, para um código esquecido não passar em silêncio
REQUIRED_DASH_COLUMNS = ("codigo_complementar_municipal",)
# Colunas em que "-" vale em qualquer nível (Notas, Serviços, Empresas): as opcionais e as
# dos blocos, onde ele desliga o valor dos níveis de baixo. Numa coluna obrigatória o "-"
# deixaria o campo vazio, então lá ele continua sendo erro (exceto em REQUIRED_DASH_COLUMNS)
DASH_COLUMNS = (*OPTIONAL_COLUMNS, TAKER_LOCATION_COLUMN, *OPTIONAL_FOREIGN_TAKER_COLUMNS, SERVICE_COUNTRY_COLUMN,
                *FOREIGN_TRADE_COLUMNS, *ISS_WITHHOLDING_COLUMNS, *WORK_SITE_COLUMNS, *REQUIRED_DASH_COLUMNS)
# Colunas que as abas Empresas e Serviços podem completar; as outras são ignoradas
# (ex.: razao_social, só para a pessoa identificar a linha)
LEVEL_COLUMNS = (*INHERITABLE_COLUMNS, *COMPANY_OPTIONAL_COLUMNS)
# Coluna da aba Notas (e chave da aba Serviços, com o CNPJ) que escolhe o serviço
SERVICE_KEY_COLUMN = "servico"

# Aba lida da planilha: pelo nome, porque a aba ativa depende de onde o analista
# parou ao salvar e a primeira muda se ele reordenar as abas
SHEET_NAME = "Notas"
TEMPLATE_PATH = "solicitacoes/notas.exemplo.xlsx"
COMPANIES_SHEET_NAME = "Empresas"
COMPANIES_TEMPLATE_PATH = "solicitacoes/empresas.exemplo.xlsx"
# Aba opcional da planilha de empresas: os serviços de cada emissor
SERVICES_SHEET_NAME = "Serviços"

CENTS = Decimal("0.01")
# Diferença tratada como ruído de ponto flutuante do Excel (259.70999999 = 259,71).
# Acima disso é uma casa decimal de verdade, que não pode ser arredondada em silêncio
FLOAT_NOISE = Decimal("0.000001")


class InvoiceReadError(ValueError):
    # Erro de leitura da planilha com a posição (linha e coluna) da célula com problema
    pass


@dataclass
class WorkSite:
    # Endereço da obra no Brasil; os campos opcionais ficam vazios ("")
    postal_code: str  # CEP só com os 8 dígitos
    number: str  # texto: aceita "S/N"
    complement: str
    district: str  # bairro; vazio = o que o portal trouxe pelo CEP
    street: str  # logradouro; vazio = o que o portal trouxe pelo CEP
    property_registration: str  # inscrição imobiliária fiscal
    # A obra veio da planilha de empresas (só para as mensagens; fora da comparação)
    from_companies: bool = field(default=False, compare=False)

    def key(self) -> str:
        # Identifica a obra no registro de notas emitidas
        return f"{self.postal_code}, {self.number.upper()}"


@dataclass
class ForeignTaker:
    # Tomador no exterior sem NIF; os códigos são os values das listas do portal
    name: str
    street: str
    number: str
    complement: str  # opcional; vazio = não preencher
    district: str
    city: str
    postal_code: str  # texto livre: o código postal estrangeiro não tem formato fixo
    region: str  # estado, província ou região
    country: str  # código ISO alfa-2, ex.: US
    nif_reason: str  # value de NIF_REASONS

    def key(self) -> str:
        # Identifica o tomador no registro de notas emitidas (não há documento)
        return f"{self.country} | {self.name}"


@dataclass
class ForeignTrade:
    # Seção "Informações para Comércio Exterior"; os códigos são os values do portal
    service_mode: str
    party_link: str
    currency: str  # sigla ISO 4217, ex.: USD (ver currencies.py)
    foreign_amount: Decimal | None  # valor do serviço na moeda estrangeira; None = não informado
    provider_support: str
    taker_support: str
    temporary_goods: str
    share_with_mdic: bool


@dataclass
class IssWithholding:
    # Retenção do ISSQN (iss_retido = Sim)
    withheld_by: str  # value de ISS_WITHHELD_BY
    rate: Decimal  # alíquota do ISS retido em %, ex.: 2,00


@dataclass
class Invoice:
    # Uma linha da planilha = uma NFS-e a emitir
    issuer_cnpj: str
    competence_date: str  # dd/mm/aaaa, formato do campo DataCompetencia
    ibs_cbs_info: bool  # "Sim"/"Não": preencher informações de IBS/CBS
    simples_regime: str  # 1, 2 ou 3 (value do <select> no portal)
    taker_document: str  # vazio quando o tomador está no exterior ou não é informado
    service_city: str  # município de prestação, sem a UF (é o texto digitado na busca); vazio fora do Brasil
    service_state: str  # UF do município, usada para escolher o resultado exato
    service_code: str  # código de tributação nacional, ex.: 04.12.01
    municipal_code: str  # código complementar municipal, ex.: 04.12.01.001; vazio fora do Brasil
    nbs_code: str  # código NBS só com os dígitos, ex.: 123012200; vazio se a nota não tiver
    description: str
    amount: Decimal
    simples_rate: Decimal  # alíquota do Simples Nacional em %, ex.: 8,79
    iss_withholding: IssWithholding | None = None  # None = iss_retido = Não
    work_site: WorkSite | None = None  # endereço da obra; None = nota sem obra
    taker_location: str = LOCATION_BRAZIL  # value de TAKER_LOCATIONS
    foreign_taker: ForeignTaker | None = None  # só com taker_location = LOCATION_ABROAD
    service_country: str = BRAZIL  # país da prestação (código ISO alfa-2)
    foreign_trade: ForeignTrade | None = None  # exigido com tomador ou prestação no exterior
    # Algum campo veio da planilha de empresas (só para o resumo; fora da comparação)
    from_companies: bool = field(default=False, compare=False)
    # Serviço da aba Serviços usado para completar a nota; vazio = nenhum (só para o resumo)
    service_name: str = field(default="", compare=False)

    @property
    def taker_label(self) -> str:
        # Identifica o tomador nas mensagens: o documento ou, sem ele, o nome e o país
        if self.foreign_taker:
            return f"{self.foreign_taker.name} ({COUNTRIES[self.foreign_taker.country]})"
        return self.taker_document or "tomador não informado"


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


def parse_percent(value: object, is_percent_format: bool = False) -> Decimal:
    # Alíquota em %. Em célula com formato de percentual o Excel guarda a fração:
    # 8,39% chega como 0.0839, por isso o formato da célula decide a escala
    if isinstance(value, str):
        number = parse_amount(value.replace("%", ""))  # "4,50%" é o formato de percentual do Sheets
    elif is_percent_format and is_number(value):
        number = number_from_float(value, 100)
    else:
        number = parse_number(value)
    return check_two_decimals(number, value)


def parse_simples_rate(value: object, is_percent_format: bool = False) -> Decimal:
    rate = parse_percent(value, is_percent_format)
    # Abaixo de 1 quase sempre é fração sem o formato de %: 0,08 seria 8%, não 0,08%
    if not 1 <= rate < 100:
        raise ValueError(f"alíquota inválida: {rate}% (use um percentual de 1 a 100, ex.: 8,39)")
    return rate


def parse_iss_rate(value: object, is_percent_format: bool = False) -> Decimal:
    # Mesmas regras de % da alíquota do Simples, com a faixa legal do ISS no lugar de
    # 1 a 100: pega a alíquota do Simples (9,35) digitada na coluna errada e a fração sem
    # o formato de % (0,02 seria 2%, não 0,02%)
    rate = parse_percent(value, is_percent_format)
    low, high = ISS_RATE_RANGE
    if not low <= rate <= high:
        hint = " (se quis dizer {0}%, formate a célula como %)".format(rate * 100) if rate < 1 else ""
        raise ValueError(f"alíquota do ISS inválida: {rate}% (use de {str(low).replace('.', ',')}% a {high}%, "
                         f"ex.: 2,00){hint}")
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


def parse_service_code(value: object) -> str:
    # O portal mostra o código com pontos ("17.06.01 - Propaganda...") e o script escolhe
    # o resultado que contém o código: "170601" achava a opção na busca, mas não casava
    # com o texto. Aceita com ou sem pontos (e sem espaços) e devolve sempre com pontos
    code = re.sub(r"\s", "", parse_text(value))
    if not re.fullmatch(r"\d{2}\.\d{2}\.\d{2}|\d{6}", code):
        raise ValueError(f"código de tributação nacional inválido: {value!r} (use o formato 17.06.01 ou 170601)")
    digits = code.replace(".", "")
    return f"{digits[:2]}.{digits[2:4]}.{digits[4:]}"


def parse_municipal_code(value: object) -> str:
    # O script procura a opção do portal pelo texto do código: um espaço no meio, comum
    # ao colar de uma página ou PDF (inclusive o não separável), faria a busca esperar
    # até o tempo limite. Remove os espaços e confere o formato antes de abrir o navegador
    code = re.sub(r"\s", "", parse_text(value))
    if code and not re.fullmatch(r"\d{2}\.\d{2}\.\d{2}\.\d{3}", code):
        raise ValueError(f"código complementar municipal inválido: {value!r} (use o formato 13.03.01.002)")
    return code


def parse_postal_code(value: object) -> str:
    # CEP em célula numérica já perdeu os zeros à esquerda (CEPs de SP começam com 0):
    # recusa em vez de completar, como nos documentos
    if is_number(value):
        raise ValueError(f"a célula guarda o número {value}, e um CEP em número pode ter perdido zeros à esquerda: {TEXT_FORMAT_HINT}")
    postal_code = re.sub(r"[\s.-]", "", parse_text(value))
    if postal_code and not re.fullmatch(r"\d{8}", postal_code):
        raise ValueError(f"CEP inválido: {value!r} (use 8 dígitos, ex.: 20040-002)")
    return postal_code


def parse_street_number(value: object) -> str:
    # Número do endereço é texto ("S/N", "100A"); um inteiro digitado em célula Geral
    # não perde nada e é aceito
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    return parse_text(value)


def normalize_text(text: str) -> str:
    # Remove acentos, ignora maiúsculas/minúsculas e trata hífen, travessão e apóstrofo
    # como espaço: "São João del-Rei" e "sao joao del rei" ficam iguais
    without_accents = "".join(
        c for c in unicodedata.normalize("NFKD", text) if not unicodedata.combining(c)
    )
    return " ".join(re.sub(r"[-–—'’]", " ", without_accents).casefold().split())


def choice_parser(options: dict[str, str]) -> Callable[[object], str]:
    # Opção de uma lista do portal, escrita como aparece na tela (sem diferenciar acento
    # nem caixa); devolve o value da opção, que é o que o navegador seleciona
    by_text = {normalize_text(text): code for text, code in options.items()}

    def parse(value: object) -> str:
        code = by_text.get(normalize_text(parse_text(value)))
        if code is None:
            raise ValueError(f"opção inválida: {value!r} (use uma de: {'; '.join(options)})")
        return code
    return parse


def country_parser(allow_brazil: bool) -> Callable[[object], str]:
    # País pelo nome como no portal ("Estados Unidos") ou pelo código de 2 letras ("US");
    # devolve o código, que é o value da lista de países
    names = {normalize_text(name): code for code, name in COUNTRIES.items()}
    if allow_brazil:
        names[normalize_text("Brasil")] = BRAZIL

    def parse(value: object) -> str:
        text = parse_text(value)
        code = text.upper() if text.upper() in COUNTRIES or (allow_brazil and text.upper() == BRAZIL) else names.get(normalize_text(text))
        if code is None:
            hint = "" if allow_brazil or normalize_text(text) != "brasil" else "; para tomador no Brasil, use Brasil em localizacao_tomador"
            raise ValueError(f"país inválido: {value!r} (use o nome como aparece no portal, ex.: Estados Unidos, "
                             f"ou o código de 2 letras, ex.: US){hint}")
        return code
    return parse


CURRENCY_BY_NUMBER = {number: code for code, (number, _) in CURRENCIES.items()}


def parse_currency_code(value: object) -> str:
    # Moeda pela sigla ISO 4217 (USD, EUR) ou pelo número ISO 4217 (840, 978); devolve a
    # sigla, que o portal mostra na lista de moedas (ver currencies.py). Completar o número
    # com zeros é seguro aqui, ao contrário dos documentos: o código nunca tem outro
    # tamanho, então 32 só pode ser 032 (peso argentino)
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = str(value) if isinstance(value, int) else parse_text(value)
    if re.fullmatch(r"\d{1,3}", text):
        code = CURRENCY_BY_NUMBER.get(text.zfill(3))
    else:
        code = text.upper() if text.upper() in CURRENCIES else None
    if code is None:
        raise ValueError(f"moeda inválida: {value!r} (use a sigla ou o número ISO 4217, ex.: USD ou 840 para dólar, "
                         f"EUR ou 978 para euro)")
    return code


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


def read_cell(cell: Cell, formula_cell: Cell, required: bool, allow_dash: bool | None = None) -> object:
    # Regras comuns a todas as colunas, antes do parser específico. allow_dash diz se
    # "-" vale como vazio; por padrão, só em campo opcional
    if allow_dash is None:
        allow_dash = not required
    if cell.data_type == "e":
        raise ValueError(f"a célula tem o erro {cell.value} do Excel: corrija a fórmula")
    if cell.value is None and formula_cell.data_type == "f":
        # Sem valor salvo a fórmula é lida como vazia (ex.: arquivo que não foi salvo pelo Excel)
        raise ValueError("a fórmula não tem valor calculado: abra o arquivo no Excel e salve")
    if isinstance(cell.value, bool):  # testado antes de número porque bool é int em Python
        raise ValueError(f"a célula tem o valor lógico {cell.value}: digite o conteúdo da coluna")
    if isinstance(cell.value, str) and cell.value.strip() == EXPLICIT_EMPTY:
        if not allow_dash:
            raise ValueError(f'"{EXPLICIT_EMPTY}" deixa o campo vazio de propósito, mas ele é obrigatório nesta nota: '
                             f'preencha a célula')
        return ""
    if cell.value is None or (isinstance(cell.value, str) and not cell.value.strip()):
        if required:
            raise ValueError("a célula está vazia")
        return ""
    return cell.value


def read_field(cell: Cell, formula_cell: Cell, column: str, parser: Callable[[object], object], required: bool = True,
               source: str = "", allow_dash: bool | None = None):
    # Aplica o parser na célula e, em caso de erro, informa a linha e a coluna
    # (source identifica a planilha quando não é a de notas)
    try:
        value = read_cell(cell, formula_cell, required, allow_dash)
        # Opcional vazio (ou "-") continua vazio, sem passar pelo parser: assim as listas
        # fechadas não precisam aceitar o vazio como opção
        return value if value == "" else parser(value)
    except ValueError as error:
        raise InvoiceReadError(f"{source}Linha {cell.row}, coluna {cell.column_letter} ({column}): {error}") from error


# Parser de cada coluna; as que não estão aqui são texto livre
PARSERS: dict[str, Callable[[object], object]] = {
    "cnpj_emissor": parse_cnpj,
    "data_competencia": parse_competence_date,
    "info_ibs_cbs": parse_yes_no,
    "regime_simples": parse_simples_regime,
    "documento_tomador": parse_taker_document,
    "municipio_prestacao": parse_city_state,
    "codigo_nbs": parse_nbs_code,
    "codigo_complementar_municipal": parse_municipal_code,
    "codigo_tributacao_nacional": parse_service_code,
    "valor": parse_two_decimals,
    "iss_retido": parse_yes_no,
    "iss_retido_por": choice_parser(ISS_WITHHELD_BY),
    "obra_cep": parse_postal_code,
    "obra_numero": parse_street_number,
    TAKER_LOCATION_COLUMN: choice_parser(TAKER_LOCATIONS),
    "numero_tomador": parse_street_number,
    "pais_tomador": country_parser(allow_brazil=False),
    "motivo_nao_nif": choice_parser(NIF_REASONS),
    SERVICE_COUNTRY_COLUMN: country_parser(allow_brazil=True),
    "modo_prestacao": choice_parser(SERVICE_MODES),
    "vinculo_partes": choice_parser(PARTY_LINKS),
    "moeda": parse_currency_code,
    "valor_moeda_estrangeira": parse_two_decimals,
    "mecanismo_apoio_prestador": choice_parser(PROVIDER_SUPPORT),
    "mecanismo_apoio_tomador": choice_parser(TAKER_SUPPORT),
    "movimentacao_temp_bens": choice_parser(TEMPORARY_GOODS),
    "compartilhar_mdic": parse_yes_no,
}


def column_parser(column: str, cell: Cell) -> Callable[[object], object]:
    # A alíquota depende do formato da célula de onde veio (com % o Excel guarda a fração)
    if column == "aliquota_simples":
        return lambda value: parse_simples_rate(value, is_percent_format(cell))
    if column == "aliquota_iss_retido":
        return lambda value: parse_iss_rate(value, is_percent_format(cell))
    return PARSERS.get(column, parse_text)


def is_empty_cell(cell: Cell, formula_cell: Cell) -> bool:
    # Vazia de verdade. Fórmula sem valor salvo também é lida como vazia, mas não pode
    # herdar o valor da empresa: read_cell a recusa
    if formula_cell.data_type == "f":
        return False
    return cell.value is None or (isinstance(cell.value, str) and not cell.value.strip())


def check_visible_row(sheet: Worksheet, row: tuple[Cell, ...], header: dict[str, int], source: str = ""):
    line = row[0].row
    # Linha oculta ou filtrada é recusada para não usar dados que a pessoa não está vendo
    if sheet.row_dimensions[line].hidden:
        raise InvoiceReadError(f"{source}Linha {line}: a linha está oculta ou filtrada; mostre a linha ou apague o conteúdo dela")
    named_columns = set(header.values())
    for index, cell in enumerate(row):
        if index not in named_columns and cell.value is not None and str(cell.value).strip():
            raise InvoiceReadError(f"{source}Linha {line}, coluna {cell.column_letter}: há um valor em coluna sem cabeçalho")


def is_dash(cells: tuple[Cell, Cell] | None) -> bool:
    return cells is not None and isinstance(cells[0].value, str) and cells[0].value.strip() == EXPLICIT_EMPTY


class KeyedSheet:
    # Uma aba da planilha de empresas (Empresas ou Serviços) com uma linha por chave. Só as
    # colunas da chave são conferidas em todas as linhas; o resto só nas linhas usadas
    # pelas notas, para um erro numa linha que não está sendo usada não bloquear a execução
    rejects_taker = False

    def __init__(self, path: str, sheet: Worksheet, formula_sheet: Worksheet, sheet_name: str,
                 required: tuple[str, ...]):
        self.path = path
        self.sheet = sheet
        self.sheet_name = sheet_name
        self.source = f"{path} (aba {sheet_name}): "
        try:
            self.header = read_header(sheet, required, COMPANIES_TEMPLATE_PATH)
        except InvoiceReadError as error:
            raise InvoiceReadError(f"{self.source}{error}") from error
        self.rows: dict[object, tuple[tuple[Cell, ...], tuple[Cell, ...]]] = {}
        self.checked: set[object] = set()
        for row, formula_row in data_rows(sheet, formula_sheet):
            key = self.read_key(row, formula_row)
            if key in self.rows:
                raise InvoiceReadError(
                    f"{self.source}Linha {row[0].row}: {self.describe(key)} já está na linha {self.line(key)}; "
                    f"{self.unique_hint}")
            self.rows[key] = (row, formula_row)

    unique_hint = ""

    def read_key(self, row: tuple[Cell, ...], formula_row: tuple[Cell, ...]) -> object:
        raise NotImplementedError

    def describe(self, key: object) -> str:
        raise NotImplementedError

    def key_field(self, row: tuple[Cell, ...], formula_row: tuple[Cell, ...], column: str,
                  parser: Callable[[object], object]):
        index = self.header[column]
        return read_field(row[index], formula_row[index], column, parser, source=self.source)

    def line(self, key: object) -> int:
        return self.rows[key][0][0].row

    def cells(self, key: object, column: str) -> tuple[Cell, Cell] | None:
        # Células da linha nesta coluna; None se a chave não tem linha ou a coluna não
        # está no cabeçalho da aba
        if key not in self.rows or column not in self.header:
            return None
        self.check(key)
        row, formula_row = self.rows[key]
        index = self.header[column]
        return row[index], formula_row[index]

    def check(self, key: object):
        # Confere a linha inteira de uma chave usada nas notas, mesmo os campos que a nota
        # sobrescreve, para o resultado não depender do que está preenchido na aba Notas.
        # Célula vazia é aceita aqui: se faltar o valor, o erro sai na nota que precisava dele
        if key not in self.rows or key in self.checked:
            return
        row, formula_row = self.rows[key]
        check_visible_row(self.sheet, row, self.header, self.source)
        for column in LEVEL_COLUMNS:
            index = self.header.get(column)
            if index is None or is_empty_cell(row[index], formula_row[index]):
                continue
            if self.rejects_taker and column in TAKER_COLUMNS:
                raise InvoiceReadError(
                    f"{self.source}Linha {row[0].row}, coluna {row[index].column_letter} ({column}): o tomador não "
                    f"vem mais da aba {self.sheet_name}; leve-o para a aba {SERVICES_SHEET_NAME} ou para a nota")
            read_field(row[index], formula_row[index], column, column_parser(column, row[index]), required=False,
                       source=self.source, allow_dash=column in DASH_COLUMNS)
        self.checked.add(key)


class CompanySheet(KeyedSheet):
    # Aba Empresas: dados fixos de cada emissor (chave: CNPJ). O tomador não vem daqui: ele
    # vem da nota ou do serviço
    rejects_taker = True
    unique_hint = "deixe uma linha por empresa"

    def read_key(self, row, formula_row) -> str:
        return self.key_field(row, formula_row, "cnpj_emissor", parse_cnpj)

    def describe(self, key) -> str:
        return f"o CNPJ {key}"


class ServiceSheet(KeyedSheet):
    # Aba Serviços: os serviços de cada emissor (chave: CNPJ + apelido do serviço). O apelido
    # é comparado sem acento nem caixa, para "Consultoria" e "consultoria" serem o mesmo
    unique_hint = "deixe uma linha por serviço de cada empresa"

    def __init__(self, *args, **kwargs):
        self.names: dict[tuple[str, str], str] = {}  # chave -> apelido como está na planilha
        super().__init__(*args, **kwargs)
        self.by_cnpj: dict[str, list[tuple[str, str]]] = {}
        for key in self.rows:
            self.by_cnpj.setdefault(key[0], []).append(key)

    def read_key(self, row, formula_row) -> tuple[str, str]:
        cnpj = self.key_field(row, formula_row, "cnpj_emissor", parse_cnpj)
        name = self.key_field(row, formula_row, SERVICE_KEY_COLUMN, parse_text)
        key = (cnpj, normalize_text(name))
        self.names.setdefault(key, name)
        return key

    def describe(self, key) -> str:
        return f'o serviço "{self.names[key]}" do CNPJ {key[0]}'

    def names_of(self, cnpj: str) -> str:
        return ", ".join(f'"{self.names[key]}"' for key in self.by_cnpj.get(cnpj, []))


class Companies:
    # Planilha de empresas (COMPANIES_PATH): a aba Empresas e, opcional, a aba Serviços. Elas
    # completam as células vazias da aba Notas, nesta ordem: Notas -> Serviço -> Empresa
    def __init__(self, path: str):
        self.path = path
        workbook, formula_workbook = open_workbooks(path, "COMPANIES_PATH", COMPANIES_TEMPLATE_PATH)
        sheet, formula_sheet = workbook_sheet(path, workbook, formula_workbook, COMPANIES_SHEET_NAME)
        has_services = SERVICES_SHEET_NAME in workbook.sheetnames
        # Sem a aba Serviços, a aba Empresas guarda os dados do serviço e precisa das colunas
        # de antes; com ela, esses dados podem morar no serviço
        self.companies = CompanySheet(path, sheet, formula_sheet, COMPANIES_SHEET_NAME,
                                      ("cnpj_emissor",) if has_services else COMPANY_COLUMNS)
        self.services: ServiceSheet | None = None
        if has_services:
            self.services = ServiceSheet(path, workbook[SERVICES_SHEET_NAME], formula_workbook[SERVICES_SHEET_NAME],
                                         SERVICES_SHEET_NAME, ("cnpj_emissor", SERVICE_KEY_COLUMN))


@dataclass
class Level:
    # Um lugar de onde o valor de uma coluna pode vir: a aba Notas, o serviço ou a empresa
    source: str  # prefixo das mensagens de erro ("" na aba Notas)
    sheet_name: str
    line: int  # linha da planilha
    cells: Callable[[str], tuple[Cell, Cell] | None]  # None: coluna fora do cabeçalho da aba
    label: str  # como o nível aparece nas mensagens, ex.: 'aba Serviços, serviço "X", linha 3'


# Origem de um valor: as células (None = coluna fora do cabeçalho) e o nível de onde vieram
Origin = tuple[tuple[Cell, Cell] | None, Level]


def first_filled(levels: list[Level], columns: tuple[str, ...]) -> Level | None:
    # Primeiro nível com alguma destas colunas preenchida ("-" conta: ele desliga os de baixo)
    for level in levels:
        if any(cells is not None and not is_empty_cell(*cells) for cells in map(level.cells, columns)):
            return level
    return None


def parse_work_site(origins: dict[str, Origin]) -> WorkSite | None:
    # Endereço da obra, já com as células do nível escolhido (em bloco: o primeiro nível com
    # alguma coluna da obra preenchida, para nunca misturar o CEP de um endereço com o número
    # de outro; "-" numa delas diz que a nota não tem obra mesmo que o nível de baixo tenha).
    # Tudo vazio = nota sem obra
    values = {}
    for column, (cells, level) in origins.items():
        values[column] = "" if cells is None else read_field(
            *cells, column, column_parser(column, cells[0]), required=False, source=level.source)
    if not any(values.values()):
        return None

    def missing(column: str, reason: str) -> InvoiceReadError:
        cells, level = origins[column]
        position = (f"{level.source}Linha {level.line} ({column}): a coluna não está na aba {level.sheet_name}"
                    if cells is None else
                    f"{level.source}Linha {cells[0].row}, coluna {cells[0].column_letter} ({column}): a célula está vazia")
        return InvoiceReadError(f"{position}, {reason}")

    filled = ", ".join(column for column, value in values.items() if value)
    for column in ("obra_cep", "obra_numero"):
        if not values[column]:
            raise missing(column, f"mas a nota tem dados da obra ({filled}); o endereço da obra precisa de CEP e número")
    # Com um deles, o outro também é sobrescrito: misturar o bairro de um endereço com
    # o logradouro trazido pelo CEP de outro daria um endereço que não existe
    if bool(values["obra_bairro"]) != bool(values["obra_logradouro"]):
        empty = "obra_logradouro" if values["obra_bairro"] else "obra_bairro"
        raise missing(empty, "mas a outra está preenchida; informe bairro e logradouro juntos ou deixe os dois para o CEP")
    return WorkSite(
        postal_code=values["obra_cep"],
        number=values["obra_numero"],
        complement=values["obra_complemento"],
        district=values["obra_bairro"],
        street=values["obra_logradouro"],
        property_registration=values["obra_inscricao_imobiliaria"],
        from_companies=any(level.source and values[column] for column, (_, level) in origins.items()),
    )


def parse_row(row: tuple[Cell, ...], formula_row: tuple[Cell, ...], header: dict[str, int], companies: Companies | None = None) -> Invoice:
    from_companies = False

    def notes_cells(column: str) -> tuple[Cell, Cell] | None:
        index = header.get(column)
        return None if index is None else (row[index], formula_row[index])

    notes = Level("", SHEET_NAME, row[0].row, notes_cells, f"aba {SHEET_NAME}")
    # Os níveis só são conhecidos depois do CNPJ; até lá, só a aba Notas
    company = service = None
    all_levels: tuple[Level, ...] = (notes,)
    issuer_cnpj = ""

    def missing(column: str, reason: str = "", levels: tuple[Level, ...] = ()) -> InvoiceReadError:
        # Campo obrigatório vazio: aponta a célula da nota e diz por que os outros níveis
        # consultados (serviço, empresa) não completaram
        cells = notes_cells(column)
        if cells:
            position = f"Linha {cells[0].row}, coluna {cells[0].column_letter} ({column}): a célula está vazia"
        else:
            position = f"Linha {row[0].row} ({column}): a coluna não está na aba {SHEET_NAME}"
        if companies is not None and levels:
            why = []
            for level in levels:
                if level is notes:
                    continue
                why.append(f"a coluna não está na aba {level.sheet_name}" if level.cells(column) is None
                           else f"vazia também na {level.label}")
            inherits = column in INHERITABLE_COLUMNS or column in CELL_INHERITED_OPTIONAL_COLUMNS
            if company is None and inherits:
                why.append(f"o CNPJ {issuer_cnpj} não está na aba {COMPANIES_SHEET_NAME}")
            if why:
                position += f" ({'; '.join(why)} de {companies.path})"
        return InvoiceReadError(f"{position}, mas {reason}" if reason else position)

    def read_origin(column: str, origin: Origin, required: bool, reason: str = "",
                    levels: tuple[Level, ...] = ()):
        # Lê o valor de onde ele veio. levels são os níveis consultados, para a mensagem de
        # campo vazio explicar por que nenhum deles completou o campo
        nonlocal from_companies
        cells, level = origin
        if cells is None or (required and is_empty_cell(*cells)):
            if not required:
                return ""
            if level is notes:
                raise missing(column, reason, levels)
            # Campo de um bloco que veio do serviço: aponta a célula de lá
            position = (f"Linha {level.line} ({column}): a coluna não está na aba {level.sheet_name}" if cells is None
                        else f"Linha {cells[0].row}, coluna {cells[0].column_letter} ({column}): a célula está vazia")
            raise InvoiceReadError(f"{level.source}{position}" + (f", mas {reason}" if reason else ""))
        value = read_field(*cells, column, column_parser(column, cells[0]), required, source=level.source,
                           allow_dash=True if column in REQUIRED_DASH_COLUMNS else None)
        if level.source and value != "":
            from_companies = True
        return value

    def value_of(column: str, required: bool | None = None, reason: str = ""):
        # Célula a célula: o primeiro nível com a célula preenchida vence (Notas -> Serviço
        # -> Empresa); "-" para a busca e deixa o campo vazio
        if required is None:
            required = column not in OPTIONAL_COLUMNS
        inherits = column in INHERITABLE_COLUMNS or column in CELL_INHERITED_OPTIONAL_COLUMNS
        levels = all_levels if inherits else (notes,)
        level = first_filled(list(levels), (column,)) or notes
        return read_origin(column, (level.cells(column), level), required, reason, levels)

    def block_origins(columns: tuple[str, ...], levels: tuple[Level, ...]) -> tuple[dict[str, Origin], Level]:
        # Em bloco: todas as colunas vêm do primeiro nível com alguma delas preenchida
        level = first_filled(list(levels), columns) or notes
        return {column: (level.cells(column), level) for column in columns}, level

    def reject_filled(origins: dict[str, Origin], columns: tuple[str, ...], reason: str):
        # Célula preenchida que esta nota não usaria: recusa em vez de ignorar, para não
        # emitir uma nota diferente da que a pessoa está vendo na planilha ("-" vale como vazio)
        for column in columns:
            cells, level = origins[column]
            if cells is None or is_empty_cell(*cells) or is_dash(cells):
                continue
            raise InvoiceReadError(
                f"{level.source}Linha {cells[0].row}, coluna {cells[0].column_letter} ({column}): {reason}")

    def notes_origins(columns: tuple[str, ...]) -> dict[str, Origin]:
        return {column: (notes_cells(column), notes) for column in columns}

    # O CNPJ vem primeiro: ele escolhe a linha da empresa e os serviços
    issuer_cnpj = value_of("cnpj_emissor")
    service_name = ""
    if companies is not None:
        sheet = companies.companies
        if issuer_cnpj in sheet.rows:
            sheet.check(issuer_cnpj)
            line = sheet.line(issuer_cnpj)
            company = Level(sheet.source, sheet.sheet_name, line, lambda column: sheet.cells(issuer_cnpj, column),
                            f"aba {sheet.sheet_name}, linha {line}")
    service_key = choose_service(row, notes_cells(SERVICE_KEY_COLUMN), issuer_cnpj, companies)
    if service_key is not None:
        services = companies.services
        services.check(service_key)
        service_name = services.names[service_key]
        line = services.line(service_key)
        service = Level(services.source, services.sheet_name, line, lambda column: services.cells(service_key, column),
                        f'aba {services.sheet_name}, serviço "{service_name}", linha {line}')
    all_levels = tuple(level for level in (notes, service, company) if level is not None)

    # Tomador: no Brasil é identificado pelo CPF/CNPJ (o portal traz o nome); no exterior,
    # sem NIF, pelo nome e pelo endereço. Vem inteiro da nota ou inteiro do serviço, nunca
    # da empresa. nome_tomador sempre existiu nas planilhas antigas e continua ignorado
    # fora do exterior
    taker_levels = tuple(level for level in (notes, service) if level is not None)
    taker, taker_level = block_origins(TAKER_COLUMNS, taker_levels)
    from_label = (f" (o tomador veio do serviço \"{service_name}\" da aba {SERVICES_SHEET_NAME}, porque as colunas "
                  f"do tomador estão vazias na nota)") if taker_level is service else ""
    # Nota com só parte do tomador: explica por que o tomador do serviço não foi usado
    partial = [column for column, (cells, _) in taker.items() if cells is not None and not is_empty_cell(*cells)]
    partial_reason = (f"com {', '.join(partial)} preenchida na nota, o tomador inteiro vem da nota, e não do serviço "
                      f"\"{service_name}\"") if service is not None and taker_level is notes and partial else ""
    location = read_origin(TAKER_LOCATION_COLUMN, taker[TAKER_LOCATION_COLUMN], required=False) or LOCATION_BRAZIL
    other_taker_columns = tuple(column for column in FOREIGN_TAKER_COLUMNS if column != "nome_tomador")
    foreign_taker = None
    if location == LOCATION_BRAZIL:
        document_reason = partial_reason or from_label.strip(" ()")
        taker_document = read_origin("documento_tomador", taker["documento_tomador"], True, document_reason,
                                     taker_levels if taker_level is notes and not partial else ())
        reject_filled(taker, other_taker_columns,
                      f"só vale com tomador no exterior (localizacao_tomador = Exterior){from_label}; apague a célula")
    elif location == LOCATION_ABROAD:
        reject_filled(taker, ("documento_tomador",), "tomador no exterior com NIF ainda não é suportado; "
                      f"para tomador sem NIF, deixe a célula vazia{from_label}")
        taker_document = ""
        reason = f"a nota tem tomador no exterior (localizacao_tomador = Exterior){from_label}"
        if partial_reason:
            reason += f"; {partial_reason}"
        values = {column: read_origin(column, taker[column], column not in OPTIONAL_FOREIGN_TAKER_COLUMNS, reason)
                  for column in FOREIGN_TAKER_COLUMNS}
        foreign_taker = ForeignTaker(
            name=values["nome_tomador"], street=values["logradouro_tomador"], number=values["numero_tomador"],
            complement=values["complemento_tomador"], district=values["bairro_tomador"], city=values["cidade_tomador"],
            postal_code=values["codigo_postal"], region=values["regiao_tomador"], country=values["pais_tomador"],
            nif_reason=values["motivo_nao_nif"],
        )
    else:
        # Tomador não informado: lido aqui, mas o preenchimento ainda não é suportado (main.py)
        reject_filled(taker, ("documento_tomador", *other_taker_columns), "a nota não informa o tomador "
                      f"(localizacao_tomador = Não informado){from_label}; apague a célula")
        taker_document = ""

    # Local da prestação: o primeiro nível com país ou município preenchido decide o país
    # (com o município e sem país, a prestação é no Brasil; "-" no país também força o
    # Brasil). No Brasil, município e código complementar vêm célula a célula. Com país
    # estrangeiro o portal desativa o município e não carrega o código complementar: os
    # valores dos níveis acima do que decidiu e os da própria nota são recusados; os do
    # serviço ou da empresa que decidiu e os dos níveis de baixo, ignorados (como a
    # empresa com país estrangeiro sempre foi tratada)
    local_columns = ("municipio_prestacao", "codigo_complementar_municipal")
    country_level = first_filled(list(all_levels), (SERVICE_COUNTRY_COLUMN, "municipio_prestacao"))
    service_country = BRAZIL
    if country_level is not None:
        country_cells = country_level.cells(SERVICE_COUNTRY_COLUMN)
        if country_cells is not None and not is_empty_cell(*country_cells):
            service_country = read_origin(SERVICE_COUNTRY_COLUMN, (country_cells, country_level), False) or BRAZIL
    if service_country == BRAZIL:
        service_city, service_state = value_of("municipio_prestacao")
        municipal_code = value_of("codigo_complementar_municipal")
    else:
        origin = "" if country_level is notes else f" (da {country_level.label})"
        for level in all_levels[:max(all_levels.index(country_level), 1)]:
            reject_filled({column: (level.cells(column), level) for column in local_columns}, local_columns,
                          f"a prestação é no exterior ({SERVICE_COUNTRY_COLUMN} = {COUNTRIES[service_country]}"
                          f"{origin}), e o portal não usa município nem código complementar; apague a célula")
        service_city = service_state = municipal_code = ""

    # Comércio exterior: o portal exige a seção quando o tomador ou o local da prestação
    # está no exterior. Célula a célula: o serviço ou a empresa podem fixar modo, vínculo e
    # moeda, e a nota trazer só o valor em moeda estrangeira
    foreign_trade = None
    if location == LOCATION_ABROAD or service_country != BRAZIL:
        reason = ("a nota tem tomador no exterior" if location == LOCATION_ABROAD else "a prestação é no exterior") + \
            ", e o portal exige as informações de comércio exterior"
        trade = {column: value_of(column, column not in OPTIONAL_FOREIGN_TRADE_COLUMNS, reason)
                 for column in FOREIGN_TRADE_COLUMNS}
        foreign_trade = ForeignTrade(
            service_mode=trade["modo_prestacao"], party_link=trade["vinculo_partes"], currency=trade["moeda"],
            foreign_amount=trade["valor_moeda_estrangeira"] or None, provider_support=trade["mecanismo_apoio_prestador"],
            taker_support=trade["mecanismo_apoio_tomador"], temporary_goods=trade["movimentacao_temp_bens"],
            share_with_mdic=trade["compartilhar_mdic"],
        )
    else:
        # Os valores do serviço e da empresa são ignorados: o mesmo serviço pode ter
        # tomadores no Brasil e no exterior
        reject_filled(notes_origins(FOREIGN_TRADE_COLUMNS), FOREIGN_TRADE_COLUMNS,
                      "só vale com tomador ou local da prestação no exterior; apague a célula")

    # Retenção do ISSQN: com Sim, o portal pede quem retém e a alíquota do ISS. Célula a
    # célula, como o comércio exterior: o serviço pode fixar quem retém, a empresa a
    # alíquota, e a nota trazer só o Sim. Sem retenção, os valores do serviço e da empresa
    # são ignorados (há tomadores que retêm e outros que não) e os da nota recusados
    iss_withholding = None
    if value_of("iss_retido"):
        reason = "a nota tem retenção do ISS (iss_retido = Sim), e o portal pede a alíquota do ISS retido"
        iss_withholding = IssWithholding(
            withheld_by=value_of("iss_retido_por", required=False) or WITHHELD_BY_TAKER,
            rate=value_of("aliquota_iss_retido", True, reason),
        )
    else:
        reject_filled(notes_origins(ISS_WITHHOLDING_COLUMNS), ISS_WITHHOLDING_COLUMNS,
                      "só vale com retenção do ISS (iss_retido = Sim); apague a célula")

    work_site_origins, _ = block_origins(WORK_SITE_COLUMNS, all_levels)
    invoice = Invoice(
        issuer_cnpj=issuer_cnpj,
        competence_date=value_of("data_competencia"),
        ibs_cbs_info=value_of("info_ibs_cbs"),
        simples_regime=value_of("regime_simples"),
        taker_document=taker_document,
        service_city=service_city,
        service_state=service_state,
        service_code=value_of("codigo_tributacao_nacional"),
        municipal_code=municipal_code,
        nbs_code=value_of("codigo_nbs"),
        description=value_of("descricao_do_servico"),
        amount=value_of("valor"),
        simples_rate=value_of("aliquota_simples"),
        iss_withholding=iss_withholding,
        work_site=parse_work_site(work_site_origins),
        taker_location=location,
        foreign_taker=foreign_taker,
        service_country=service_country,
        foreign_trade=foreign_trade,
        service_name=service_name,
    )
    invoice.from_companies = from_companies or bool(invoice.work_site and invoice.work_site.from_companies)
    return invoice


def choose_service(row: tuple[Cell, ...], cells: tuple[Cell, Cell] | None, issuer_cnpj: str,
                   companies: Companies | None) -> tuple[str, str] | None:
    # Serviço da nota (coluna servico, opcional). Informado: precisa existir para o CNPJ.
    # Vazio: com um só serviço cadastrado ele é usado; com vários, a nota precisa dizer
    # qual; sem nenhum, a nota segue sem serviço. "-" = não usar serviço nenhum
    def error(message: str) -> InvoiceReadError:
        position = (f"Linha {row[0].row} ({SERVICE_KEY_COLUMN}): a coluna não está na aba {SHEET_NAME}" if cells is None
                    else f"Linha {cells[0].row}, coluna {cells[0].column_letter} ({SERVICE_KEY_COLUMN})")
        return InvoiceReadError(f"{position}: {message}")

    if is_dash(cells):
        return None
    name = "" if cells is None else read_field(*cells, SERVICE_KEY_COLUMN, parse_text, required=False)
    services = companies.services if companies is not None else None
    if name:
        if companies is None:
            raise error("a nota informa o serviço, mas não há planilha de empresas (COMPANIES_PATH no .env)")
        if services is None:
            raise error(f"a nota informa o serviço, mas {companies.path} não tem a aba {SERVICES_SHEET_NAME}")
        key = (issuer_cnpj, normalize_text(name))
        if key not in services.rows:
            known = services.names_of(issuer_cnpj)
            raise error(f'o serviço "{name}" não está na aba {SERVICES_SHEET_NAME} de {companies.path} para o CNPJ '
                        f"{issuer_cnpj} " + (f"(serviços cadastrados: {known})" if known
                                             else "(o CNPJ não tem serviços cadastrados)"))
        return key
    keys = services.by_cnpj.get(issuer_cnpj, []) if services is not None else []
    if len(keys) > 1:
        raise error(f"o CNPJ {issuer_cnpj} tem {len(keys)} serviços na aba {SERVICES_SHEET_NAME} "
                    f"({services.names_of(issuer_cnpj)}): informe qual na coluna {SERVICE_KEY_COLUMN}, ou "
                    f'"{EXPLICIT_EMPTY}" para não usar nenhum')
    return keys[0] if keys else None


def is_blank(row: tuple[Cell, ...], formula_row: tuple[Cell, ...]) -> bool:
    # Linhas vazias, comuns ao colar no Excel. Uma linha só com fórmulas sem valor salvo
    # também parece vazia na leitura de valores, por isso olha as duas leituras
    has_value = any(str(cell.value).strip() for cell in row if cell.value is not None)
    return not has_value and not any(cell.data_type == "f" for cell in formula_row)


def read_header(sheet: Worksheet, required: tuple[str, ...] = COLUMNS, template: str = TEMPLATE_PATH) -> dict[str, int]:
    # Devolve a posição de cada coluna, sem depender da ordem na planilha
    header: dict[str, int] = {}
    for index, cell in enumerate(sheet[1]):
        name = str(cell.value).strip() if cell.value is not None else ""
        if name in header:
            raise InvoiceReadError(f"Linha 1 (cabeçalho), coluna {cell.column_letter}: a coluna {name} está repetida")
        if name:
            header[name] = index
    missing = [column for column in required if column not in header]
    if missing:
        raise InvoiceReadError(f"Linha 1 (cabeçalho): faltam as colunas {', '.join(missing)} (use o modelo {template})")
    return header


def open_workbook(path: str, data_only: bool, env_var: str = "INVOICES_PATH"):
    try:
        return load_workbook(path, data_only=data_only)
    except FileNotFoundError:
        raise InvoiceReadError(f"{path}: planilha não encontrada (confira o {env_var} no .env)") from None
    except PermissionError:
        raise InvoiceReadError(f"{path}: não foi possível abrir a planilha: feche o arquivo no Excel e rode de novo") from None
    except (BadZipFile, InvalidFileException, KeyError):
        raise InvoiceReadError(f"{path}: o arquivo não é um .xlsx válido (pode ser um .csv renomeado ou uma planilha protegida por senha)") from None


def open_workbooks(path: str, env_var: str, template: str):
    # Abre o arquivo duas vezes: data_only=True traz o valor calculado das fórmulas, mas não
    # diferencia fórmula sem valor salvo de célula vazia; a leitura com as fórmulas resolve isso
    if Path(path).suffix.lower() != ".xlsx":
        raise InvoiceReadError(f"{path}: o formato {Path(path).suffix or 'sem extensão'} não é aceito; salve a planilha como .xlsx a partir do modelo {template}")
    return open_workbook(path, data_only=True, env_var=env_var), open_workbook(path, data_only=False, env_var=env_var)


def workbook_sheet(path: str, workbook, formula_workbook, sheet_name: str) -> tuple[Worksheet, Worksheet]:
    if sheet_name not in workbook.sheetnames:
        raise InvoiceReadError(f"{path}: a aba {sheet_name} não existe (abas encontradas: {', '.join(workbook.sheetnames)})")
    return workbook[sheet_name], formula_workbook[sheet_name]


def read_sheets(path: str, sheet_name: str, env_var: str, template: str) -> tuple[Worksheet, Worksheet]:
    return workbook_sheet(path, *open_workbooks(path, env_var, template), sheet_name)


def data_rows(sheet: Worksheet, formula_sheet: Worksheet):
    # Linhas com conteúdo, a partir da segunda (a primeira é o cabeçalho)
    for row, formula_row in zip(sheet.iter_rows(min_row=2), formula_sheet.iter_rows(min_row=2)):
        if not is_blank(row, formula_row):
            yield row, formula_row


def load_invoices(path: str, companies_path: str | None = None) -> list[Invoice]:
    # Com a planilha de empresas, as colunas herdáveis podem faltar na aba Notas
    companies = Companies(companies_path) if companies_path else None
    sheet, formula_sheet = read_sheets(path, SHEET_NAME, "INVOICES_PATH", TEMPLATE_PATH)
    header = read_header(sheet, PER_INVOICE_COLUMNS if companies else COLUMNS)
    invoices = []
    for row, formula_row in data_rows(sheet, formula_sheet):
        check_visible_row(sheet, row, header)
        invoices.append(parse_row(row, formula_row, header, companies))
    return invoices
