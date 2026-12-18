"""Planilha de análise dos XMLs de NFS-e já emitidas, para mapear a aba Serviços.

Lê uma pasta com os XMLs baixados do portal (normalmente
<RAZÃO SOCIAL>/<ano>/<mês>/Emitidas/*.xml e .../Eventos/*.xml, uma pasta por
empresa) e grava uma planilha com as abas:

- Notas: uma linha por NFS-e (emitidas, recebidas e outras, na coluna "direcao"),
  com os campos já no formato da planilha do RPA;
- Servicos_candidatos: as notas ativas agrupadas pelo que é do serviço, com as
  colunas da aba Serviços de empresas.xlsx (o apelido "servico" fica em branco,
  para ser decidido na análise) e as métricas de uso;
- Empresas: regime, alíquota do Simples mais recente e período, por CNPJ;
- Tomadores: recorrência de cada tomador por emissor;
- Problemas: o que não pôde ser lido ou não fecha.

Para ajudar no preenchimento de empresas.xlsx, cada serviço candidato passa pelos
parsers do invoices.py (validacao) e é comparado com a planilha de empresas atual
(COMPANIES_PATH ou --empresas: mapeamento e diferencas), e cada empresa ganha a
situação do certificado no mapa (CERTS_MAP_PATH ou --certificados).

Só lê: sem rede e sem navegador; os .pfx do mapa são abertos só para ler CNPJ e validade. O tipo de cada XML (NFS-e ou
evento) vem da raiz do próprio XML, não do nome da pasta. Os campos são lidos por
nome de tag, porque a ordem muda entre os leiautes 1.01 e 1.02.

Só o build_cards.py importa este módulo, para gerar as fichas de serviço a partir da
mesma leitura do acervo.
"""

import argparse
import re
import sys
import unicodedata
import warnings
import xml.etree.ElementTree as ElementTree
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timezone
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from certificates import CertificateError, open_certificate, read_certificate_map
from config import CERTS_MAP_PATH, COMPANIES_PATH
from countries import BRAZIL, COUNTRIES
from currencies import CURRENCIES
from danfse_pdf import (
    ISS_TAXATION, NS, SIMPLES, SIMPLES_REGIMES, SPECIAL_REGIMES, Node, decimal_or_none, format_nbs, format_phone,
    format_service_code, municipality,
)
from invoices import (
    COMPANIES_SHEET_NAME, EXPLICIT_EMPTY, LEVEL_COLUMNS, PARSERS, SERVICES_SHEET_NAME, normalize_text, parse_cnpj, parse_iss_rate,
    parse_percent, FOREIGN_TRADE_COLUMNS, ISS_WITHHELD_BY, ISS_WITHHOLDING_COLUMNS, PARTY_LINKS, PROVIDER_SUPPORT,
    WITHHELD_BY_TAKER,
    SERVICE_COUNTRY_COLUMN, SERVICE_KEY_COLUMN, SERVICE_MODES, TAKER_SUPPORT, TEMPORARY_GOODS,
    WORK_SITE_COLUMNS,
)

DEFAULT_OUTPUT_NAME = "analise-servicos.xlsx"
KNOWN_LAYOUTS = {"1.00", "1.01", "1.02"}
# Eventos que mudam a situação da nota (o XML da NFS-e não muda com eles)
EVENT_CANCELLED, EVENT_REPLACED = "101101", "105102"
ACTIVE, CANCELLED, REPLACED = "ativa", "cancelada", "substituída"
# cStat da NFS-e: todos são notas válidas; outro código vai para Problemas
NFSE_STATUSES = {"100": "Gerada", "101": "Substituição", "102": "Decisão judicial ou administrativa",
                 "103": "Avulsa", "107": "MEI"}
# Relação da nota com a empresa da pasta. O acervo traz também as notas recebidas
# (a empresa é a tomadora) e outras (ex.: intermediária): só as emitidas viram serviço
EMITTED, RECEIVED, OTHER = "emitida", "recebida", "outra"
EXPECTED_DIRECTION = {"emitidas": EMITTED, "recebidas": RECEIVED}

# Regime tributário pelo prest/regTrib/opSimpNac. O XML não separa Lucro Presumido de
# Lucro Real: os dois são só "Não Optante" do Simples
TAX_REGIMES = {"1": "Lucro Presumido ou Real", "2": "MEI", "3": "Simples Nacional"}
# O RPA emite hoje só para optantes do Simples Nacional (ME/EPP)
RPA_TAX_REGIMES = {"Simples Nacional"}
NO_SPECIAL_REGIME = "Nenhum"  # regEspTrib = 0
WITHHELD_BY_TEXT = {value: text for text, value in ISS_WITHHELD_BY.items()}

# Meses por extenso e abreviados: trocados por # na descrição normalizada, para
# "SERVIÇOS DE NOVEMBRO" e "SERVIÇOS DE DEZEMBRO" caírem no mesmo serviço
MONTHS = (
    "janeiro fevereiro marco abril maio junho julho agosto setembro outubro novembro dezembro "
    "jan fev mar abr mai jun jul ago set out nov dez"
).split()
MONTH_PATTERN = re.compile(r"\b(" + "|".join(MONTHS) + r")\b")
NUMBER_PATTERN = re.compile(r"\d+(?:[.,/\-]\d+)*")

# Colunas da aba Serviços (mesma ordem do modelo do build_templates.py, sem o tomador,
# que vem da nota), seguidas das métricas da análise
SERVICE_COLUMNS = (
    "cnpj_emissor", "razao_social", SERVICE_KEY_COLUMN, "codigo_tributacao_nacional",
    "codigo_complementar_municipal", "codigo_nbs", "descricao_do_servico", "municipio_prestacao",
    "iss_retido", *ISS_WITHHOLDING_COLUMNS, SERVICE_COUNTRY_COLUMN,
    *(column for column in FOREIGN_TRADE_COLUMNS if column != "valor_moeda_estrangeira"),
    *WORK_SITE_COLUMNS,
)
# Ajuda para decidir: conferência pelos parsers do invoices.py, comparação com a planilha
# de empresas atual (COMPANIES_PATH) e sugestões de junção, de tomador e de descrição
ADVICE_COLUMNS = (
    "validacao", "mapeamento", "servico_cadastrado", "diferencas", "sugestao_juntar", "descricao_onde",
    "tomador_fixo",
)
METRIC_COLUMNS = (
    "qtd_notas", "primeira_competencia", "ultima_competencia", "valor_min", "valor_medio", "valor_max",
    "qtd_tomadores", "qtd_descricoes", "descricoes_frequentes", "qtd_obras", "aliquotas_iss_retido",
    "desc_tributacao_nacional", "desc_nbs", "exemplos",
)
# O que identifica um serviço: só os campos fiscais da aba Serviços. Ficam de fora o
# apelido, a alíquota do ISS retido (é da empresa, RBT12), a descrição e a obra: no
# acervo real elas mudam a cada nota (nome da obra, vencimento, nº da medição) e
# separavam em dezenas de "serviços" o que era um só código
SERVICE_KEY_FIELDS = tuple(
    column for column in SERVICE_COLUMNS
    if column not in ("razao_social", SERVICE_KEY_COLUMN, "descricao_do_servico", "aliquota_iss_retido",
                      *WORK_SITE_COLUMNS)
)
FREQUENT_DESCRIPTIONS = 3
DESCRIPTION_PREVIEW = 120

NOTE_COLUMNS = (
    "situacao", "direcao", "pasta_origem", "tipo_nfse", "empresa_pasta", "arquivo", "chave_acesso", "numero_nfse", "numero_dps", "emissao",
    "data_competencia", "leiaute", "versao_aplicativo", "cnpj_emissor", "razao_social", "regime_simples",
    "regime_tributario", "opcao_simples", "regime_apuracao_sn", "regime_especial", "info_ibs_cbs", "localizacao_tomador", "documento_tomador", "nome_tomador",
    "pais_tomador", "valor", "codigo_tributacao_nacional", "desc_tributacao_nacional",
    "codigo_complementar_municipal", "desc_tributacao_municipal", "codigo_nbs", "desc_nbs",
    "descricao_do_servico", "descricao_normalizada", "municipio_prestacao", SERVICE_COUNTRY_COLUMN,
    "tributacao_issqn", "iss_retido", *ISS_WITHHOLDING_COLUMNS, "aliquota_simples",
    *FOREIGN_TRADE_COLUMNS, *WORK_SITE_COLUMNS, "substitui_chave", "evento_motivo",
)
# As primeiras são as da aba Empresas de empresas.xlsx, na mesma ordem, para copiar direto
COMPANY_TEMPLATE_COLUMNS = (
    "cnpj_emissor", "razao_social", "contato", "regime_tributario", "regime_simples", "info_ibs_cbs",
    "aliquota_simples", "aliquota_iss_retido",
)
COMPANY_COLUMNS = (
    *COMPANY_TEMPLATE_COLUMNS, "empresa_pasta", "atendida_pelo_rpa", "certificado", "certificado_validade",
    "mapeamento", "diferencas", "servicos_cadastrados_sem_notas", "aviso_aliquota",
    "opcao_simples", "regime_apuracao_sn", "regime_especial", "regimes_no_periodo",
    "aliquotas_simples_no_periodo", "aliquota_iss_retido", "qtd_notas_ativas", "qtd_canceladas",
    "qtd_substituidas", "qtd_recebidas", "qtd_outras", "qtd_servicos_candidatos", "primeira_competencia", "ultima_competencia",
)
TAKER_COLUMNS = (
    "cnpj_emissor", "razao_social", "documento_tomador", "nome_tomador", "localizacao_tomador", "qtd_notas",
    "meses", "valor_total", "codigos_servico", "mesmo_servico_sempre",
)
PROBLEM_COLUMNS = ("arquivo", "problema")

DATE_COLUMNS = {"data_competencia", "primeira_competencia", "ultima_competencia", "certificado_validade"}
MONEY_COLUMNS = {"valor", "valor_min", "valor_medio", "valor_max", "valor_total", "valor_moeda_estrangeira"}
PERCENT_COLUMNS = {"aliquota_simples", "aliquota_iss_retido"}
COLUMN_WIDTH_LIMIT = 60

# Campos comparados entre o serviço candidato e o cadastrado (o cadastrado já com o que
# herda da aba Empresas, célula a célula, como o invoices.py faz)
COMPARED_FIELDS = (
    "codigo_tributacao_nacional", "codigo_complementar_municipal", "codigo_nbs", "municipio_prestacao",
    "iss_retido", "iss_retido_por", SERVICE_COUNTRY_COLUMN,
    *(column for column in FOREIGN_TRADE_COLUMNS if column != "valor_moeda_estrangeira"),
)
FOREIGN_TRADE_REQUIRED = tuple(column for column in FOREIGN_TRADE_COLUMNS if column != "valor_moeda_estrangeira")
REQUIRED_SERVICE_FIELDS = ("codigo_tributacao_nacional", "codigo_complementar_municipal", "descricao_do_servico",
                           "iss_retido")
CERTIFICATE_WARNING_DAYS = 30
EMPRESAS_TAB = "(aba Empresas)"  # serviço de planilha antiga, sem a aba Serviços
# Cabeçalho da planilha de empresas. Sem as colunas-chave a comparação não funciona (o
# script para); sem as comparadas, todo serviço sairia "diverge" ou "novo" sem motivo
# aparente (o script avisa). Coluna fora das conhecidas é avisada: pode ser um nome trocado
REGISTRY_KEY_COLUMNS = {COMPANIES_SHEET_NAME: ("cnpj_emissor",),
                        SERVICES_SHEET_NAME: ("cnpj_emissor", SERVICE_KEY_COLUMN)}
REGISTRY_EXPECTED_COLUMNS = ("codigo_tributacao_nacional", "codigo_complementar_municipal", "codigo_nbs",
                             "municipio_prestacao", "iss_retido", "aliquota_simples", "regime_simples")
REGISTRY_KNOWN_COLUMNS = {"cnpj_emissor", SERVICE_KEY_COLUMN, "razao_social", "contato", "regime_tributario",
                          *LEVEL_COLUMNS}


def normalize_description(text: str) -> str:
    # Maiúsculas, sem acento e com números, datas e meses trocados por #: o que muda
    # de uma nota para outra (mês de referência, contrato, paciente) não separa serviços
    without_accents = "".join(
        c for c in unicodedata.normalize("NFKD", text) if not unicodedata.combining(c)
    ).casefold()
    text = NUMBER_PATTERN.sub("#", without_accents)
    text = MONTH_PATTERN.sub("#", text)
    text = re.sub(r"#(\s*[/\-.]?\s*#)+", "#", text)
    return " ".join(text.split()).upper()


def option_text(options: dict[str, str], code: str) -> str:
    # Inverte uma lista do invoices.py (texto -> value). O XML pode trazer o código
    # com zero à esquerda ("01"); sem correspondência, fica o código cru com "?"
    if not code:
        return ""
    by_value = {value.lstrip("0") or "0": text for text, value in options.items()}
    return by_value.get(code.lstrip("0") or "0", f"{code} (?)")


# Códigos do Banco Central já vistos no tpMoeda (portal 1.8.0.0). Aparecem também em
# notas do leiaute 1.01, por isso são conferidos antes do número ISO 4217
CENTRAL_BANK_CURRENCIES = {"220": "USD"}


def currency_text(code: str, layout: str) -> str:
    # Antes do portal 1.8.0.0: número ISO 4217. Depois: código do Banco Central, sem
    # tabela completa aqui (o 840 do BC é a rupia de Maurício, não o dólar)
    if not code:
        return ""
    if code in CENTRAL_BANK_CURRENCIES:
        return CENTRAL_BANK_CURRENCIES[code]
    if layout != "1.02":
        for symbol, (number, _name) in CURRENCIES.items():
            if number == code.zfill(3):
                return symbol
    return f"{code} (código BC?)" if layout == "1.02" else f"{code} (?)"


def country_text(code: str) -> str:
    return COUNTRIES.get(code, code) if code else ""


def iso_date(value: str) -> date | None:
    try:
        return date.fromisoformat(value[:10]) if value else None
    except ValueError:
        return None


@dataclass
class Note:
    path: Path
    company_folder: str
    fields: dict[str, object]
    events: list[str] = field(default_factory=list)

    def __getitem__(self, name: str) -> object:
        return self.fields.get(name, "")

    @property
    def key(self) -> str:
        return str(self.fields["chave_acesso"])


def read_note(inf: Node, layout: str, path: Path, company_folder: str) -> Note:
    dps = inf.node("DPS/infDPS")
    service = dps.node("serv")
    taker = dps.node("toma")
    tax = dps.node("valores/trib")

    service_code = service.text("cServ/cTribNac")
    municipal_code = service.text("cServ/cTribMun")
    formatted_code = format_service_code(service_code) if service_code else ""
    city, state = municipality(service.text("locPrest/cLocPrestacao"))
    withholding = tax.text("tribMun/tpRetISSQN")
    withheld = withholding in ISS_WITHHELD_BY.values()
    foreign_taker = taker.node("end/endExt")
    taker_document = taker.text("CNPJ") or taker.text("CPF") or taker.text("NIF")
    if not taker:
        taker_location = "Não informado"
    elif foreign_taker or taker.text("NIF") or taker.text("cNaoNIF"):
        taker_location = "Exterior"
    else:
        taker_location = "Brasil"
    trade = service.node("comExt")
    work = service.node("obra")
    work_address = work.node("end")
    description = service.text("cServ/xDescServ")

    fields = {
        "chave_acesso": (inf.element.get("Id") or "").removeprefix("NFS"),
        "numero_nfse": inf.text("nNFSe"),
        "numero_dps": dps.text("nDPS"),
        "emissao": inf.text("dhProc")[:19].replace("T", " "),
        "data_competencia": iso_date(dps.text("dCompet")),
        "leiaute": layout,
        "versao_aplicativo": inf.text("verAplic"),
        "cstat": inf.text("cStat"),
        "tipo_nfse": NFSE_STATUSES.get(inf.text("cStat"), inf.text("cStat")),
        "pasta_origem": path.parent.name,
        "cnpj_emissor": dps.text("prest/CNPJ") or inf.text("emit/CNPJ") or dps.text("prest/CPF"),
        "razao_social": inf.text("emit/xNome"),
        # Só o leiaute 1.01 traz; às vezes é o contato da contabilidade, não o da empresa
        "contato": " | ".join(part for part in (format_phone(inf.text("emit/fone") or dps.text("prest/fone")),
                                                 inf.text("emit/email") or dps.text("prest/email")) if part),
        # regApTribSN é o código que a coluna regime_simples da planilha do RPA usa
        "regime_simples": dps.text("prest/regTrib/regApTribSN"),
        "regime_tributario": TAX_REGIMES.get(dps.text("prest/regTrib/opSimpNac"), dps.text("prest/regTrib/opSimpNac")),
        "opcao_simples": SIMPLES.get(dps.text("prest/regTrib/opSimpNac"), dps.text("prest/regTrib/opSimpNac")),
        "regime_apuracao_sn": SIMPLES_REGIMES.get(dps.text("prest/regTrib/regApTribSN"),
                                                  dps.text("prest/regTrib/regApTribSN")),
        "regime_especial": NO_SPECIAL_REGIME if dps.text("prest/regTrib/regEspTrib") in ("", "0")
        else SPECIAL_REGIMES.get(dps.text("prest/regTrib/regEspTrib"), dps.text("prest/regTrib/regEspTrib")),
        "info_ibs_cbs": "Sim" if dps.node("IBSCBS") else "Não",
        "localizacao_tomador": taker_location,
        "documento_tomador": taker_document,
        "nome_tomador": taker.text("xNome"),
        "pais_tomador": country_text(foreign_taker.text("cPais")),
        "valor": decimal_or_none(dps.text("valores/vServPrest/vServ")),
        "codigo_tributacao_nacional": formatted_code,
        "desc_tributacao_nacional": inf.text("xTribNac"),
        "codigo_complementar_municipal": f"{formatted_code}.{municipal_code}" if municipal_code else "-",
        "desc_tributacao_municipal": inf.text("xTribMun"),
        "codigo_nbs": format_nbs(service.text("cServ/cNBS")) if service.text("cServ/cNBS") else "",
        "desc_nbs": inf.text("xNBS"),
        "descricao_do_servico": description,
        "descricao_normalizada": normalize_description(description),
        "municipio_prestacao": f"{city}/{state}" if state else city,
        SERVICE_COUNTRY_COLUMN: country_text(service.text("locPrest/cPaisPrestacao")),
        "tributacao_issqn": ISS_TAXATION.get(tax.text("tribMun/tribISSQN"), tax.text("tribMun/tribISSQN")),
        "iss_retido": "Sim" if withheld else "Não",
        "iss_retido_por": WITHHELD_BY_TEXT.get(withholding, "") if withheld else "",
        "aliquota_iss_retido": (decimal_or_none(tax.text("tribMun/pAliq"))
                                or decimal_or_none(inf.text("valores/pAliqAplic"))) if withheld else None,
        "aliquota_simples": decimal_or_none(tax.text("totTrib/pTotTribSN")),
        "modo_prestacao": option_text(SERVICE_MODES, trade.text("mdPrestacao")),
        "vinculo_partes": option_text(PARTY_LINKS, trade.text("vincPrest")),
        "moeda": currency_text(trade.text("tpMoeda"), layout),
        "valor_moeda_estrangeira": decimal_or_none(trade.text("vServMoeda") or trade.text("vFatura")),
        "mecanismo_apoio_prestador": option_text(PROVIDER_SUPPORT, trade.text("mecAFComexP")),
        "mecanismo_apoio_tomador": option_text(TAKER_SUPPORT, trade.text("mecAFComexT")),
        "movimentacao_temp_bens": option_text(TEMPORARY_GOODS, trade.text("movTempBens")),
        "compartilhar_mdic": {"0": "Não", "1": "Sim"}.get(trade.text("mdic"), trade.text("mdic")),
        "obra_cep": work_address.text("CEP"),
        "obra_numero": work_address.text("nro"),
        "obra_complemento": work_address.text("xCpl"),
        "obra_bairro": work_address.text("xBairro"),
        "obra_logradouro": work_address.text("xLgr"),
        "obra_inscricao_imobiliaria": work.text("inscImobFisc"),
        "substitui_chave": dps.text("subst/chSubstda"),
    }
    return Note(path, company_folder, fields)


def read_event(root: ElementTree.Element) -> tuple[str, str, str]:
    # (chave da nota, tipo do evento, motivo). O tipo é o nome do grupo eXXXXXX
    request = Node(root).node("infEvento/pedRegEvento/infPedReg")
    if not request:
        raise ValueError("evento sem infPedReg")
    for child in request.element:
        tag = child.tag.removeprefix(NS)
        if re.fullmatch(r"e\d{6}", tag):
            detail = Node(child)
            reason = detail.text("xMotivo") or detail.text("xDesc")
            return request.text("chNFSe"), tag[1:], reason
    raise ValueError("evento sem o grupo do tipo (eXXXXXX)")


def company_folder_of(path: Path, root: Path) -> str:
    # A pasta logo abaixo da raiz é a da empresa. Se a raiz já é a pasta de uma empresa
    # (o primeiro nível é o ano), vale o nome da raiz
    parts = path.relative_to(root).parts
    if len(parts) < 2 or re.fullmatch(r"\d{4}", parts[0]):
        return root.name
    return parts[0]


def scan(root: Path) -> tuple[list[Note], dict[str, list[tuple[str, str]]], list[tuple[str, str]]]:
    notes: list[Note] = []
    events: dict[str, list[tuple[str, str]]] = defaultdict(list)
    problems: list[tuple[str, str]] = []
    for path in sorted(root.rglob("*.xml")):
        relative = str(path.relative_to(root))
        try:
            xml_root = ElementTree.parse(path).getroot()
        except (ElementTree.ParseError, OSError) as error:
            problems.append((relative, f"XML não abre: {error}"))
            continue
        tag = xml_root.tag.removeprefix(NS)
        try:
            if tag == "NFSe":
                inf = Node(xml_root.find(f"{NS}infNFSe"))
                if not inf:
                    raise ValueError("NFS-e sem infNFSe")
                notes.append(read_note(inf, xml_root.get("versao") or "", path, company_folder_of(path, root)))
            elif tag == "evento":
                key, kind, reason = read_event(xml_root)
                events[key].append((kind, reason))
            else:
                problems.append((relative, f"XML não é NFS-e nem evento (raiz {tag})"))
        except ValueError as error:
            problems.append((relative, str(error)))
    return notes, events, problems


def apply_events(notes: list[Note], events: dict[str, list[tuple[str, str]]], root: Path,
                 problems: list[tuple[str, str]]):
    known = {note.key for note in notes}
    for note in notes:
        kinds = [kind for kind, _ in events.get(note.key, [])]
        if EVENT_CANCELLED in kinds:
            note.fields["situacao"] = CANCELLED
        elif EVENT_REPLACED in kinds:
            note.fields["situacao"] = REPLACED
        else:
            note.fields["situacao"] = ACTIVE
        note.fields["evento_motivo"] = " | ".join(reason for _, reason in events.get(note.key, []) if reason)
        note.fields["empresa_pasta"] = note.company_folder
        note.fields["arquivo"] = str(note.path.relative_to(root))
    for key, kinds in events.items():
        if key not in known:
            problems.append(("", f"evento {', '.join(kind for kind, _ in kinds)} da chave {key}, "
                                 "cuja NFS-e não está na pasta"))


def company_cnpjs(notes: list[Note]) -> dict[str, str]:
    # O CNPJ da empresa de cada pasta: o prestador mais comum das notas da subpasta
    # Emitidas; sem ela, o tomador mais comum de Recebidas; por último, o prestador
    # mais comum de qualquer nota da pasta
    emitters: dict[str, Counter] = defaultdict(Counter)
    takers: dict[str, Counter] = defaultdict(Counter)
    anyone: dict[str, Counter] = defaultdict(Counter)
    for note in notes:
        origin = note["pasta_origem"].casefold()
        if origin == "emitidas":
            emitters[note.company_folder][note["cnpj_emissor"]] += 1
        elif origin == "recebidas" and note["documento_tomador"]:
            takers[note.company_folder][note["documento_tomador"]] += 1
        anyone[note.company_folder][note["cnpj_emissor"]] += 1
    return {
        folder: (emitters[folder] or takers[folder] or counter).most_common(1)[0][0]
        for folder, counter in anyone.items()
    }


def classify(notes: list[Note], cnpjs: dict[str, str], problems: list[tuple[str, str]]):
    for note in notes:
        company = cnpjs[note.company_folder]
        if note["cnpj_emissor"] == company:
            direction = EMITTED
        elif note["documento_tomador"] == company:
            direction = RECEIVED
        else:
            direction = OTHER
        note.fields["direcao"] = direction
        expected = EXPECTED_DIRECTION.get(note["pasta_origem"].casefold())
        if expected and expected != direction:
            problems.append((note["arquivo"], f"nota {direction} na pasta {note['pasta_origem']} "
                                              f"(empresa da pasta: {company}; prestador {note['cnpj_emissor']}, "
                                              f"tomador {note['documento_tomador'] or '-'})"))


def check_notes(notes: list[Note], problems: list[tuple[str, str]]):
    by_key: dict[str, list[Note]] = defaultdict(list)
    for note in notes:
        by_key[note.key].append(note)
        if note["cstat"] not in NFSE_STATUSES:
            problems.append((note["arquivo"], f"cStat desconhecido: {note['cstat']!r}"))
        if note["leiaute"] not in KNOWN_LAYOUTS:
            problems.append((note["arquivo"], f"leiaute desconhecido: {note['leiaute']!r}"))
        if not note["descricao_do_servico"] or not note["codigo_tributacao_nacional"]:
            problems.append((note["arquivo"], "nota sem descrição ou sem código de tributação"))
    for key, same in by_key.items():
        if len(same) > 1:
            problems.append((", ".join(note["arquivo"] for note in same), f"chave {key} repetida"))


def average(values: list[Decimal]) -> Decimal | None:
    return (sum(values) / len(values)).quantize(Decimal("0.01")) if values else None


def build_services(active: list[Note]) -> list[dict[str, object]]:
    groups: dict[tuple, list[Note]] = defaultdict(list)
    for note in active:
        groups[(note["cnpj_emissor"], *(note[name] for name in SERVICE_KEY_FIELDS))].append(note)
    rows = []
    for group in groups.values():
        group.sort(key=lambda note: (note["data_competencia"] or date.min, note["numero_nfse"]))
        latest = group[-1]
        values = [note["valor"] for note in group if note["valor"] is not None]
        descriptions = Counter(note["descricao_normalizada"] for note in group)
        originals = {note["descricao_normalizada"]: note["descricao_do_servico"] for note in group}
        work_sites = {tuple(note[column] for column in WORK_SITE_COLUMNS) for note in group}
        work_sites.discard(("",) * len(WORK_SITE_COLUMNS))
        rates = sorted({note["aliquota_iss_retido"] for note in group if note["aliquota_iss_retido"] is not None})
        row = {column: latest[column] for column in SERVICE_COLUMNS}
        row[SERVICE_KEY_COLUMN] = ""
        # A descrição sugerida é a original mais recente do texto mais frequente
        row["descricao_do_servico"] = originals[descriptions.most_common(1)[0][0]]
        # A obra só vai para o serviço quando todas as notas têm a mesma
        same_site = len(work_sites) == 1 and all(
            any(note[column] for column in WORK_SITE_COLUMNS) for note in group)
        for column in WORK_SITE_COLUMNS:
            row[column] = latest[column] if same_site else ""
        row["aliquota_iss_retido"] = latest["aliquota_iss_retido"]
        row.update({
            "qtd_notas": len(group),
            "primeira_competencia": group[0]["data_competencia"],
            "ultima_competencia": latest["data_competencia"],
            "valor_min": min(values, default=None),
            "valor_medio": average(values),
            "valor_max": max(values, default=None),
            "qtd_tomadores": len({note["documento_tomador"] or note["nome_tomador"] for note in group}),
            "qtd_descricoes": len(descriptions),
            "descricoes_frequentes": " || ".join(
                f"[{count}x] {text[:DESCRIPTION_PREVIEW]}" for text, count in descriptions.most_common(FREQUENT_DESCRIPTIONS)),
            "qtd_obras": len(work_sites),
            "aliquotas_iss_retido": ", ".join(f"{rate}" for rate in rates),
            "desc_tributacao_nacional": latest["desc_tributacao_nacional"],
            "desc_nbs": latest["desc_nbs"],
            "exemplos": ", ".join(note["numero_nfse"] for note in group[-5:]),
        })
        # Um tomador só em várias notas: candidato a ir para o serviço (a aba Serviços
        # aceita o tomador), para a nota não precisar repeti-lo
        takers = {(note["documento_tomador"], note["nome_tomador"]) for note in group}
        if len(group) > 1 and len(takers) == 1:
            document, name = next(iter(takers))
            row["tomador_fixo"] = f"{document or '-'} - {name}"
        # As notas do grupo, para o build_cards.py saber o serviço de cada nota. Chave
        # interna: o write_sheet escreve só as colunas pedidas
        row["_notas"] = group
        rows.append(row)
    rows.sort(key=lambda row: (row["razao_social"], -row["qtd_notas"]))
    return rows


def build_companies(notes: list[Note], cnpjs: dict[str, str],
                    services: list[dict[str, object]]) -> list[dict[str, object]]:
    # Uma linha por pasta de empresa, inclusive as que só têm notas recebidas
    by_folder: dict[str, list[Note]] = defaultdict(list)
    for note in notes:
        by_folder[note.company_folder].append(note)
    service_count = Counter(row["cnpj_emissor"] for row in services)
    rows = []
    for folder, all_notes in by_folder.items():
        cnpj = cnpjs[folder]
        group = [note for note in all_notes if note["direcao"] == EMITTED]
        counts = Counter(note["direcao"] for note in all_notes)
        if not group:
            rows.append({"empresa_pasta": folder, "cnpj_emissor": cnpj, "razao_social": "(sem notas emitidas)",
                         "qtd_notas_ativas": 0, "qtd_recebidas": counts[RECEIVED], "qtd_outras": counts[OTHER]})
            continue
        active = sorted((note for note in group if note["situacao"] == ACTIVE),
                        key=lambda note: (note["data_competencia"] or date.min, note["numero_nfse"]))
        reference = active or group
        latest = reference[-1]
        simples_rates = []
        for note in reference:
            rate = note["aliquota_simples"]
            if rate is not None and (not simples_rates or simples_rates[-1][1] != rate):
                simples_rates.append((note["data_competencia"], rate))
        # Mudanças de regime no período (ex.: saiu do Simples), na ordem das competências
        regimes = []
        for note in reference:
            regime = " / ".join(part for part in (note["regime_tributario"], note["regime_simples"] and
                                                  f"apuração {note['regime_simples']}",
                                                  note["regime_especial"] != NO_SPECIAL_REGIME
                                                  and note["regime_especial"]) if part)
            if not regimes or regimes[-1][1] != regime:
                regimes.append((note["data_competencia"], regime))
        withheld = [note for note in reference if note["aliquota_iss_retido"] is not None]
        dates = [note["data_competencia"] for note in reference if note["data_competencia"]]
        contacts = [note["contato"] for note in reference if note["contato"]]
        rows.append({
            "cnpj_emissor": cnpj,
            "razao_social": latest["razao_social"],
            "contato": contacts[-1] if contacts else "",
            "info_ibs_cbs": latest["info_ibs_cbs"],
            "aviso_aliquota": rate_warning(latest),
            "empresa_pasta": folder,
            "regime_tributario": latest["regime_tributario"],
            "atendida_pelo_rpa": "Sim" if latest["regime_tributario"] in RPA_TAX_REGIMES else "Não",
            "opcao_simples": latest["opcao_simples"],
            "regime_simples": latest["regime_simples"],
            "regime_apuracao_sn": latest["regime_apuracao_sn"],
            "regime_especial": latest["regime_especial"],
            "regimes_no_periodo": " → ".join(
                f"{regime} ({competence:%m/%Y})" if competence else regime for competence, regime in regimes),
            "aliquota_simples": latest["aliquota_simples"],
            "aliquotas_simples_no_periodo": " → ".join(
                f"{rate} ({competence:%m/%Y})" if competence else f"{rate}" for competence, rate in simples_rates),
            "aliquota_iss_retido": withheld[-1]["aliquota_iss_retido"] if withheld else None,
            "qtd_notas_ativas": len(active),
            "qtd_canceladas": sum(note["situacao"] == CANCELLED for note in group),
            "qtd_substituidas": sum(note["situacao"] == REPLACED for note in group),
            "qtd_recebidas": counts[RECEIVED],
            "qtd_outras": counts[OTHER],
            "qtd_servicos_candidatos": service_count[cnpj],
            "primeira_competencia": min(dates, default=None),
            "ultima_competencia": max(dates, default=None),
        })
    rows.sort(key=lambda row: row["empresa_pasta"])
    return rows


def rate_warning(latest: Note) -> str:
    # A alíquota do Simples muda todo mês (RBT12): a de uma nota de antes do mês passado
    # provavelmente não vale mais
    competence, rate = latest["data_competencia"], latest["aliquota_simples"]
    if rate is None or competence is None:
        return ""
    today = date.today()
    previous_month = date(today.year - (today.month == 1), (today.month - 2) % 12 + 1, 1)
    if competence < previous_month:
        return f"última nota de {competence:%m/%Y}: confira a alíquota do mês (RBT12)"
    return ""


def build_takers(active: list[Note]) -> list[dict[str, object]]:
    groups: dict[tuple[str, str], list[Note]] = defaultdict(list)
    for note in active:
        groups[(note["cnpj_emissor"], note["documento_tomador"] or note["nome_tomador"])].append(note)
    rows = []
    for (cnpj, _), group in groups.items():
        latest = group[-1]
        months = sorted({note["data_competencia"].strftime("%Y-%m") for note in group if note["data_competencia"]})
        codes = sorted({note["codigo_complementar_municipal"] for note in group})
        services = {tuple(note[name] for name in SERVICE_KEY_FIELDS) for note in group}
        rows.append({
            "cnpj_emissor": cnpj,
            "razao_social": latest["razao_social"],
            "documento_tomador": latest["documento_tomador"],
            "nome_tomador": latest["nome_tomador"],
            "localizacao_tomador": latest["localizacao_tomador"],
            "qtd_notas": len(group),
            "meses": ", ".join(months),
            "valor_total": sum((note["valor"] for note in group if note["valor"] is not None), Decimal("0")),
            "codigos_servico": ", ".join(codes),
            "mesmo_servico_sempre": "Sim" if len(services) == 1 else "Não",
        })
    rows.sort(key=lambda row: (row["razao_social"], -row["qtd_notas"]))
    return rows


# ---------------------------------------------------------------- ajuda para o preenchimento


def is_blank(value: object) -> bool:
    return value is None or (isinstance(value, str) and value.strip() in ("", EXPLICIT_EMPTY))


def comparable(column: str, value: object) -> object:
    # Valor normalizado pelos mesmos parsers do invoices.py, para "170601" = "17.06.01",
    # "nao" = "Não" e "US" = "Estados Unidos". Valor que o parser recusa fica como texto
    # normalizado: a diferença aparece, e o erro sai na coluna validacao
    if is_blank(value):
        return ""
    if column in ("aliquota_simples", "aliquota_iss_retido"):
        try:
            number = parse_percent(value) if isinstance(value, str) else Decimal(str(value))
        except (ValueError, ArithmeticError):
            return normalize_text(str(value))
        # Célula com formato de % guarda a fração (0,0839)
        return (number * 100 if number < 1 else number).quantize(Decimal("0.01"))
    if column == "regime_simples" and isinstance(value, float) and value.is_integer():
        value = int(value)
    parser = PARSERS.get(column)
    try:
        parsed = parser(value) if parser else value
    except (ValueError, TypeError):
        parsed = value
    if isinstance(parsed, bool):
        return "sim" if parsed else "nao"
    if isinstance(parsed, tuple):  # município: (cidade, UF)
        parsed = "/".join(parsed)
    if column == SERVICE_COUNTRY_COLUMN and parsed == BRAZIL:
        return ""  # Brasil é o padrão: vazio e "Brasil" são a mesma coisa
    return normalize_text(str(parsed))


def code_key(row: dict[str, object]) -> str:
    # O serviço é reconhecido pelo código municipal ou, sem ele, pelo nacional
    return (comparable("codigo_complementar_municipal", row.get("codigo_complementar_municipal"))
            or comparable("codigo_tributacao_nacional", row.get("codigo_tributacao_nacional")))


def cnpj_key(value: object) -> str:
    try:
        return parse_cnpj(value)
    except (ValueError, TypeError):
        return re.sub(r"\W", "", str(value or "")).upper()


@dataclass
class Registry:
    # A planilha de empresas atual, lida sem a validação do invoices.py: uma linha com
    # erro não pode impedir a comparação (o erro aparece em diferencas). O cabeçalho é
    # conferido (check_header): ele é o que liga a planilha ao script
    path: Path
    companies: dict[str, dict[str, object]]
    services: dict[str, list[dict[str, object]]]  # serviço já completado pela empresa
    notices: list[str] = field(default_factory=list)

    @classmethod
    def read(cls, path: Path) -> "Registry":
        workbook = load_workbook(path, read_only=True, data_only=True)
        if COMPANIES_SHEET_NAME not in workbook.sheetnames:
            raise ValueError(f"{path}: a aba {COMPANIES_SHEET_NAME} não existe (abas: {', '.join(workbook.sheetnames)})")
        headers: dict[str, list[str]] = {}

        def rows(name: str) -> list[dict[str, object]]:
            if name not in workbook.sheetnames:
                return []
            values = workbook[name].iter_rows(values_only=True)
            header = [str(cell).strip() if cell else "" for cell in next(values, ())]
            headers[name] = header
            missing = [column for column in REGISTRY_KEY_COLUMNS[name] if column not in header]
            if missing:
                raise ValueError(f"{path} (aba {name}): faltam as colunas {', '.join(missing)} no cabeçalho; "
                                 f"sem elas não dá para comparar (foram renomeadas?)")
            return [dict(zip(header, row)) for row in values
                    if any(not is_blank(cell) for cell in row) and not is_blank(dict(zip(header, row)).get("cnpj_emissor"))]

        companies = {cnpj_key(row["cnpj_emissor"]): row for row in rows(COMPANIES_SHEET_NAME)}
        services: dict[str, list[dict[str, object]]] = defaultdict(list)
        for row in rows(SERVICES_SHEET_NAME):
            cnpj = cnpj_key(row["cnpj_emissor"])
            company = companies.get(cnpj, {})
            merged = {column: row.get(column) if not is_blank(row.get(column)) else company.get(column)
                      for column in (*COMPARED_FIELDS, "aliquota_iss_retido", "descricao_do_servico")}
            merged[SERVICE_KEY_COLUMN] = row.get(SERVICE_KEY_COLUMN) or ""
            services[cnpj].append(merged)
        # Planilha antiga, sem a aba Serviços: o serviço mora na própria linha da empresa
        for cnpj, company in companies.items():
            if not services.get(cnpj) and not is_blank(company.get("codigo_tributacao_nacional")):
                services[cnpj].append({**company, SERVICE_KEY_COLUMN: EMPRESAS_TAB})
        workbook.close()
        return cls(path, companies, services, check_header(headers))


def check_header(headers: dict[str, list[str]]) -> list[str]:
    # Avisos sobre o cabeçalho que não impedem a comparação, mas mudam o resultado
    notices = []
    present = {column for header in headers.values() for column in header}
    missing = [column for column in REGISTRY_EXPECTED_COLUMNS if column not in present]
    if missing:
        notices.append(f"faltam as colunas {', '.join(missing)} nas abas {' e '.join(headers)}: na comparação elas "
                       f"contam como vazias no cadastro (foram renomeadas?)")
    for name, header in headers.items():
        unknown = [column for column in header if column and column not in REGISTRY_KNOWN_COLUMNS]
        if unknown:
            notices.append(f"aba {name}: colunas que o RPA não lê, ignoradas: {', '.join(unknown)} "
                           f"(se for um nome trocado, o RPA também não vai ler a coluna)")
    return notices


def differences(candidate: dict[str, object], registered: dict[str, object]) -> list[str]:
    result = []
    foreign = comparable(SERVICE_COUNTRY_COLUMN, candidate.get(SERVICE_COUNTRY_COLUMN))
    for column in COMPARED_FIELDS:
        if column in FOREIGN_TRADE_REQUIRED and not foreign:
            continue  # comércio exterior só conta com prestação no exterior
        if column == "iss_retido_por" and comparable("iss_retido", candidate.get("iss_retido")) != "sim":
            continue
        if column == "codigo_nbs" and not candidate.get(column):
            continue  # notas antigas, de quando o NBS não era exigido: não é divergência
        mine, theirs = comparable(column, candidate.get(column)), comparable(column, registered.get(column))
        if column == "iss_retido_por" and not theirs:
            theirs = WITHHELD_BY_TAKER  # vazio vale Tomador, como no invoices.py
        if mine != theirs:
            result.append(f"{column}: cadastro {registered.get(column) if not is_blank(registered.get(column)) else '(vazio)'}"
                          f" ≠ notas {candidate.get(column) or '(vazio)'}")
    return result


def compare_service(row: dict[str, object], registry: Registry | None):
    if registry is None:
        return
    cnpj = row["cnpj_emissor"]
    if cnpj not in registry.companies and cnpj not in registry.services:
        row["mapeamento"] = "empresa nova"
        return
    same_code = [service for service in registry.services.get(cnpj, []) if code_key(service) == code_key(row)]
    # O mesmo código prestado em outro país (ex.: exportação) é outro serviço, e não uma
    # divergência do serviço nacional
    country = comparable(SERVICE_COUNTRY_COLUMN, row.get(SERVICE_COUNTRY_COLUMN))
    matches = [service for service in same_code
               if comparable(SERVICE_COUNTRY_COLUMN, service.get(SERVICE_COUNTRY_COLUMN)) == country]
    if not matches:
        row["mapeamento"] = "serviço novo"
        if same_code:
            row["diferencas"] = (f"mesmo código do serviço {same_code[0][SERVICE_KEY_COLUMN]}, "
                                 f"mas com prestação em outro país")
        return
    best = min(matches, key=lambda service: len(differences(row, service)))
    found = differences(row, best)
    row["servico_cadastrado"] = best[SERVICE_KEY_COLUMN]
    row["mapeamento"] = "diverge" if found else "cadastrado"
    row["diferencas"] = "; ".join(found)


def compare_company(row: dict[str, object], candidates: list[dict[str, object]], registry: Registry | None):
    if registry is None or not row.get("cnpj_emissor"):
        return
    cnpj = row["cnpj_emissor"]
    registered = registry.companies.get(cnpj)
    if registered is None:
        row["mapeamento"] = "nova"
    else:
        found = []
        for column in ("regime_simples", "aliquota_simples", "info_ibs_cbs"):
            mine, theirs = comparable(column, row.get(column)), comparable(column, registered.get(column))
            if mine and mine != theirs:
                found.append(f"{column}: cadastro {registered.get(column) if not is_blank(registered.get(column)) else '(vazio)'}"
                             f" ≠ notas {row.get(column)}")
        row["mapeamento"] = "diverge" if found else "cadastrada"
        row["diferencas"] = "; ".join(found)
    used = {code_key(candidate) for candidate in candidates if candidate["cnpj_emissor"] == cnpj}
    unused = [str(service[SERVICE_KEY_COLUMN]) for service in registry.services.get(cnpj, [])
              if code_key(service) not in used]
    row["servicos_cadastrados_sem_notas"] = ", ".join(unused)


def validate_service(row: dict[str, object]) -> str:
    # Passa a linha pelos parsers do invoices.py, como se ela já estivesse na aba Serviços
    errors = []
    foreign = comparable(SERVICE_COUNTRY_COLUMN, row.get(SERVICE_COUNTRY_COLUMN))
    required = (*REQUIRED_SERVICE_FIELDS, *(FOREIGN_TRADE_REQUIRED if foreign else ("municipio_prestacao",)))
    for column in SERVICE_COLUMNS:
        value = row.get(column)
        if value in (None, ""):
            if column in required:
                errors.append(f"{column}: vazio")
            continue
        if value == EXPLICIT_EMPTY:
            continue  # "-" vale no código municipal e nas colunas opcionais
        try:
            if column == "aliquota_iss_retido":
                parse_iss_rate(str(value).replace(".", ","))
            elif column in PARSERS:
                PARSERS[column](value)
        except ValueError as error:
            errors.append(f"{column}: {error}")
    return "ok" if not errors else "; ".join(errors)


def advise_services(rows: list[dict[str, object]]):
    # Sugestões que dependem dos outros candidatos da empresa e das notas do grupo
    by_code: dict[tuple[str, str], list[dict[str, object]]] = defaultdict(list)
    for row in rows:
        by_code[(row["cnpj_emissor"], code_key(row))].append(row)
    for row in rows:
        siblings = [other for other in by_code[(row["cnpj_emissor"], code_key(row))] if other is not row]
        with_nbs = [other for other in siblings if other["codigo_nbs"]]
        if siblings and not row["codigo_nbs"] and with_nbs:
            best = max(with_nbs, key=lambda other: other["qtd_notas"])
            row["sugestao_juntar"] = (f"notas sem NBS: junte com o candidato de NBS {best['codigo_nbs']} "
                                      f"({best['qtd_notas']} notas)")
        elif siblings:
            fields = sorted({column for other in siblings for column in SERVICE_KEY_FIELDS
                             if other[column] != row[column]})
            row["sugestao_juntar"] = f"mesmo código em {len(siblings) + 1} candidatos; muda: {', '.join(fields)}"
        if row["qtd_descricoes"] > 1:
            row["descricao_onde"] = f"na nota (o texto muda: {row['qtd_descricoes']} variações)"
        else:
            row["descricao_onde"] = "no serviço (texto fixo)" if row["qtd_notas"] > 1 else "no serviço (1 nota só)"


def certificate_status(cnpjs: list[str], map_path: Path) -> dict[str, tuple[str, date | None]]:
    # Situação do certificado de cada empresa no mapa (abre o .pfx, como o
    # check_certificates.py): sem certificado válido o RPA não emite
    try:
        entries, errors = read_certificate_map(map_path)
    except CertificateError as error:
        return {cnpj: (str(error), None) for cnpj in cnpjs}
    now = datetime.now(timezone.utc)
    result = {}
    for cnpj in cnpjs:
        if cnpj not in entries:
            error = next((message for message in errors if cnpj_key(message.split(":", 1)[0]) == cnpj), "")
            result[cnpj] = (f"erro no mapa: {error.split(':', 1)[1].strip()}" if error else "não cadastrado", None)
            continue
        path, passphrase = entries[cnpj]
        try:
            certificate = open_certificate(path, passphrase)
        except ValueError as error:
            result[cnpj] = (f"não abre: {error}", None)
            continue
        days = (certificate.not_after - now).days
        if certificate.cnpj != cnpj:
            status = f"o certificado é do CNPJ {certificate.cnpj}"
        elif days < 0:
            status = "vencido"
        elif days < CERTIFICATE_WARNING_DAYS:
            status = f"vence em {days} dias"
        else:
            status = "ok"
        result[cnpj] = (status, certificate.not_after.date())
    return result


def write_sheet(workbook: Workbook, title: str, columns: tuple[str, ...], rows: list[dict[str, object]]):
    sheet = workbook.create_sheet(title)
    sheet.append(list(columns))
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for row in rows:
        sheet.append([row.get(column) if row.get(column) is not None else "" for column in columns])
    for index, column in enumerate(columns, start=1):
        letter = get_column_letter(index)
        if column in DATE_COLUMNS:
            number_format = "DD/MM/YYYY"
        elif column in MONEY_COLUMNS:
            number_format = "#,##0.00"
        elif column in PERCENT_COLUMNS:
            number_format = "0.00"
        else:
            # Texto: preserva os zeros à esquerda de CPF/CNPJ/CEP e impede o Excel de
            # converter "04.12.01" em data
            number_format = "@"
        width = len(column)
        for (cell,) in sheet.iter_rows(min_row=1, min_col=index, max_col=index):
            if cell.row > 1:
                cell.number_format = number_format
            width = max(width, len(str(cell.value or "")))
        sheet.column_dimensions[letter].width = min(width + 2, COLUMN_WIDTH_LIMIT)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(rows) + 1}"


def parse_month(value: str) -> date:
    try:
        return datetime.strptime(value, "%Y-%m").date()
    except ValueError:
        raise argparse.ArgumentTypeError(f"mês inválido: {value!r} (use AAAA-MM, ex.: 2026-07)")


def main():
    parser = argparse.ArgumentParser(description="Planilha de análise dos XMLs de NFS-e emitidas.")
    parser.add_argument("pasta", type=Path, help="pasta com os XMLs (uma subpasta por empresa)")
    parser.add_argument("--saida", type=Path, help=f"planilha gerada (padrão: <pasta>/{DEFAULT_OUTPUT_NAME})")
    parser.add_argument("--desde", type=parse_month, help="só notas com competência a partir deste mês (AAAA-MM)")
    parser.add_argument("--empresas", type=Path, default=Path(COMPANIES_PATH) if COMPANIES_PATH else None,
                        help="planilha de empresas atual, para comparar (padrão: COMPANIES_PATH do .env)")
    parser.add_argument("--certificados", type=Path, default=CERTS_MAP_PATH,
                        help="mapa de certificados (padrão: CERTS_MAP_PATH do .env)")
    args = parser.parse_args()

    root = args.pasta.resolve()
    if not root.is_dir():
        sys.exit(f"Pasta não encontrada: {root}")
    output = args.saida or root / DEFAULT_OUTPUT_NAME

    notes, events, problems = scan(root)
    apply_events(notes, events, root, problems)
    if args.desde:
        notes = [note for note in notes if note["data_competencia"] and note["data_competencia"] >= args.desde]
    cnpjs = company_cnpjs(notes)
    classify(notes, cnpjs, problems)
    check_notes(notes, problems)
    notes.sort(key=lambda note: (note.company_folder, note["data_competencia"] or date.min, note["numero_nfse"]))
    emitted = [note for note in notes if note["direcao"] == EMITTED]
    active = [note for note in emitted if note["situacao"] == ACTIVE]

    # Avisos de formato que não mudam o resultado: validações do Excel que o openpyxl não
    # lê e .pfx em BER, que a cryptography ainda abre
    warnings.filterwarnings("ignore", category=UserWarning, module=r"openpyxl\..*")
    warnings.filterwarnings("ignore", message="PKCS#12 bundle could not be parsed as DER")
    registry = None
    if args.empresas and args.empresas.is_file():
        try:
            registry = Registry.read(args.empresas)
        except ValueError as error:
            sys.exit(f"Planilha de empresas: {error}")
        print("Comparando com a planilha de empresas", args.empresas)
        for notice in registry.notices:
            print("Aviso:", notice)
            problems.append((str(args.empresas), notice))
    else:
        print("Sem planilha de empresas para comparar (--empresas ou COMPANIES_PATH): colunas mapeamento vazias.")

    services = build_services(active)
    for row in services:
        row["validacao"] = validate_service(row)
        compare_service(row, registry)
    advise_services(services)
    companies = build_companies(notes, cnpjs, services)
    certificates = certificate_status([row["cnpj_emissor"] for row in companies], args.certificados)
    for row in companies:
        row["certificado"], row["certificado_validade"] = certificates[row["cnpj_emissor"]]
        compare_company(row, services, registry)

    workbook = Workbook()
    workbook.remove(workbook.active)
    write_sheet(workbook, "Servicos_candidatos", SERVICE_COLUMNS + ADVICE_COLUMNS + METRIC_COLUMNS, services)
    write_sheet(workbook, "Empresas", COMPANY_COLUMNS, companies)
    write_sheet(workbook, "Tomadores", TAKER_COLUMNS, build_takers(active))
    write_sheet(workbook, "Notas", NOTE_COLUMNS, [note.fields for note in notes])
    write_sheet(workbook, "Problemas", PROBLEM_COLUMNS,
                [{"arquivo": path, "problema": problem} for path, problem in problems])
    try:
        workbook.save(output)
    except PermissionError:
        sys.exit(f"Não foi possível gravar {output}: feche o arquivo no Excel e rode de novo.")

    print(f"{len(cnpjs)} empresas, {len(notes)} notas: {len(emitted)} emitidas ({len(active)} ativas), "
          f"{len(notes) - len(emitted)} recebidas ou outras; {len(services)} serviços candidatos, "
          f"{len(problems)} problemas.")
    print("Planilha gerada em", output)


if __name__ == "__main__":
    main()
