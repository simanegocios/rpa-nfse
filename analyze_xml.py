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

Só lê: sem rede, sem navegador e sem certificado. O tipo de cada XML (NFS-e ou
evento) vem da raiz do próprio XML, não do nome da pasta. Os campos são lidos por
nome de tag, porque a ordem muda entre os leiautes 1.01 e 1.02.

Ninguém importa este módulo.
"""

import argparse
import re
import sys
import unicodedata
import xml.etree.ElementTree as ElementTree
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from countries import COUNTRIES
from currencies import CURRENCIES
from danfse_pdf import (
    ISS_TAXATION, NS, SIMPLES, SIMPLES_REGIMES, SPECIAL_REGIMES, Node, decimal_or_none, format_nbs, format_service_code, municipality,
)
from invoices import (
    FOREIGN_TRADE_COLUMNS, ISS_WITHHELD_BY, ISS_WITHHOLDING_COLUMNS, PARTY_LINKS, PROVIDER_SUPPORT,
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
COMPANY_COLUMNS = (
    "empresa_pasta", "cnpj_emissor", "razao_social", "regime_tributario", "atendida_pelo_rpa",
    "opcao_simples", "regime_simples", "regime_apuracao_sn", "regime_especial", "regimes_no_periodo",
    "aliquota_simples",
    "aliquotas_simples_no_periodo", "aliquota_iss_retido", "qtd_notas_ativas", "qtd_canceladas",
    "qtd_substituidas", "qtd_recebidas", "qtd_outras", "qtd_servicos_candidatos", "primeira_competencia", "ultima_competencia",
)
TAKER_COLUMNS = (
    "cnpj_emissor", "razao_social", "documento_tomador", "nome_tomador", "localizacao_tomador", "qtd_notas",
    "meses", "valor_total", "codigos_servico", "mesmo_servico_sempre",
)
PROBLEM_COLUMNS = ("arquivo", "problema")

DATE_COLUMNS = {"data_competencia", "primeira_competencia", "ultima_competencia"}
MONEY_COLUMNS = {"valor", "valor_min", "valor_medio", "valor_max", "valor_total", "valor_moeda_estrangeira"}
PERCENT_COLUMNS = {"aliquota_simples", "aliquota_iss_retido"}
COLUMN_WIDTH_LIMIT = 60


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
        rows.append({
            "cnpj_emissor": cnpj,
            "razao_social": latest["razao_social"],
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

    services = build_services(active)
    workbook = Workbook()
    workbook.remove(workbook.active)
    write_sheet(workbook, "Servicos_candidatos", SERVICE_COLUMNS + METRIC_COLUMNS, services)
    write_sheet(workbook, "Empresas", COMPANY_COLUMNS, build_companies(notes, cnpjs, services))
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
