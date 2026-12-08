"""DANFSe v2.0 gerado localmente a partir do XML da NFS-e (NT 008 v1.02), sem captcha.

A API de DANFSe foi suspensa em 03/08/2026 e a NT 008 passa a geração ao software do
emitente. render_danfse lê o XML (o mesmo que o nfse_api.py baixa) e desenha o PDF
com o reportlab: A4 retrato, página única, QR Code da Consulta Pública e a tarja
"NFS-e SEM VALIDADE JURÍDICA" quando tpAmb = 2. Posições, fontes, rótulos e regras
vêm da NT 008 (item 2.4.5); o DANFSe oficial da homologação serviu de referência
visual para o que a NT deixa em aberto.

Leitura (NfseData) e desenho (Danfse) ficam separados: os campos são tirados do
XML como texto já formatado, e o desenho só posiciona. Sem rede e sem Playwright.

Importado por: main.py (logo após o XML) e download_xml.py (--pdf).
"""

import io
import xml.etree.ElementTree as ElementTree
from decimal import Decimal, InvalidOperation
from pathlib import Path

from reportlab.graphics import renderPDF
from reportlab.graphics.barcode.qr import QrCodeWidget
from reportlab.graphics.shapes import Drawing
from reportlab.lib.colors import Color, black
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader, simpleSplit
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas

from municipalities import MUNICIPALITIES

NS = "{http://www.sped.fazenda.gov.br/nfse}"
LOGO_PATH = Path(__file__).with_name("assets") / "nfse-logo.png"
QR_URL = "https://www.nfse.gov.br/ConsultaPublica/?tpc=1&chave="
# QR Code: posição e tamanho mínimo da NT 008 (cm), ampliado em 10%
QR_LEFT, QR_TOP, QR_MIN_SIZE = 17.48, 1.67, 1.52
QR_SCALE = 1.10
EMPTY = "-"  # NT 008, nota 12: campo sem informação no XML

# Descrições dos códigos do leiaute da DPS/NFS-e (Anexo I, v1.01), que a NT 008 manda
# imprimir no lugar do número
EMITTER_TYPES = {"1": "Prestador", "2": "Tomador", "3": "Intermediário"}
STATUSES = {"100": "NFS-e Gerada", "102": "NFS-e de Decisão Judicial ou Administrativa",
            "103": "NFS-e Avulsa", "107": "NFS-e MEI"}
PURPOSES = {"0": "NFS-e regular"}
SIMPLES = {"1": "Não Optante", "2": "Optante - Microempreendedor Individual (MEI)",
           "3": "Optante - Microempresa ou Empresa de Pequeno Porte (ME/EPP)"}
SIMPLES_REGIMES = {
    "1": "Regime de apuração dos tributos federais e municipal pelo Simples Nacional",
    "2": "Regime de apuração dos tributos federais pelo SN e o ISSQN pela NFS-e conforme respectiva "
         "legislação municipal do tributo",
    "3": "Regime de apuração dos tributos federais e municipal pela NFS-e conforme respectivas "
         "legislações federal e municipal de cada tributo",
}
# regEspTrib 0 ("Nenhum") fica de fora de propósito: a linha do regime especial só
# aparece quando há algo a mostrar (NT 008, nota 5), como no DANFSe oficial
SPECIAL_REGIMES = {"1": "Ato Cooperado (Cooperativa)", "2": "Estimativa", "3": "Microempresa Municipal",
                   "4": "Notário ou Registrador", "5": "Profissional Autônomo", "6": "Sociedade de Profissionais",
                   "9": "Outros"}
ISS_TAXATION = {"1": "Operação Tributável", "2": "Imunidade", "3": "Exportação de Serviço", "4": "Não Incidência"}
IMMUNITIES = {
    "0": "Imunidade (tipo não informado na nota de origem)",
    "1": "Patrimônio, renda ou serviços, uns dos outros (CF88, Art 150, VI, a)",
    "2": "Entidades religiosas e templos de qualquer culto (CF88, Art 150, VI, b)",
    "3": "Patrimônio, renda ou serviços dos partidos políticos, entidades sindicais, educação e "
         "assistência social (CF88, Art 150, VI, c)",
    "4": "Livros, jornais, periódicos e o papel destinado a sua impressão (CF88, Art 150, VI, d)",
    "5": "Fonogramas e videofonogramas musicais produzidos no Brasil (CF88, Art 150, VI, e)",
}
SUSPENSIONS = {"1": "Exigibilidade Suspensa por Decisão Judicial",
               "2": "Exigibilidade Suspensa por Processo Administrativo"}
MUNICIPAL_BENEFITS = {"1": "Isenção", "2": "Redução da BC em percentual", "3": "Redução da BC em valor",
                      "4": "Alíquota Diferenciada"}
ISS_WITHHOLDING = {"1": "Não Retido", "2": "Retido pelo Tomador", "3": "Retido pelo Intermediário"}
PIS_COFINS_WITHHOLDING = {
    "0": "PIS/COFINS/CSLL Não Retidos", "1": "PIS/COFINS Retido", "2": "PIS/COFINS Não Retido",
    "3": "PIS/COFINS/CSLL Retidos", "4": "PIS/COFINS Retidos, CSLL Não Retido",
    "5": "PIS Retido, COFINS/CSLL Não Retido", "6": "COFINS Retido, PIS/CSLL Não Retido",
    "7": "PIS Não Retido, COFINS/CSLL Retidos", "8": "PIS/COFINS Não Retidos, CSLL Retido",
    "9": "COFINS Não Retido, PIS/CSLL Retidos",
}

# Fontes da NT 008 (item 2.4): Arial nos rótulos, Microsoft Sans Serif no conteúdo.
# Vêm do Windows; sem elas, as equivalentes do PDF (Helvetica)
FONT_FILES = {"Label": "arialbd.ttf", "LabelRegular": "arial.ttf", "Value": "micross.ttf"}
FALLBACK_FONTS = {"Label": "Helvetica-Bold", "LabelRegular": "Helvetica", "Value": "Helvetica"}
FONTS: dict[str, str] = {}

# Medidas da NT 008 (item 2.4.5), em cm a partir do canto superior esquerdo da folha
LEFT = 0.30
WIDTH = 20.40
COLUMNS = (0.30, 5.41, 10.51, 15.62)
COLUMN_WIDTH = 5.09
WIDE = 10.19  # campo de duas colunas
ROW = 0.67
SINGLE_LINE_ROW = 0.32  # bloco reduzido a uma frase (NT 008, notas 2 a 4)
STUB_TOP = 28.10  # canhoto
STUB_HEIGHT = 0.67
BORDER_BOTTOM = 29.40  # A4 tem 29,7 cm
SHADE = Color(0.95, 0.95, 0.95)  # cinza claro, 5% (item 2.2.3)
WATERMARK_GRAY = Color(0.65, 0.65, 0.65)  # K35 (item 2.5)
WATERMARK_SIZE = 72  # pt; a NT pede no mínimo 50
RED = Color(1, 0, 0)
PAD = 3.3  # pt, recuo do texto dentro do campo
LABEL_DROP = 8.5  # pt, do topo do campo até a linha de base do rótulo
VALUE_DROP = 16.2  # pt, do topo do campo até a linha de base do conteúdo


def register_fonts():
    if FONTS:
        return
    fonts_dir = Path("C:/Windows/Fonts")
    for name, file in FONT_FILES.items():
        try:
            pdfmetrics.registerFont(TTFont(f"Danfse{name}", str(fonts_dir / file)))
            FONTS[name] = f"Danfse{name}"
        except Exception:
            FONTS[name] = FALLBACK_FONTS[name]


# ---------------------------------------------------------------- formatação


def digits(value: str) -> str:
    return "".join(char for char in value if char.isalnum())


def format_cnpj(value: str) -> str:
    value = digits(value)
    return f"{value[:2]}.{value[2:5]}.{value[5:8]}/{value[8:12]}-{value[12:]}" if len(value) == 14 else value


def format_cpf(value: str) -> str:
    value = digits(value)
    return f"{value[:3]}.{value[3:6]}.{value[6:9]}-{value[9:]}" if len(value) == 11 else value


def format_cep(value: str) -> str:
    value = digits(value)
    return f"{value[:2]}.{value[2:5]}-{value[5:]}" if len(value) == 8 else value


def format_phone(value: str) -> str:
    value = digits(value)
    if len(value) == 10:
        return f"({value[:2]}) {value[2:6]}-{value[6:]}"
    if len(value) == 11:
        return f"({value[:2]}) {value[2:7]}-{value[7:]}"
    return value


def format_date(value: str) -> str:
    # AAAA-MM-DD ou AAAA-MM-DDThh:mm:ss-03:00 -> DD/MM/AAAA [hh:mm:ss]
    if len(value) < 10:
        return value
    date = f"{value[8:10]}/{value[5:7]}/{value[:4]}"
    return f"{date} {value[11:19]}" if len(value) >= 19 else date


def decimal_or_none(value: str) -> Decimal | None:
    try:
        return Decimal(value) if value else None
    except InvalidOperation:
        return None


def format_money(value: Decimal | None) -> str:
    if value is None:
        return EMPTY
    text = f"{value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {text}"


def format_percent(value: str) -> str:
    number = decimal_or_none(value)
    return f"{number:.2f}%".replace(".", ",") if number is not None else EMPTY


def format_service_code(value: str) -> str:
    value = digits(value)
    return f"{value[:2]}.{value[2:4]}.{value[4:6]}" if len(value) == 6 else value or EMPTY


def format_nbs(value: str) -> str:
    value = digits(value)
    return f"{value[0]}.{value[1:5]}.{value[5:7]}.{value[7:]}" if len(value) == 9 else value or EMPTY


def or_empty(value: str) -> str:
    return value if value else EMPTY


def municipality(code: str) -> tuple[str, str]:
    return MUNICIPALITIES.get(code, (code, "")) if code else ("", "")


def join(*parts: str, separator: str = " / ") -> str:
    return separator.join(part or EMPTY for part in parts)


# ---------------------------------------------------------------- leitura do XML


class Node:
    # Envelope do ElementTree que devolve "" para caminho inexistente, para a leitura
    # dos campos opcionais não precisar de um if por tag
    def __init__(self, element: ElementTree.Element | None):
        self.element = element

    def __bool__(self):
        return self.element is not None

    def node(self, path: str) -> "Node":
        if self.element is None:
            return Node(None)
        return Node(self.element.find("/".join(NS + part for part in path.split("/"))))

    def text(self, path: str) -> str:
        node = self.node(path)
        return (node.element.text or "").strip() if node else ""

    def money(self, path: str) -> Decimal | None:
        return decimal_or_none(self.text(path))


def party_document(party: Node) -> str:
    if party.text("CNPJ"):
        return format_cnpj(party.text("CNPJ"))
    if party.text("CPF"):
        return format_cpf(party.text("CPF"))
    return or_empty(party.text("NIF"))


def party_fields(party: Node, fallback: Node | None = None) -> dict[str, str]:
    # Tomador, destinatário, intermediário e prestador têm os mesmos campos. O endereço
    # do prestador emitente fica em emit/enderNac, e não na DPS: fallback cobre isso
    fallback = fallback or Node(None)
    address = party.node("end")
    national = address.node("endNac") if address else fallback.node("enderNac")
    foreign = address.node("endExt")
    street_source = address if address else fallback.node("enderNac")
    if foreign:
        city = foreign.text("xCidade")
        code = f"{foreign.text('cEndPost')} (ext)" if foreign.text("cEndPost") else EMPTY
    else:
        name, state = municipality(national.text("cMun"))
        city = f"{name} / {state}" if name else ""
        code = join(national.text("cMun"), format_cep(national.text("CEP"))) if national else EMPTY
    street = ", ".join(part for part in (street_source.text("xLgr"), street_source.text("nro"),
                                         street_source.text("xCpl"), street_source.text("xBairro")) if part)
    return {
        "document": party_document(party),
        "registration": or_empty(party.text("IM")),
        "phone": or_empty(format_phone(party.text("fone") or fallback.text("fone"))),
        "name": or_empty(party.text("xNome") or fallback.text("xNome")),
        "city": or_empty(city),
        "code": code,
        "address": or_empty(street),
        "email": or_empty(party.text("email") or fallback.text("email")),
    }


class NfseData:
    # Os campos do DANFSe já formatados, na ordem e com as regras da NT 008 (item 2.4.5)
    def __init__(self, xml: bytes):
        root = ElementTree.fromstring(xml)
        self.inf = Node(root.find(f"{NS}infNFSe"))
        if not self.inf:
            raise ValueError("XML sem infNFSe: não é uma NFS-e")
        self.dps = self.inf.node("DPS/infDPS")
        self.access_key = (self.inf.element.get("Id") or "").removeprefix("NFS")

    # Cabeçalho e identificação
    def header(self) -> dict[str, str]:
        emitter_state = self.inf.text("emit/enderNac/UF")
        return {
            # Item 99 da lista de serviços: a NT manda não exibir o município
            "city": "" if self.dps.text("serv/cServ/cTribNac").startswith("99")
            else f"Município: {self.inf.text('xLocEmi')} - {emitter_state}",
            "generator": f"Ambiente Gerador: {self.inf.text('ambGer')}",
            "environment": f"Tipo de Ambiente: {self.dps.text('tpAmb')}",
            "test": self.dps.text("tpAmb") == "2",
        }

    def identification(self) -> list[tuple[str, str]]:
        purpose = self.dps.text("finNFSe") or self.dps.text("IBSCBS/finNFSe")
        return [
            ("NÚMERO DA NFS-e", or_empty(self.inf.text("nNFSe"))),
            ("COMPETÊNCIA DA NFS-e", or_empty(format_date(self.dps.text("dCompet")))),
            ("DATA E HORA DA EMISSÃO DA NFS-e", or_empty(format_date(self.inf.text("dhProc")))),
            ("NÚMERO DA DPS", or_empty(self.dps.text("nDPS"))),
            ("SÉRIE DA DPS", or_empty(self.dps.text("serie"))),
            ("DATA E HORA DA EMISSÃO DA DPS", or_empty(format_date(self.dps.text("dhEmi")))),
            ("EMITENTE DA NFS-e", EMITTER_TYPES.get(self.dps.text("tpEmit"), EMPTY)),
            ("SITUAÇÃO DA NFS-e", STATUSES.get(self.inf.text("cStat"), or_empty(self.inf.text("cStat")))),
            ("FINALIDADE", PURPOSES.get(purpose, or_empty(purpose))),
        ]

    # Pessoas
    def provider(self) -> dict[str, str]:
        fields = party_fields(self.dps.node("prest"), self.inf.node("emit"))
        regime = self.dps.node("prest/regTrib")
        fields["simples"] = SIMPLES.get(regime.text("opSimpNac"), EMPTY)
        fields["simples_regime"] = SIMPLES_REGIMES.get(regime.text("regApTribSN"), EMPTY)
        return fields

    def taker(self) -> dict[str, str] | None:
        taker = self.dps.node("toma")
        return party_fields(taker) if taker else None

    def recipient(self) -> dict[str, str] | str:
        # Bloco do destinatário (IBS/CBS): os campos, ou a frase que o substitui
        recipient = self.dps.node("IBSCBS/dest")
        if recipient:
            return party_fields(recipient)
        if self.dps.text("indDest") == "0" or self.dps.text("IBSCBS/indDest") == "0":
            return "O DESTINATÁRIO É O PRÓPRIO TOMADOR/ADQUIRENTE DA OPERAÇÃO"
        return "DESTINATÁRIO DA OPERAÇÃO NÃO IDENTIFICADO NA NFS-e"

    def intermediary(self) -> dict[str, str] | None:
        intermediary = self.dps.node("interm")
        return party_fields(intermediary) if intermediary else None

    # Serviço
    def service(self) -> dict[str, str]:
        service = self.dps.node("serv")
        place = service.node("locPrest")
        if place.text("cPaisPrestacao"):
            location = join("", "", place.text("cPaisPrestacao"))
        else:
            name, state = municipality(place.text("cLocPrestacao"))
            location = join(self.inf.text("xLocPrestacao") or name, state, "")
        return {
            "code": join(format_service_code(service.text("cServ/cTribNac")), service.text("cServ/cTribMun")),
            "nbs": format_nbs(service.text("cServ/cNBS")),
            "location": location,
            "code_description": self.inf.text("xTribMun") or self.inf.text("xTribNac"),
            "description": or_empty(service.text("cServ/xDescServ")),
        }

    # Tributação municipal: None quando o ISSQN não incide (NT 008, nota 4)
    def municipal_tax(self) -> list[list[tuple[str, str]]] | None:
        tax = self.dps.node("valores/trib/tribMun")
        if not tax.text("tribISSQN"):
            return None
        values = self.inf.node("valores")
        name, state = municipality(self.inf.text("cLocIncid"))
        incidence = join(self.inf.text("xLocIncid") or name, state, tax.text("cPaisResult"))
        rows = [[("Tipo de Tributação do ISSQN", ISS_TAXATION.get(tax.text("tribISSQN"), EMPTY)),
                 ("Município / Sigla UF / País de Incidência do ISSQN", incidence)]]
        # Linhas opcionais (nota 5): só aparecem com algum campo preenchido
        optional_rows = [
            [("Regime Especial de Tributação", SPECIAL_REGIMES.get(self.dps.text("prest/regTrib/regEspTrib"), "")),
             ("Tipo de Imunidade", IMMUNITIES.get(tax.text("tpImunidade"), "")),
             ("Suspensão da Exigibilidade do ISSQN", SUSPENSIONS.get(tax.text("exigSusp/tpSusp"), "")),
             ("Número Processo Suspensão", tax.text("exigSusp/nProcesso"))],
            [("Benefício Municipal", MUNICIPAL_BENEFITS.get(values.text("tpBM"), "")),
             ("Cálculo do BM", money_text(values.money("vCalcBM") or tax.money("BM/vRedBCBM"))),
             ("Total Deduções/Reduções", money_text(self.dps.money("valores/vDedRed/vDR")
                                                     or values.money("vCalcDR"))),
             ("Desconto Incondicionado", money_text(self.dps.money("valores/vDescCondIncond/vDescIncond")))],
        ]
        for row in optional_rows:
            if any(value for _, value in row):
                rows.append([(label, value or EMPTY) for label, value in row])
        rows.append([
            ("BC ISSQN", format_money(values.money("vBC"))),
            ("Alíquota Aplicada", format_percent(values.text("pAliqAplic"))),
            ("Retenção do ISSQN", ISS_WITHHOLDING.get(tax.text("tpRetISSQN"), EMPTY)),
            ("ISSQN Apurado", format_money(values.money("vISSQN"))),
        ])
        return rows

    # Tributação federal (exceto CBS)
    def federal_tax(self) -> tuple[list[tuple[str, str]], list[tuple[str, str]] | None]:
        tax = self.dps.node("valores/trib/tribFed")
        pis_cofins = tax.node("piscofins")
        withheld_type = pis_cofins.text("tpRetPisCofins")
        csll, pis, cofins = tax.money("vRetCSLL"), pis_cofins.money("vPis"), pis_cofins.money("vCofins")
        social = csll
        if withheld_type == "1":
            # PIS/COFINS retidos: o campo soma CSLL, PIS e COFINS, e PIS e COFINS de
            # apuração própria ficam zerados (item 2.4.5)
            social = sum(value or Decimal(0) for value in (csll, pis, cofins))
            pis = cofins = Decimal(0)
        first = [("IRRF", format_money(tax.money("vRetIRRF"))),
                 ("Contribuição Previdenciária - Retida", format_money(tax.money("vRetCP"))),
                 ("Contribuições Sociais - Retidas", format_money(social))]
        second = None
        # Nota 6: a segunda linha só existe para competência até 2026
        if self.dps.text("dCompet")[:4] <= "2026":
            second = [("PIS - Débito Apuração Própria", format_money(pis)),
                      ("COFINS - Débito Apuração Própria", format_money(cofins)),
                      ("Descrição Contrib. Sociais - Retidas", PIS_COFINS_WITHHOLDING.get(withheld_type, EMPTY))]
        return first, second

    # IBS/CBS
    def ibs_cbs(self) -> list[list[tuple[str, str]]]:
        group = self.dps.node("IBSCBS")
        result = self.inf.node("IBSCBS")
        values = result.node("valores")
        totals = result.node("totCIBS")
        name, state = municipality(result.text("cLocalidadeIncid"))
        exclusions = sum(value or Decimal(0) for value in (
            self.dps.money("valores/vDescCondIncond/vDescIncond"), values.money("vCalcReeRepRes"),
            self.inf.money("valores/vISSQN"), self.dps.money("valores/trib/tribFed/piscofins/vPis"),
            self.dps.money("valores/trib/tribFed/piscofins/vCofins")))
        return [
            [("CST / cClassTrib", join(group.text("valores/trib/gIBSCBS/CST"),
                                       group.text("valores/trib/gIBSCBS/cClassTrib"))),
             ("Indicador de Operação / Código IBGE Incidência / Município Incidência / Sigla UF",
              join(group.text("cIndOp"), result.text("cLocalidadeIncid"),
                   result.text("xLocalidadeIncid") or name, state))],
            [("Exclusões e Reduções da Base de Cálculo", format_money(exclusions)),
             ("Base de Cálculo Após Exclusões e Reduções", format_money(values.money("vBC"))),
             ("Red. Alíquota IBS / Red. Alíquota CBS",
              join(percent_or_empty(values.text("uf/pRedAliqUF")), percent_or_empty(values.text("mun/pRedAliqMun")),
                   percent_or_empty(values.text("fed/pRedAliqCBS")))),
             ("Alíquota - IBS UF / IBS Mun", join(percent_or_empty(values.text("uf/pIBSUF")),
                                                  percent_or_empty(values.text("mun/pIBSMun"))))],
            [("Alíq. Efetiva Municipal - IBS", format_percent(values.text("mun/pAliqEfetMun"))),
             ("Valor Apurado Municipal - IBS", format_money(totals.money("gIBS/gIBSMunTot/vIBSMun"))),
             ("Alíq. Efetiva Estadual - IBS", format_percent(values.text("uf/pAliqEfetUF"))),
             ("Valor Apurado Estadual - IBS", format_money(totals.money("gIBS/gIBSUFTot/vIBSUF")))],
            [("Valor Total Apurado - IBS", format_money(totals.money("gIBS/vIBSTot"))),
             ("Alíquota - CBS", format_percent(values.text("fed/pCBS"))),
             ("Alíquota Efetiva - CBS", format_percent(values.text("fed/pAliqEfetCBS"))),
             ("Valor Total Apurado - CBS", format_money(totals.money("gCBS/vCBS")))],
        ]

    # Valor total
    def totals(self) -> list[list[tuple[str, str]]]:
        discounts = self.dps.node("valores/vDescCondIncond")
        totals = self.inf.node("IBSCBS/totCIBS")
        ibs_cbs = (totals.money("gIBS/vIBSTot") or Decimal(0)) + (totals.money("gCBS/vCBS") or Decimal(0))
        return [
            [("VALOR DA OPERAÇÃO / SERVIÇO", format_money(self.dps.money("valores/vServPrest/vServ"))),
             ("Desconto Incondicionado", format_money(discounts.money("vDescIncond"))),
             ("Desconto Condicionado", format_money(discounts.money("vDescCond")))],
            [("Total das Retenções (ISSQN / Federais)", format_money(self.inf.money("valores/vTotalRet"))),
             ("VALOR LÍQUIDO DA NFS-e", format_money(self.inf.money("valores/vLiq"))),
             ("Total do IBS/CBS", format_money(ibs_cbs)),
             ("VALOR LÍQUIDO DA NFS-e + IBS/CBS", format_money(totals.money("vTotNF") or Decimal(0)))],
        ]

    # Informações complementares: campos na ordem do item 2.4.5, separados por "|", e a
    # linha fixa dos Totais Aproximados dos Tributos (nota 10)
    def additional_info(self) -> tuple[str, str]:
        service = self.dps.node("serv")
        info = service.node("infoCompl")
        parts = [
            ("Inf. Cont.", info.text("xInfComp")),
            ("NFS-e Subst.", self.dps.text("subst/chSubstda")),
            ("Doc. Ref.", info.text("docRef")),
            ("Cod. Obra", service.text("obra/cObra")),
            ("Insc. Imob.", service.text("obra/inscImobFisc") or self.dps.text("IBSCBS/imovel/inscImobFisc")),
            ("Cod. Evt.", service.text("atvEvento/idAtvEvt")),
            ("Doc. Tec.", info.text("idDocTec")),
            ("Núm. Ped.", info.text("xPed")),
            ("Item Ped.", " ".join(item.text or "" for item in info.element.iter(f"{NS}xItemPed"))
             if info else ""),
            ("Inf. A. T. Mun.", self.inf.text("xOutInf")),
        ]
        text = " | ".join(f"{label}: {value}" for label, value in parts if value)
        approx = self.dps.node("valores/trib/totTrib")
        amounts = approx.node("vTotTrib")
        percents = approx.node("pTotTrib")
        if amounts:
            federal, state, city = (format_money(amounts.money(tag)) for tag in ("vTotTribFed", "vTotTribEst", "vTotTribMun"))
        elif percents:
            federal, state, city = (format_percent(percents.text(tag)) for tag in ("pTotTribFed", "pTotTribEst", "pTotTribMun"))
        else:
            federal = state = city = EMPTY
        totals = (f"Totais aproximados dos Tributos cfe. Lei n° 12.741/2012: Federais: {federal}; "
                  f"Estaduais: {state}; Municipais: {city};")
        return text, totals


def money_text(value: Decimal | None) -> str:
    return format_money(value) if value is not None else ""


def percent_or_empty(value: str) -> str:
    return format_percent(value) if value else ""


# ---------------------------------------------------------------- desenho


class Danfse:
    def __init__(self, data: NfseData):
        register_fonts()
        self.data = data
        self.buffer = io.BytesIO()
        self.canvas = Canvas(self.buffer, pagesize=A4)
        self.canvas.setTitle(f"DANFSe {data.access_key}")
        self.page_height = A4[1]
        self.top = 0.0  # cm, linha de cima do próximo bloco

    # Conversões: as medidas da NT são em cm a partir do topo da folha
    def y(self, top_cm: float) -> float:
        return self.page_height - top_cm * cm

    def line(self, top_cm: float):
        self.canvas.setLineWidth(0.5)
        self.canvas.line(LEFT * cm, self.y(top_cm), (LEFT + WIDTH) * cm, self.y(top_cm))

    def shade(self, left_cm: float, top_cm: float, width_cm: float, height_cm: float):
        self.canvas.setFillColor(SHADE)
        self.canvas.rect(left_cm * cm, self.y(top_cm + height_cm), width_cm * cm, height_cm * cm, stroke=0, fill=1)
        self.canvas.setFillColor(black)

    def fit(self, text: str, font: str, size: float, width_cm: float) -> str:
        # Reticências quando o texto não cabe no campo (item 2.1)
        limit = width_cm * cm - 2 * PAD
        if pdfmetrics.stringWidth(text, font, size) <= limit:
            return text
        while text and pdfmetrics.stringWidth(text + "...", font, size) > limit:
            text = text[:-1]
        return text.rstrip() + "..."

    def write(self, text: str, left_cm: float, baseline: float, font: str, size: float,
              width_cm: float | None = None, color=black):
        if width_cm is not None:
            text = self.fit(text, font, size, width_cm)
        self.canvas.setFont(font, size)
        self.canvas.setFillColor(color)
        self.canvas.drawString(left_cm * cm + PAD, baseline, text)
        self.canvas.setFillColor(black)

    def field(self, label: str, value: str, left_cm: float, top_cm: float, width_cm: float = COLUMN_WIDTH,
              label_size: float = 6, label_font: str | None = None):
        top = self.y(top_cm)
        self.write(label, left_cm, top - LABEL_DROP, label_font or FONTS["Label"], label_size, width_cm)
        self.write(value, left_cm, top - VALUE_DROP, FONTS["Value"], 7, width_cm)

    def block_title(self, title: str, top_cm: float, height_cm: float = ROW):
        self.shade(LEFT, top_cm, COLUMN_WIDTH, height_cm)
        self.write(title, LEFT, self.y(top_cm) - 9.4, FONTS["Label"], 7, COLUMN_WIDTH)

    def row(self, fields: list[tuple[str, str]], columns: tuple[int, ...] | None = None,
            widths: tuple[float, ...] | None = None, height: float = ROW):
        # Uma linha de campos; columns diz em qual coluna (0 a 3) cada campo começa
        columns = columns or tuple(range(len(fields)))
        widths = widths or (COLUMN_WIDTH,) * len(fields)
        for (label, value), column, width in zip(fields, columns, widths):
            self.field(label, value, COLUMNS[column], self.top, width)
        self.top += height

    def sentence(self, text: str):
        # Bloco reduzido a uma frase centralizada (NT 008, notas 2 a 4)
        self.line(self.top)
        height = SINGLE_LINE_ROW
        self.canvas.setFont(FONTS["Value"], 7)
        self.canvas.drawCentredString((LEFT + WIDTH / 2) * cm, self.y(self.top + height) + 2.5, text)
        self.top += height

    # Blocos
    def draw_header(self):
        header = self.data.header()
        self.shade(LEFT, 0.30, WIDTH, 1.16)
        if LOGO_PATH.is_file():
            self.canvas.drawImage(ImageReader(str(LOGO_PATH)), 0.49 * cm, self.y(0.44 + 0.79), 4.0 * cm, 0.79 * cm,
                                  mask="auto")
        center = (5.41 + 10.19 / 2) * cm
        self.canvas.setFont(FONTS["Label"], 9)
        self.canvas.drawCentredString(center, self.y(0.30) - 11.5, "DANFSe v2.0")
        self.canvas.drawCentredString(center, self.y(0.30) - 21.8, "Documento Auxiliar da NFS-e")
        if header["test"]:
            self.canvas.setFillColor(RED)
            self.canvas.drawCentredString(center, self.y(0.30) - 32.2, "NFS-e SEM VALIDADE JURÍDICA")
            self.canvas.setFillColor(black)
        if header["city"]:
            self.write(header["city"], 15.62, self.y(0.30) - 14.6, FONTS["Value"], 8, 5.09)
        self.write(header["generator"], 15.62, self.y(0.30) - 21.8, FONTS["Value"], 6, 5.09)
        self.write(header["environment"], 15.62, self.y(0.30) - 28.6, FONTS["Value"], 6, 5.09)
        self.top = 1.48

    def draw_identification(self):
        self.line(self.top)
        id_label = FONTS["Label"]
        self.field("CHAVE DE ACESSO DA NFS-e", self.data.access_key, LEFT, self.top, 15.30, 7, id_label)
        fields = self.data.identification()
        for index, (label, value) in enumerate(fields):
            row, column = divmod(index, 3)
            top = 2.27 + row * 0.69
            if label == "EMITENTE DA NFS-e":
                self.shade(LEFT, top, COLUMN_WIDTH, 0.67)
            self.field(label, value, COLUMNS[column], top, COLUMN_WIDTH, 7, id_label)
        self.draw_qr()
        self.top = 4.34

    def draw_qr(self):
        widget = QrCodeWidget(QR_URL + self.data.access_key)
        left, bottom, right, top = widget.getBounds()
        # 10% acima do mínimo da NT (1,52 cm), para ler melhor na tela e impresso. Cresce
        # em volta do centro da posição da NT, sem encostar no texto de baixo (3,36 cm)
        size = QR_MIN_SIZE * QR_SCALE
        offset = (size - QR_MIN_SIZE) / 2
        size_pt = size * cm
        drawing = Drawing(size_pt, size_pt, transform=[size_pt / (right - left), 0, 0, size_pt / (top - bottom), 0, 0])
        drawing.add(widget)
        renderPDF.draw(drawing, self.canvas, (QR_LEFT - offset) * cm, self.y(QR_TOP - offset + size))
        lines = ["A autenticidade desta NFS-e pode ser verificada",
                 "pela leitura deste código QR ou pela consulta da",
                 "chave de acesso no portal nacional da NFS-e"]
        for index, text in enumerate(lines):
            self.write(text, 15.62, self.y(3.36) - 5.0 - index * 6.8, FONTS["Value"], 6)

    def draw_party(self, title: str, fields: dict[str, str] | None, empty_sentence: str,
                   registration: bool = True, provider: bool = False):
        if fields is None:
            self.sentence(empty_sentence)
            return
        self.line(self.top)
        self.block_title(title, self.top)
        first = [("CNPJ / CPF / NIF", fields["document"])]
        columns = [1]
        if registration:
            first.append(("Indicador Municipal (Inscrição)", fields["registration"]))
            columns.append(2)
        first.append(("Telefone", fields["phone"]))
        columns.append(3)
        self.row(first, tuple(columns))
        self.row([("Nome / Nome Empresarial", fields["name"]), ("Município / Sigla UF", fields["city"]),
                  ("Código IBGE / CEP", fields["code"])], (0, 2, 3), (WIDE, COLUMN_WIDTH, COLUMN_WIDTH))
        self.row([("Endereço", fields["address"]), ("E-mail", fields["email"])], (0, 2), (WIDE, WIDE))
        if provider:
            self.row([("Simples Nacional na Data de Competência", fields["simples"]),
                      ("Regime de Apuração Tributária pelo SN", fields["simples_regime"])], (0, 1),
                     (COLUMN_WIDTH, 15.30))

    def draw_service(self, bottom_limit: float):
        service = self.data.service()
        self.line(self.top)
        self.block_title("SERVIÇO PRESTADO", self.top)
        self.row([("Código de Tributação Nacional/Municipal", service["code"]), ("Código da NBS", service["nbs"]),
                  ("Local da Prestação / Sigla UF / País", service["location"])], (1, 2, 3))
        if service["code_description"]:
            self.write(service["code_description"], LEFT, self.y(self.top) - 7.0, FONTS["Value"], 7, WIDTH)
            self.top += 0.40
        # Descrição do serviço: até 1300 caracteres, em várias linhas
        top = self.y(self.top)
        self.write("Descrição do Serviço", LEFT, top - LABEL_DROP, FONTS["Label"], 6)
        lines = simpleSplit(service["description"], FONTS["Value"], 7, WIDTH * cm - 2 * PAD)
        max_lines = max(1, int(((bottom_limit - self.top) * cm - VALUE_DROP) // 8.2) + 1)
        if len(lines) > max_lines:
            lines = lines[:max_lines]
            lines[-1] = self.fit(lines[-1] + "...", FONTS["Value"], 7, WIDTH)
        for index, text in enumerate(lines):
            self.write(text, LEFT, top - VALUE_DROP - index * 8.2, FONTS["Value"], 7)
        self.top += ROW + (len(lines) - 1) * 8.2 / cm

    def draw_rows_block(self, title: str, rows: list[list[tuple[str, str]]], first_columns: tuple[int, ...],
                        first_widths: tuple[float, ...] | None = None):
        # Bloco cuja primeira linha começa ao lado do título e as demais ocupam as 4 colunas
        self.line(self.top)
        self.block_title(title, self.top)
        for index, row in enumerate(rows):
            if index == 0:
                self.row(row, first_columns, first_widths)
            else:
                widths = tuple(WIDE if len(row) == 3 and position == 2 else COLUMN_WIDTH
                               for position in range(len(row)))
                self.row(row, None, widths)

    def draw_info(self, bottom: float):
        self.line(self.top)
        self.block_title("INFORMAÇÕES COMPLEMENTARES", self.top, 0.39)
        text, totals = self.data.additional_info()
        top = self.y(self.top + 0.39)
        lines = simpleSplit(text, FONTS["Value"], 7, WIDTH * cm - 2 * PAD) if text else []
        max_lines = max(0, int(((bottom - self.top - 0.39) * cm - 20) // 8.2))
        if len(lines) > max_lines:
            lines = lines[:max_lines]
            if lines:
                lines[-1] = self.fit(lines[-1] + "...", FONTS["Value"], 7, WIDTH)
        for index, line_text in enumerate([*lines, totals]):
            self.write(line_text, LEFT, top - 9.5 - index * 8.2, FONTS["Value"], 7, WIDTH)

    def draw_stub(self):
        # Canhoto (opcional na NT, presente no DANFSe oficial)
        self.canvas.setLineWidth(0.5)
        self.canvas.rect(LEFT * cm, self.y(STUB_TOP + STUB_HEIGHT), WIDTH * cm, STUB_HEIGHT * cm)
        for column in (COLUMNS[1], COLUMNS[2]):
            self.canvas.line(column * cm, self.y(STUB_TOP), column * cm, self.y(STUB_TOP + STUB_HEIGHT))
        self.field("DATA CIENTIFICAÇÃO:", "", COLUMNS[0], STUB_TOP, label_font=FONTS["Label"])
        self.field("IDENTIFICAÇÃO E ASSINATURA", "", COLUMNS[1], STUB_TOP)
        self.field("N° NFS-e / CHAVE NFS-e", f"{self.data.inf.text('nNFSe')} / {self.data.access_key}",
                   COLUMNS[2], STUB_TOP, WIDE)

    def draw_border(self):
        # Borda de 1 ponto na página inteira, com o canhoto dentro (item 2.2.3)
        self.canvas.setLineWidth(1)
        self.canvas.rect(LEFT * cm, self.y(BORDER_BOTTOM), WIDTH * cm, (BORDER_BOTTOM - 0.30) * cm)
        self.line(STUB_TOP - 0.2)

    def draw_watermark(self, text: str):
        # Diagonal, Arial, cinza K35, bem acima do mínimo de 50 pt (NT 008, item 2.5).
        # Só o contorno e por baixo do conteúdo, como no DANFSe oficial, para não
        # esconder os campos
        self.canvas.saveState()
        self.canvas.setStrokeColor(WATERMARK_GRAY)
        self.canvas.setLineWidth(0.6)
        self.canvas.translate(A4[0] / 2, A4[1] / 2)
        self.canvas.rotate(42)
        label = self.canvas.beginText()
        label.setFont(FONTS["LabelRegular"], WATERMARK_SIZE)
        label.setTextRenderMode(1)  # só o contorno
        label.setTextOrigin(-pdfmetrics.stringWidth(text, FONTS["LabelRegular"], WATERMARK_SIZE) / 2,
                            -WATERMARK_SIZE / 3)
        label.textOut(text)
        self.canvas.drawText(label)
        self.canvas.restoreState()

    def render(self, watermark: str | None = None) -> bytes:
        info_bottom = STUB_TOP - 0.2  # o quadro principal termina antes do canhoto
        if watermark:
            self.draw_watermark(watermark)
        self.draw_header()
        self.draw_identification()
        self.draw_party("PRESTADOR / FORNECEDOR", self.data.provider(), "", provider=True)
        self.draw_party("TOMADOR / ADQUIRENTE", self.data.taker(),
                        "TOMADOR/ADQUIRENTE DA OPERAÇÃO NÃO IDENTIFICADO NA NFS-e")
        recipient = self.data.recipient()
        if isinstance(recipient, str):
            self.sentence(recipient)
        else:
            self.draw_party("DESTINATÁRIO DA OPERAÇÃO", recipient, "", registration=False)
        self.draw_party("INTERMEDIÁRIO DA OPERAÇÃO", self.data.intermediary(),
                        "INTERMEDIÁRIO DA OPERAÇÃO NÃO IDENTIFICADO NA NFS-e")
        # Altura fixa dos blocos depois do serviço, para a descrição usar só o que sobra
        municipal = self.data.municipal_tax()
        federal_first, federal_second = self.data.federal_tax()
        after_service = ((len(municipal) if municipal else 0) * ROW + (0 if municipal else SINGLE_LINE_ROW)
                         + (2 if federal_second else 1) * ROW + 4 * ROW + 2 * ROW + 0.39 + 1.2)
        self.draw_service(info_bottom - after_service)
        if municipal:
            self.draw_rows_block("TRIBUTAÇÃO MUNICIPAL (ISSQN)", municipal, (1, 2), (COLUMN_WIDTH, WIDE))
        else:
            self.sentence("TRIBUTAÇÃO MUNICIPAL (ISSQN) - OPERAÇÃO NÃO SUJEITA AO ISSQN")
        self.draw_rows_block("TRIBUTAÇÃO FEDERAL (EXCETO CBS)",
                             [federal_first, *([federal_second] if federal_second else [])], (1, 2, 3))
        self.draw_rows_block("TRIBUTAÇÃO IBS/CBS", self.data.ibs_cbs(), (1, 2), (COLUMN_WIDTH, WIDE))
        totals = self.data.totals()
        self.line(self.top)
        self.block_title("VALOR TOTAL DA NFS-e", self.top)
        self.row(totals[0], (1, 2, 3))
        self.shade(COLUMNS[3], self.top, COLUMN_WIDTH, ROW)
        self.row(totals[1])
        self.draw_info(info_bottom)
        self.draw_border()
        self.draw_stub()
        self.canvas.showPage()
        self.canvas.save()
        return self.buffer.getvalue()


def render_danfse(xml: bytes, watermark: str | None = None) -> bytes:
    # watermark: "CANCELADA" ou "SUBSTITUÍDA" (NT 008, item 2.5); quem chama decide,
    # porque a situação vem dos eventos da nota, que não estão no XML da NFS-e
    return Danfse(NfseData(xml)).render(watermark)


def save_danfse(xml: bytes, directory: Path, name: str, watermark: str | None = None) -> Path | None:
    # Grava "<name>.pdf" em directory. Não sobrescreve: se já existe um DANFSe com
    # esse nome (ex.: baixado do portal), devolve None
    path = directory / f"{name}.pdf"
    if path.exists():
        return None
    directory.mkdir(parents=True, exist_ok=True)
    path.write_bytes(render_danfse(xml, watermark))
    return path
