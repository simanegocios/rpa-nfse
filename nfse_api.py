"""XML da NFS-e pela API da SEFIN Nacional, com o certificado A1 do emissor (mTLS).

GET {NFSE_API_URL_*}/nfse/{chave} devolve a NFS-e em GZip+Base64, sem captcha.
ssl_context monta a conexão com o certificado do certificates.py,
fetch_nfse_xml baixa e decodifica, fetch_watermark consulta os eventos de
cancelamento e substituição (marca d'água do DANFSe), save_nfse_xml grava em DANFSE_DIR/xml/<ambiente>/
com o nome "NFSe <número> - <prestador> x <tomador>.xml", sem nunca sobrescrever.
Só leitura: nada aqui emite nem altera nota. Sem Playwright.

Importado por: main.py (logo após a emissão) e download_xml.py (em lote).
"""

import base64
import binascii
import gzip
import http.client
import json
import os
import re
import secrets
import ssl
import tempfile
import xml.etree.ElementTree as ElementTree
from pathlib import Path
from urllib.parse import urlsplit

import certifi
from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.serialization import pkcs12

from certificates import Certificate
from config import DANFSE_DIR, environment
from danfse import clean_filename

ENVIRONMENT, ENV_SUFFIX = environment()
API_URL = os.environ.get(f"NFSE_API_URL_{ENV_SUFFIX}", "").strip().rstrip("/")
XML_DIR = DANFSE_DIR / "xml" / ENVIRONMENT
TIMEOUT_SECONDS = 30

# Chave de acesso: 50 caracteres. Antes só dígitos; na versão 1.8.0.0 do portal ela
# termina com letras maiúsculas. A API da homologação aceita assim; a da produção
# (SefinNacional_1.6.0, 12/2026) ainda não (ver letter_key_hint)
ACCESS_KEY_RE = re.compile(r"[0-9A-Z]{50}")
# O CNPJ do emissor ocupa as posições 10 a 23 da chave
KEY_CNPJ = slice(9, 23)
NS = {"n": "http://www.sped.fazenda.gov.br/nfse"}


class NfseApiError(Exception):
    pass


def issuer_cnpj(access_key: str) -> str:
    return access_key[KEY_CNPJ]


def ssl_context(certificate: Certificate) -> ssl.SSLContext:
    # O servidor da SEFIN usa uma cadeia até a GlobalSign Root R46, que o repositório
    # do Windows lido pelo Python não tem (CERTIFICATE_VERIFY_FAILED): por isso o
    # pacote de CAs do certifi
    if not API_URL:
        raise NfseApiError(f"NFSE_API_URL_{ENV_SUFFIX} não está no .env (ver .env.example)")
    loaded = pkcs12.load_pkcs12(certificate.pfx, certificate.passphrase.encode())
    # O ssl só carrega a chave de um arquivo: ela vai cifrada, com uma senha aleatória
    # que só existe na memória, para um arquivo temporário apagado logo depois
    password = secrets.token_urlsafe(32).encode()
    pem = loaded.key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                   serialization.BestAvailableEncryption(password))
    for cert in (loaded.cert, *loaded.additional_certs):
        pem += cert.certificate.public_bytes(serialization.Encoding.PEM)
    context = ssl.create_default_context(cafile=certifi.where())
    descriptor, path = tempfile.mkstemp(suffix=".pem")
    try:
        # Fechado antes de carregar: no Windows, um arquivo aberto não pode ser reaberto
        with os.fdopen(descriptor, "wb") as file:
            file.write(pem)
        context.load_cert_chain(path, password=password)
    finally:
        os.remove(path)
    return context


def lower_keys(body: object) -> dict:
    # A API responde em PascalCase ou camelCase conforme a rota: compara sem caixa
    if not isinstance(body, dict):
        return {}
    return {key.lower(): value for key, value in body.items() if isinstance(key, str)}


def error_message(status: int, raw: bytes) -> str:
    try:
        body = lower_keys(json.loads(raw))
    except ValueError:
        return f"HTTP {status}"
    errors = body.get("erros") or body.get("erro") or body.get("message")
    if isinstance(errors, dict):
        errors = [errors]
    if isinstance(errors, list):
        texts = []
        for item in errors:
            fields = lower_keys(item)
            texts.append(" ".join(str(fields[name]) for name in ("codigo", "descricao", "complemento") if fields.get(name))
                         or str(item))
        return f"HTTP {status}: " + "; ".join(texts)
    if errors:
        return f"HTTP {status}: {errors}"
    return f"HTTP {status}"


def letter_key_hint(access_key: str, status: int, raw: bytes) -> str:
    # A produção passou a gerar chaves com letras no fim (portal 1.8.0.0, 12/2026) antes de
    # a API ser atualizada: a SefinNacional_1.6.0 responde 400 E2406 ("deve conter 50
    # números"). A falha é da API, não da nota: explica e diz como obter o XML
    if status != 400 or access_key.isdigit() or b"E2406" not in raw:
        return ""
    return (f". A API da SEFIN deste ambiente ({ENVIRONMENT}) ainda não aceita chave de acesso com letras, que o "
            f"portal já gera: a nota existe, só não sai pela API. Baixe o XML pelo portal (open_portal.py, "
            f"\"Baixar XML\"), copie-o para {XML_DIR} e rode download_xml.py --pdf para gerar o DANFSe; ou "
            f"rode download_xml.py de novo quando a API for atualizada")


def check_key(certificate: Certificate, access_key: str):
    # Confere a chave antes de qualquer pedido: só consulta notas do próprio emissor
    if not ACCESS_KEY_RE.fullmatch(access_key):
        raise NfseApiError(f"chave de acesso fora do formato (50 letras maiúsculas ou dígitos): {access_key!r}")
    if issuer_cnpj(access_key) != certificate.cnpj:
        raise NfseApiError(f"a chave {access_key} é do CNPJ {issuer_cnpj(access_key)}, não de {certificate.cnpj}: nada consultado")


def get(context: ssl.SSLContext, path: str) -> tuple[int, bytes]:
    # GET relativo à URL base da API; devolve o status e o corpo
    url = urlsplit(API_URL)
    connection = http.client.HTTPSConnection(url.hostname, url.port, context=context, timeout=TIMEOUT_SECONDS)
    try:
        connection.request("GET", f"{url.path}/{path}", headers={"Accept": "application/json"})
        response = connection.getresponse()
        return response.status, response.read()
    except (OSError, http.client.HTTPException) as error:
        raise NfseApiError(f"erro de conexão com a API: {type(error).__name__}: {error}") from None
    finally:
        connection.close()


# Eventos que mudam a situação da nota no DANFSe (NT 008, item 2.5): o cancelamento e o
# cancelamento por substituição, que o sistema registra sozinho na nota substituída.
# O XML da NFS-e não muda com eles; só a consulta de eventos mostra
STATUS_EVENTS = (("101101", "CANCELADA"), ("105102", "SUBSTITUÍDA"))


def fetch_watermark(context: ssl.SSLContext, certificate: Certificate, access_key: str) -> str | None:
    # "CANCELADA", "SUBSTITUÍDA" ou None. GET /nfse/{chave}/eventos/{tipo}/1: 200 quando
    # a nota tem o evento, 404 quando não tem (verificado na produção em 12/2026)
    check_key(certificate, access_key)
    for event_type, watermark in STATUS_EVENTS:
        status, raw = get(context, f"nfse/{access_key}/eventos/{event_type}/1")
        if status == 200:
            return watermark
        if status != 404:
            raise NfseApiError(f"consulta do evento {event_type}: {error_message(status, raw)}")
    return None


def fetch_nfse_xml(context: ssl.SSLContext, certificate: Certificate, access_key: str) -> bytes:
    check_key(certificate, access_key)
    status, raw = get(context, f"nfse/{access_key}")
    if status != 200:
        hint = letter_key_hint(access_key, status, raw)
        raise NfseApiError(error_message(status, raw).rstrip(".") + hint if hint else error_message(status, raw))
    try:
        encoded = lower_keys(json.loads(raw)).get("nfsexmlgzipb64")
        xml = gzip.decompress(base64.b64decode(encoded, validate=True))
    except (ValueError, TypeError, OSError, binascii.Error):
        raise NfseApiError("resposta da API sem um nfseXmlGZipB64 válido") from None
    if read_access_key(xml) != access_key:
        raise NfseApiError(f"o XML devolvido não é o da chave {access_key}")
    return xml


def parse_xml(xml: bytes) -> ElementTree.Element:
    try:
        return ElementTree.fromstring(xml)
    except ElementTree.ParseError as error:
        raise NfseApiError(f"XML inválido: {error}") from None


def read_access_key(xml: bytes) -> str:
    # O Id de infNFSe é "NFS" + chave de acesso
    info = parse_xml(xml).find("n:infNFSe", NS)
    key = (info.get("Id") or "") if info is not None else ""
    return key.removeprefix("NFS")


def xml_filename(xml: bytes) -> str:
    # Mesmo padrão do DANFSe: "NFSe <número> - <prestador> x <tomador>"
    info = parse_xml(xml).find("n:infNFSe", NS)
    if info is None:
        raise NfseApiError("XML sem infNFSe")
    number = info.findtext("n:nNFSe", "", NS).strip()
    issuer = info.findtext("n:emit/n:xNome", "", NS).strip()
    taker = info.findtext("n:DPS/n:infDPS/n:toma/n:xNome", "", NS).strip() or "sem tomador"
    if not number or not issuer:
        raise NfseApiError("XML sem número da NFS-e ou nome do prestador")
    return clean_filename(f"NFSe {number} - {issuer} x {taker}")


def saved_access_keys(directory: Path = XML_DIR) -> set[str]:
    # Chaves dos XMLs já salvos, lidas do conteúdo, não do nome do arquivo
    keys = set()
    for path in directory.glob("*.xml"):
        try:
            keys.add(read_access_key(path.read_bytes()))
        except (NfseApiError, OSError):
            continue
    return keys


def save_nfse_xml(xml: bytes, directory: Path = XML_DIR) -> Path:
    # Nunca sobrescreve: um nome já usado por outro XML (ex.: número repetido) faz
    # o arquivo ficar com o nome da chave de acesso
    directory.mkdir(parents=True, exist_ok=True)
    access_key = read_access_key(xml)
    for name in (xml_filename(xml), f"NFSe {access_key}"):
        path = directory / f"{name}.xml"
        if not path.exists():
            path.write_bytes(xml)
            return path
        if path.read_bytes() == xml:
            return path
    raise NfseApiError(f"já existem arquivos com outro conteúdo para a chave {access_key} em {directory}")
