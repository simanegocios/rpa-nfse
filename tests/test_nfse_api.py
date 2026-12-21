"""Testes do download do XML pela API da SEFIN (nfse_api.py), sem rede.

A conexão de verdade (mTLS com o certificado A1) não é testada aqui: a função get, que
faz o pedido HTTP, é trocada por uma resposta pronta (monkeypatch). Assim os testes
conferem tudo o que vem antes e depois do pedido: a chave, a leitura da resposta, as
mensagens de erro e a gravação do XML sem sobrescrever nada.
"""

import base64
import gzip
import json
from datetime import datetime, timezone
from pathlib import Path

import pytest

import nfse_api
from certificates import Certificate
from helpers import ISSUER_CNPJ, TAKER_CNPJ
from nfse_api import (
    NfseApiError, check_key, error_message, fetch_nfse_xml, fetch_watermark, issuer_cnpj, letter_key_hint,
    read_access_key, save_nfse_xml, saved_access_keys, xml_filename,
)

CERTIFICATE = Certificate(cnpj=ISSUER_CNPJ, path=Path("a1.pfx"), holder="EMPRESA EXEMPLO LTDA",
                          not_after=datetime.now(timezone.utc), pfx=b"", passphrase="")


def api_body(xml: bytes) -> bytes:
    # Corpo de resposta da API: o XML vem compactado (gzip) e em Base64
    return json.dumps({"chaveAcesso": "...", "nfseXmlGZipB64": base64.b64encode(gzip.compress(xml)).decode()}).encode()


def fake_get(monkeypatch, responses: dict[str, tuple[int, bytes]]):
    # Troca o pedido HTTP por respostas fixas, por caminho; guarda os caminhos pedidos
    requested = []

    def get(context, path):
        requested.append(path)
        return responses[path]
    monkeypatch.setattr(nfse_api, "get", get)
    return requested


# --- A chave de acesso ------------------------------------------------------------------

def test_issuer_cnpj_is_inside_the_key(make_access_key):
    """O CNPJ do emissor ocupa as posições 10 a 23 da chave."""
    assert issuer_cnpj(make_access_key()) == ISSUER_CNPJ


def test_key_with_letters_is_accepted(make_access_key):
    """Desde a versão 1.8.0.0 do portal a chave termina com letras (ex.: ...CGBU7)."""
    check_key(CERTIFICATE, make_access_key(with_letters=True))


@pytest.mark.parametrize("key", ["123", "a" * 50, "3304557" + " " * 43])
def test_key_out_of_format_is_refused_before_any_request(key):
    with pytest.raises(NfseApiError, match="fora do formato"):
        check_key(CERTIFICATE, key)


def test_key_of_another_issuer_is_refused(make_access_key):
    """Só consulta notas do próprio emissor: o certificado de uma empresa não pede notas de outra."""
    with pytest.raises(NfseApiError, match="nada consultado"):
        check_key(CERTIFICATE, make_access_key(cnpj=TAKER_CNPJ))


# --- Mensagens de erro da API -----------------------------------------------------------

@pytest.mark.parametrize("body", [
    {"erros": [{"Codigo": "E2401", "Descricao": "Chave de acesso não encontrada"}]},
    {"Erro": {"codigo": "E2401", "descricao": "Chave de acesso não encontrada"}},
])
def test_api_error_message_in_any_case(body):
    """A API responde em PascalCase ou camelCase conforme a rota: o código e a descrição aparecem."""
    raw = json.dumps(body).encode()
    assert error_message(404, raw) == "HTTP 404: E2401 Chave de acesso não encontrada"


def test_error_without_json():
    assert error_message(502, b"<html>Bad Gateway</html>") == "HTTP 502"


def test_hint_for_letter_key_on_the_old_api(make_access_key):
    """A API v1 da produção recusa chave com letras (E2406): a dica aponta a variável do .env."""
    raw = b'{"erros":[{"codigo":"E2406","descricao":"A chave de acesso consultada deve conter 50 numeros"}]}'
    assert "NFSE_API_URL_HOMOLOGACAO" in letter_key_hint(make_access_key(with_letters=True), 400, raw)
    assert letter_key_hint(make_access_key(), 400, raw) == ""  # chave só de dígitos: outro problema


# --- fetch_nfse_xml, com a resposta simulada --------------------------------------------

def test_fetch_decodes_the_xml(monkeypatch, make_access_key, make_nfse_xml):
    key = make_access_key()
    xml = make_nfse_xml(key)
    requested = fake_get(monkeypatch, {f"nfse/{key}": (200, api_body(xml))})
    assert fetch_nfse_xml(None, CERTIFICATE, key) == xml
    assert requested == [f"nfse/{key}"]


def test_fetch_refuses_the_xml_of_another_key(monkeypatch, make_access_key, make_nfse_xml):
    """Confere se o XML devolvido é mesmo o da chave pedida."""
    key = make_access_key(number=1)
    other = make_nfse_xml(make_access_key(number=2))
    fake_get(monkeypatch, {f"nfse/{key}": (200, api_body(other))})
    with pytest.raises(NfseApiError, match="não é o da chave"):
        fetch_nfse_xml(None, CERTIFICATE, key)


def test_fetch_with_invalid_body(monkeypatch, make_access_key):
    key = make_access_key()
    fake_get(monkeypatch, {f"nfse/{key}": (200, b'{"nfseXmlGZipB64": "isto nao e base64"}')})
    with pytest.raises(NfseApiError, match="sem um nfseXmlGZipB64 válido"):
        fetch_nfse_xml(None, CERTIFICATE, key)


def test_fetch_not_found(monkeypatch, make_access_key):
    key = make_access_key()
    raw = b'{"erros":[{"codigo":"E2401","descricao":"Chave de acesso nao encontrada"}]}'
    fake_get(monkeypatch, {f"nfse/{key}": (404, raw)})
    with pytest.raises(NfseApiError, match="HTTP 404: E2401"):
        fetch_nfse_xml(None, CERTIFICATE, key)


# --- Marca d'água: cancelada ou substituída ---------------------------------------------

def events(key, cancelled: int, replaced: int) -> dict:
    return {f"nfse/{key}/eventos/101101/1": (cancelled, b"{}"), f"nfse/{key}/eventos/105102/1": (replaced, b"{}")}


def test_cancelled_invoice(monkeypatch, make_access_key):
    key = make_access_key()
    fake_get(monkeypatch, events(key, cancelled=200, replaced=404))
    assert fetch_watermark(None, CERTIFICATE, key) == "CANCELADA"


def test_replaced_invoice(monkeypatch, make_access_key):
    key = make_access_key()
    fake_get(monkeypatch, events(key, cancelled=404, replaced=200))
    assert fetch_watermark(None, CERTIFICATE, key) == "SUBSTITUÍDA"


def test_active_invoice_has_no_watermark(monkeypatch, make_access_key):
    key = make_access_key()
    fake_get(monkeypatch, events(key, cancelled=404, replaced=404))
    assert fetch_watermark(None, CERTIFICATE, key) is None


def test_event_lookup_failure_is_an_error(monkeypatch, make_access_key):
    """Na dúvida, não gera: um PDF sem "CANCELADA" de uma nota cancelada é pior que nenhum."""
    key = make_access_key()
    fake_get(monkeypatch, events(key, cancelled=500, replaced=404))
    with pytest.raises(NfseApiError, match="consulta do evento 101101"):
        fetch_watermark(None, CERTIFICATE, key)


@pytest.mark.parametrize("lookup", [fetch_watermark, fetch_nfse_xml])
def test_key_of_another_issuer_makes_no_request(monkeypatch, make_access_key, lookup):
    """A chave de outro emissor é recusada antes de qualquer pedido à API."""
    requested = fake_get(monkeypatch, {})
    with pytest.raises(NfseApiError, match="nada consultado"):
        lookup(None, CERTIFICATE, make_access_key(cnpj=TAKER_CNPJ))
    assert requested == []


# --- Leitura e gravação do XML ----------------------------------------------------------

def test_read_key_and_filename(make_access_key, make_nfse_xml):
    key = make_access_key(with_letters=True)
    xml = make_nfse_xml(key, number="42", issuer="A/B SERVICOS LTDA", taker=None)
    assert read_access_key(xml) == key
    # "/" não vale em nome de arquivo no Windows; nota sem tomador também tem nome
    assert xml_filename(xml) == "NFSe 42 - A B SERVICOS LTDA x sem tomador"


def test_invalid_xml():
    with pytest.raises(NfseApiError, match="XML inválido"):
        read_access_key(b"<NFSe>")


def test_save_never_overwrites(tmp_path, make_access_key, make_nfse_xml):
    first = make_nfse_xml(make_access_key(number=1), number="7")
    same_number_other_note = make_nfse_xml(make_access_key(number=2), number="7")

    path = save_nfse_xml(first, tmp_path)
    assert path.name == "NFSe 7 - EMPRESA EXEMPLO LTDA x CLIENTE EXEMPLO SA.xml"
    assert save_nfse_xml(first, tmp_path) == path  # mesmo conteúdo: já estava salvo

    # Número repetido (ex.: homologação e produção) com outro conteúdo: vai para o nome da chave
    fallback = save_nfse_xml(same_number_other_note, tmp_path)
    assert fallback.name == f"NFSe {make_access_key(number=2)}.xml"
    assert path.read_bytes() == first


def test_saved_keys_come_from_the_content(tmp_path, make_access_key, make_nfse_xml):
    """O nome do arquivo pode ter sido mudado à mão: a chave é lida de dentro do XML."""
    key = make_access_key()
    (tmp_path / "renomeado.xml").write_bytes(make_nfse_xml(key))
    (tmp_path / "quebrado.xml").write_bytes(b"<nao e xml")
    assert saved_access_keys(tmp_path) == {key}
