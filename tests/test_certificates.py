"""Testes da conferência dos certificados A1 (certificates.py).

Os certificados são gerados dentro do teste (autoassinados, com dados fictícios), no
mesmo formato do ICP-Brasil: o CNPJ fica no SubjectAltName (otherName 2.16.76.1.3.3) e
no CN "RAZAO SOCIAL:CNPJ". Nenhum certificado real nem senha real é usado.

Tudo isso roda antes de abrir o navegador: um certificado errado ou vencido para o
script sem emitir nada, com todos os problemas numa mensagem só.
"""

import json
from datetime import datetime, timedelta, timezone

import pytest
from cryptography import x509
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import ec
from cryptography.hazmat.primitives.serialization import BestAvailableEncryption, PrivateFormat, pkcs12
from cryptography.x509.oid import NameOID

from certificates import (
    ICP_BRASIL_CNPJ_OID, CertificateError, open_certificate, prepare_certificates, read_certificate_map,
)
from conftest import ISSUER_CNPJ

PASSWORD = "senha-de-teste"
OTHER_CNPJ = "01685053000156"


def make_pfx(path, cnpj_in_san: str | None = ISSUER_CNPJ, common_name: str = f"EMPRESA EXEMPLO LTDA:{ISSUER_CNPJ}",
             valid_for: timedelta = timedelta(days=365), legacy: bool = False, password: str = PASSWORD):
    # Gera um .pfx autoassinado. valid_for negativo = certificado já vencido.
    # legacy=True usa 3DES, a criptografia antiga de muitos A1 que o Playwright recusa
    key = ec.generate_private_key(ec.SECP256R1())
    name = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, common_name)])
    now = datetime.now(timezone.utc)
    not_after = now + valid_for
    builder = (
        x509.CertificateBuilder()
        .subject_name(name).issuer_name(name).public_key(key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(min(now, not_after) - timedelta(days=1)).not_valid_after(not_after)
    )
    if cnpj_in_san:
        # otherName do ICP-Brasil: OCTET STRING (tag 0x04) com os 14 caracteres do CNPJ
        value = b"\x04" + bytes([len(cnpj_in_san)]) + cnpj_in_san.encode()
        builder = builder.add_extension(
            x509.SubjectAlternativeName([x509.OtherName(ICP_BRASIL_CNPJ_OID, value)]), critical=False)
    cert = builder.sign(key, hashes.SHA256())
    if legacy:
        encryption = (PrivateFormat.PKCS12.encryption_builder()
                      .key_cert_algorithm(pkcs12.PBES.PBESv1SHA1And3KeyTripleDESCBC)
                      .hmac_hash(hashes.SHA1()).build(password.encode()))
    else:
        encryption = BestAvailableEncryption(password.encode())
    path.write_bytes(pkcs12.serialize_key_and_certificates(b"teste", key, cert, None, encryption))
    return path


def write_map(folder, entries: dict) -> object:
    path = folder / "certificados.json"
    path.write_text(json.dumps(entries), encoding="utf-8")
    return path


# --- Abrir um certificado ---------------------------------------------------------------

def test_reads_cnpj_and_holder(tmp_path):
    certificate = open_certificate(make_pfx(tmp_path / "a1.pfx"), PASSWORD)
    assert certificate.cnpj == ISSUER_CNPJ
    assert certificate.holder == "EMPRESA EXEMPLO LTDA"


def test_legacy_pfx_is_reencrypted_in_memory(tmp_path):
    """.pfx com 3DES abre e volta recriptografado em AES, só na memória.

    O arquivo original não é alterado, e o Playwright recebe os bytes novos.
    """
    path = make_pfx(tmp_path / "legado.pfx", legacy=True)
    original = path.read_bytes()
    certificate = open_certificate(path, PASSWORD)
    assert path.read_bytes() == original
    assert certificate.pfx != original
    reopened = pkcs12.load_pkcs12(certificate.pfx, PASSWORD.encode())
    assert reopened.cert.certificate.subject == pkcs12.load_pkcs12(original, PASSWORD.encode()).cert.certificate.subject


def test_cnpj_from_common_name_when_there_is_no_san(tmp_path):
    certificate = open_certificate(make_pfx(tmp_path / "a1.pfx", cnpj_in_san=None), PASSWORD)
    assert certificate.cnpj == ISSUER_CNPJ


def test_san_and_common_name_must_agree(tmp_path):
    path = make_pfx(tmp_path / "a1.pfx", cnpj_in_san=OTHER_CNPJ)
    with pytest.raises(ValueError, match="diferente do CN"):
        open_certificate(path, PASSWORD)


def test_certificate_without_cnpj(tmp_path):
    path = make_pfx(tmp_path / "a1.pfx", cnpj_in_san=None, common_name="PESSOA SEM CNPJ")
    with pytest.raises(ValueError, match="CNPJ não encontrado"):
        open_certificate(path, PASSWORD)


def test_wrong_password(tmp_path):
    path = make_pfx(tmp_path / "a1.pfx")
    with pytest.raises(ValueError, match="senha incorreta"):
        open_certificate(path, "outra-senha")


# --- O mapa de certificados (certificados.json) -----------------------------------------

def test_map_paths_are_relative_to_the_json(tmp_path):
    (tmp_path / "a1").mkdir()
    make_pfx(tmp_path / "a1" / "empresa.pfx")
    map_path = write_map(tmp_path, {"11.222.333/0001-81": {"pfx": "a1/empresa.pfx", "passphrase": PASSWORD}})
    certificates, errors = read_certificate_map(map_path)
    assert errors == []
    assert certificates[ISSUER_CNPJ][0] == (tmp_path / "a1" / "empresa.pfx").resolve()


def test_map_lists_every_bad_entry(tmp_path):
    """O check_certificates.py lista a situação de todos: as entradas boas e cada erro."""
    make_pfx(tmp_path / "boa.pfx")
    map_path = write_map(tmp_path, {
        ISSUER_CNPJ: {"pfx": "boa.pfx", "passphrase": PASSWORD},
        OTHER_CNPJ: {"pfx": "nao-existe.pfx", "passphrase": PASSWORD},
        "52998224725000": {"pfx": "boa.pfx", "passphrase": PASSWORD},
        "11444777000161": {"pfx": "boa.pfx"},
    })
    certificates, errors = read_certificate_map(map_path)
    assert list(certificates) == [ISSUER_CNPJ]
    assert len(errors) == 3
    assert any("arquivo não encontrado" in error for error in errors)
    assert any("CNPJ inválido" in error for error in errors)
    assert any('informe "pfx" e "passphrase"' in error for error in errors)


def test_missing_or_invalid_map(tmp_path):
    with pytest.raises(CertificateError, match="não encontrado"):
        read_certificate_map(tmp_path / "certificados.json")
    (tmp_path / "certificados.json").write_text("{ isto não é json", encoding="utf-8")
    with pytest.raises(CertificateError, match="inválido"):
        read_certificate_map(tmp_path / "certificados.json")


# --- prepare_certificates: a conferência antes de abrir o navegador ---------------------

def test_prepare_returns_the_certificates_of_the_spreadsheet(tmp_path):
    make_pfx(tmp_path / "empresa.pfx")
    map_path = write_map(tmp_path, {ISSUER_CNPJ: {"pfx": "empresa.pfx", "passphrase": PASSWORD}})
    certificates = prepare_certificates(map_path, [ISSUER_CNPJ])
    assert certificates[ISSUER_CNPJ].cnpj == ISSUER_CNPJ


def test_certificate_of_another_company(tmp_path):
    """O .pfx trocado no mapa faria o login com a empresa errada."""
    make_pfx(tmp_path / "outra.pfx", cnpj_in_san=OTHER_CNPJ, common_name=f"OUTRA EMPRESA SA:{OTHER_CNPJ}")
    map_path = write_map(tmp_path, {ISSUER_CNPJ: {"pfx": "outra.pfx", "passphrase": PASSWORD}})
    with pytest.raises(CertificateError, match=f"pertence ao CNPJ {OTHER_CNPJ}"):
        prepare_certificates(map_path, [ISSUER_CNPJ])


def test_expired_certificate(tmp_path):
    make_pfx(tmp_path / "vencido.pfx", valid_for=timedelta(days=-2))
    map_path = write_map(tmp_path, {ISSUER_CNPJ: {"pfx": "vencido.pfx", "passphrase": PASSWORD}})
    with pytest.raises(CertificateError, match="venceu em"):
        prepare_certificates(map_path, [ISSUER_CNPJ])


def test_certificate_close_to_expiry_only_warns(tmp_path, capsys):
    make_pfx(tmp_path / "quase.pfx", valid_for=timedelta(days=10))
    map_path = write_map(tmp_path, {ISSUER_CNPJ: {"pfx": "quase.pfx", "passphrase": PASSWORD}})
    assert ISSUER_CNPJ in prepare_certificates(map_path, [ISSUER_CNPJ])
    assert "AVISO" in capsys.readouterr().out


def test_all_problems_in_a_single_message(tmp_path):
    """Com várias empresas na planilha, a pessoa vê todos os problemas de uma vez."""
    make_pfx(tmp_path / "vencido.pfx", valid_for=timedelta(days=-2))
    map_path = write_map(tmp_path, {ISSUER_CNPJ: {"pfx": "vencido.pfx", "passphrase": PASSWORD}})
    with pytest.raises(CertificateError) as error:
        prepare_certificates(map_path, [ISSUER_CNPJ, OTHER_CNPJ])
    assert "venceu em" in str(error.value)
    assert f"{OTHER_CNPJ}: CNPJ da planilha sem certificado no mapa" in str(error.value)
