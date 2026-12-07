"""Mapa CNPJ -> certificado A1 (.pfx) e conferência dos certificados, sem navegador.

load_certificate_map / read_certificate_map leem o certificados.json;
open_certificate abre o .pfx, lê CNPJ, titular e validade e o recriptografa em
AES na memória (para o Playwright aceitar .pfx legados); prepare_certificates
confere os emissores de uma execução antes de abrir o navegador.

Importado por: main.py, portal.py, portal_session.py, check_emissions.py,
check_certificates.py e check_certificate.py.
"""

import json
import re
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from pathlib import Path

from cryptography import x509
from cryptography.hazmat.primitives.hashes import SHA256
from cryptography.hazmat.primitives.serialization import PrivateFormat, pkcs12
from cryptography.x509.oid import NameOID, ObjectIdentifier

from invoices import parse_cnpj

# OID do CNPJ no SubjectAltName (otherName) dos certificados e-CNPJ da ICP-Brasil
ICP_BRASIL_CNPJ_OID = ObjectIdentifier("2.16.76.1.3.3")
# Certificado A1 vence em 1 ano: avisa quando faltar menos que isso
EXPIRY_WARNING_DAYS = 30


class CertificateError(ValueError):
    # Problemas no mapa ou nos certificados, encontrados antes de abrir o navegador
    pass


@dataclass
class Certificate:
    cnpj: str
    path: Path
    holder: str  # razão social do CN, sem o ":CNPJ"
    not_after: datetime
    pfx: bytes  # .pfx recriptografado em AES, pronto para o Playwright
    passphrase: str


def load_certificate_map(path: Path) -> dict[str, tuple[Path, str]]:
    # Lê o mapa {"<cnpj>": {"pfx": "arquivo.pfx", "passphrase": "..."}}; o caminho
    # do .pfx é relativo à pasta do JSON. Qualquer entrada com problema aborta
    certificates, errors = read_certificate_map(path)
    if errors:
        raise CertificateError(f"Erros no mapa de certificados ({path}):\n- " + "\n- ".join(errors))
    return certificates


def read_certificate_map(path: Path) -> tuple[dict[str, tuple[Path, str]], list[str]]:
    # Como load_certificate_map, mas devolve as entradas boas e os erros em vez
    # de abortar, para o check_certificates.py listar a situação de todas.
    # Só o JSON ausente ou inválido levanta CertificateError
    try:
        entries = json.loads(path.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        raise CertificateError(f"Mapa de certificados não encontrado: {path}") from None
    except json.JSONDecodeError as error:
        raise CertificateError(f"Mapa de certificados inválido ({path}): {error}") from None

    certificates, errors = {}, []
    for key, entry in entries.items():
        try:
            cnpj = parse_cnpj(key)
        except ValueError as error:
            errors.append(f"{key}: {error}")
            continue
        if not isinstance(entry, dict) or not entry.get("pfx") or "passphrase" not in entry:
            errors.append(f"{key}: informe \"pfx\" e \"passphrase\"")
            continue
        pfx_path = (path.parent / entry["pfx"]).resolve()
        if not pfx_path.is_file():
            errors.append(f"{key}: arquivo não encontrado: {pfx_path}")
            continue
        certificates[cnpj] = (pfx_path, str(entry["passphrase"]))
    return certificates, errors


def der_content(data: bytes) -> bytes:
    # Extrai o conteúdo de um valor DER (tag + tamanho + conteúdo); desembrulha
    # as tags de contexto ([0] EXPLICIT) até chegar ao valor em si
    while data:
        tag, length = data[0], data[1]
        offset = 2
        if length & 0x80:
            size = length & 0x7F
            length = int.from_bytes(data[2:2 + size], "big")
            offset += size
        content = data[offset:offset + length]
        if tag != 0xA0:
            return content
        data = content
    return data


def read_cnpj(cert: x509.Certificate) -> str:
    # CNPJ "oficial" no otherName 2.16.76.1.3.3 do SubjectAltName; o CN no
    # formato "RAZAO SOCIAL:CNPJ" é a segunda fonte. Se as duas divergirem, falha
    from_san = None
    try:
        san = cert.extensions.get_extension_for_class(x509.SubjectAlternativeName).value
        for other_name in san.get_values_for_type(x509.OtherName):
            if other_name.type_id == ICP_BRASIL_CNPJ_OID:
                text = der_content(other_name.value).decode("ascii", errors="ignore").upper()
                match = re.search(r"[0-9A-Z]{12}[0-9]{2}", text)
                from_san = match.group() if match else None
    except x509.ExtensionNotFound:
        pass

    common_name = holder_and_cnpj(cert)[1]
    if from_san and common_name and from_san != common_name:
        raise ValueError(f"CNPJ do SubjectAltName ({from_san}) diferente do CN ({common_name})")
    if not (from_san or common_name):
        raise ValueError("CNPJ não encontrado no certificado (SubjectAltName nem CN)")
    return from_san or common_name


def holder_and_cnpj(cert: x509.Certificate) -> tuple[str, str | None]:
    # Separa o CN "RAZAO SOCIAL LTDA:12345678000199" em razão social e CNPJ
    names = cert.subject.get_attributes_for_oid(NameOID.COMMON_NAME)
    common_name = str(names[0].value) if names else ""
    holder, sep, cnpj = common_name.rpartition(":")
    if sep and re.fullmatch(r"[0-9A-Z]{12}[0-9]{2}", cnpj.strip().upper()):
        return holder.strip(), cnpj.strip().upper()
    return common_name, None


def open_certificate(path: Path, passphrase: str) -> Certificate:
    # A cryptography abre .pfx legados (RC2/3DES) que o OpenSSL 3 do Playwright
    # recusa; o certificado é recriptografado em AES só na memória, sem gravar
    # a chave em disco
    try:
        loaded = pkcs12.load_pkcs12(path.read_bytes(), passphrase.encode())
    except ValueError:
        raise ValueError("senha incorreta ou arquivo .pfx inválido") from None
    if loaded.key is None or loaded.cert is None:
        raise ValueError("o .pfx não contém a chave privada e o certificado")
    cert = loaded.cert.certificate
    encryption = (
        PrivateFormat.PKCS12.encryption_builder()
        .kdf_rounds(50_000)
        .key_cert_algorithm(pkcs12.PBES.PBESv2SHA256AndAES256CBC)
        .hmac_hash(SHA256())
        .build(passphrase.encode())
    )
    pfx = pkcs12.serialize_key_and_certificates(
        loaded.cert.friendly_name,
        loaded.key,
        cert,
        [extra.certificate for extra in loaded.additional_certs] or None,
        encryption,
    )
    return Certificate(
        cnpj=read_cnpj(cert),
        path=path,
        holder=holder_and_cnpj(cert)[0],
        not_after=cert.not_valid_after_utc,
        pfx=pfx,
        passphrase=passphrase,
    )


def prepare_certificates(map_path: Path, cnpjs: list[str]) -> dict[str, Certificate]:
    # Abre uma vez, no início, só os certificados dos emissores da planilha e
    # confere CNPJ e validade; junta todos os problemas numa única mensagem
    certificate_map = load_certificate_map(map_path)
    now = datetime.now(timezone.utc)
    certificates, errors = {}, []
    for cnpj in cnpjs:
        if cnpj not in certificate_map:
            errors.append(f"{cnpj}: CNPJ da planilha sem certificado no mapa ({map_path})")
            continue
        pfx_path, passphrase = certificate_map[cnpj]
        try:
            certificate = open_certificate(pfx_path, passphrase)
        except ValueError as error:
            errors.append(f"{cnpj}: {pfx_path.name}: {error}")
            continue
        if certificate.cnpj != cnpj:
            errors.append(f"{cnpj}: {pfx_path.name} pertence ao CNPJ {certificate.cnpj} ({certificate.holder})")
            continue
        if certificate.not_after <= now:
            errors.append(f"{cnpj}: {pfx_path.name} venceu em {certificate.not_after:%d/%m/%Y}")
            continue
        if certificate.not_after - now < timedelta(days=EXPIRY_WARNING_DAYS):
            print(f"AVISO: o certificado de {certificate.holder} ({cnpj}) vence em {certificate.not_after:%d/%m/%Y}")
        certificates[cnpj] = certificate
    if errors:
        raise CertificateError("Problemas nos certificados:\n- " + "\n- ".join(errors))
    return certificates
