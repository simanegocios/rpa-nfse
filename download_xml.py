"""Baixa pela API, em lote, o XML das NFS-e do registro de emissões (só leitura).

Lê DANFSE_DIR/registro-de-nfse-emitidas-<ambiente>.xlsx, agrupa as chaves de
acesso por emissor, confere os certificados e baixa o XML das notas que ainda
não estão em DANFSE_DIR/xml/<ambiente>/ (pode rodar quantas vezes quiser).
Notas "a confirmar" ou sem chave são listadas para conferência no portal.
Com --pdf, gera também o DANFSe (danfse_pdf.py) de cada XML salvo que ainda não
tem PDF com o mesmo nome em DANFSE_DIR, sem captcha, com a marca d'água
CANCELADA ou SUBSTITUÍDA quando a nota tem o evento correspondente.
Com --chave, ignora o registro e baixa só as chaves informadas (de qualquer emissor
do mapa de certificados); com --pdf, gera o DANFSe só dessas notas.
Sai com código 1 se algum download ou PDF falhar.

Uso: download_xml.py [--cnpj CNPJ] [--limit N] [--pdf]
     download_xml.py --chave CHAVE [CHAVE ...] [--pdf]
"""

import argparse
import sys

from certificates import CertificateError, prepare_certificates
from config import CERTS_MAP_PATH, DANFSE_DIR
from danfse_pdf import save_danfse
from emission_log import EmissionLog
from invoices import parse_cnpj
from nfse_api import (ACCESS_KEY_RE, ENVIRONMENT, XML_DIR, NfseApiError, fetch_nfse_xml, fetch_watermark, issuer_cnpj,
                      read_access_key, save_nfse_xml, saved_access_keys, ssl_context)


def registry_keys(log_path, only_cnpj: str | None, limit: int | None) -> list[str] | None:
    # Chaves do registro que ainda não têm XML salvo; None se o registro não existe
    if not log_path.is_file():
        print(f"Registro não encontrado: {log_path}")
        return None
    print(f"Registro: {log_path}")
    saved = saved_access_keys()
    keys: list[str] = []
    without_key = []
    for row in EmissionLog(log_path).rows():
        if only_cnpj and row["issuer_cnpj"] != only_cnpj:
            continue
        key = str(row.get("access_key") or "").strip()
        if not key:
            without_key.append(row)
        elif key not in saved and key not in keys:
            keys.append(key)

    for row in without_key:
        print(f"SEM CHAVE ({row.get('status') or 'sem situação'}): {row['issuer_cnpj']} | competência "
              f"{row['competence_date']} | tomador {row['taker_document'] or row['foreign_taker']}: confira no portal")
    if limit is not None:
        keys = keys[:limit]
    print(f"{len(saved)} XML(s) já salvo(s); {len(keys)} a baixar")
    return keys


def download(keys: list[str]) -> int:
    # Baixa os XMLs das chaves, um certificado por emissor; devolve o número de falhas.
    # O certificado vem do CNPJ da chave, que é o que a API confere
    pending = [(issuer_cnpj(key), key) for key in keys]
    if not pending:
        return 0

    cnpjs = list(dict.fromkeys(cnpj for cnpj, _ in pending))
    try:
        certificates = prepare_certificates(CERTS_MAP_PATH, cnpjs)
    except CertificateError as error:
        print(error)
        return len(pending)

    failures = 0
    for cnpj in cnpjs:
        certificate = certificates[cnpj]
        print(f"--- Emissor: {certificate.holder} ({cnpj})")
        context = ssl_context(certificate)
        for key in (key for issuer, key in pending if issuer == cnpj):
            try:
                path = save_nfse_xml(fetch_nfse_xml(context, certificate, key))
                print(f"OK {key} -> {path.name}")
            except NfseApiError as error:
                failures += 1
                print(f"FALHOU {key}: {error}")
    print(f"XML: {len(pending) - failures} baixado(s), {failures} falha(s)")
    return failures


def generate_pdfs(only_cnpj: str | None, only_keys: set[str] | None = None) -> int:
    # DANFSe de cada XML salvo sem PDF de mesmo nome; devolve o número de falhas.
    # only_keys (--chave) limita às notas pedidas. Antes de gerar, consulta os eventos
    # da nota (cancelamento, substituição) para a marca d'água: o XML não os mostra
    to_generate: dict[str, list[tuple[str, bytes, str]]] = {}
    failures = 0
    for xml_path in sorted(XML_DIR.glob("*.xml")):
        try:
            xml = xml_path.read_bytes()
            key = read_access_key(xml)
        except (NfseApiError, OSError) as error:
            failures += 1
            print(f"FALHOU a leitura de {xml_path.name}: {error}")
            continue
        if only_cnpj and issuer_cnpj(key) != only_cnpj:
            continue
        if only_keys is not None and key not in only_keys:
            continue
        if (DANFSE_DIR / f"{xml_path.stem}.pdf").exists():
            if only_keys is not None:
                print(f"DANFSe já existe, mantido: {xml_path.stem}.pdf")
            continue
        to_generate.setdefault(issuer_cnpj(key), []).append((key, xml, xml_path.stem))
    if not to_generate:
        print(f"DANFSe: 0 gerado(s), {failures} falha(s)")
        return failures

    try:
        certificates = prepare_certificates(CERTS_MAP_PATH, list(to_generate))
    except CertificateError as error:
        print(error)
        return failures + sum(len(items) for items in to_generate.values())

    generated = 0
    for cnpj, items in to_generate.items():
        certificate = certificates[cnpj]
        context = ssl_context(certificate)
        for key, xml, name in items:
            try:
                # Sem a consulta dos eventos não gera: um PDF sem "CANCELADA" de uma
                # nota cancelada seria pior que nenhum
                watermark = fetch_watermark(context, certificate, key)
                path = save_danfse(xml, DANFSE_DIR, name, watermark)
            except Exception as error:
                failures += 1
                print(f"FALHOU o DANFSe de {name}: {error}")
                continue
            if path:
                generated += 1
                print(f"DANFSe gerado: {path.name}" + (f" ({watermark})" if watermark else ""))
    print(f"DANFSe: {generated} gerado(s), {failures} falha(s)")
    return failures


def main() -> int:
    parser = argparse.ArgumentParser(description="Baixa pela API o XML das NFS-e do registro de emissões.")
    parser.add_argument("--cnpj", help="só as notas deste emissor")
    parser.add_argument("--limit", type=int, help="baixa no máximo N notas")
    parser.add_argument("--pdf", action="store_true", help="gera também o DANFSe dos XMLs sem PDF")
    parser.add_argument("--chave", nargs="+", metavar="CHAVE",
                        help="baixa só estas chaves de acesso, sem ler o registro")
    args = parser.parse_args()
    if args.chave and (args.cnpj or args.limit is not None):
        parser.error("--chave não combina com --cnpj nem com --limit")
    only_cnpj = parse_cnpj(args.cnpj) if args.cnpj else None
    print(f"Ambiente: {ENVIRONMENT} | Destino: {XML_DIR}")

    if args.chave:
        keys = list(dict.fromkeys(key.strip().upper() for key in args.chave))
        invalid = [key for key in keys if not ACCESS_KEY_RE.fullmatch(key)]
        if invalid:
            parser.error(f"chave de acesso fora do formato (50 letras maiúsculas ou dígitos): {', '.join(invalid)}")
        # Baixa de novo mesmo se já estiver salvo: save_nfse_xml não duplica nem sobrescreve
        failures = download(keys)
        if args.pdf:
            failures += generate_pdfs(None, set(keys))
        return 1 if failures else 0

    keys = registry_keys(DANFSE_DIR / f"registro-de-nfse-emitidas-{ENVIRONMENT}.xlsx", only_cnpj, args.limit)
    if keys is None:
        return 1
    failures = download(keys)
    if args.pdf:
        failures += generate_pdfs(only_cnpj)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
