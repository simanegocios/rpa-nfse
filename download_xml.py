"""Baixa pela API, em lote, o XML das NFS-e do registro de emissões (só leitura).

Lê DANFSE_DIR/registro-de-nfse-emitidas-<ambiente>.xlsx, agrupa as chaves de
acesso por emissor, confere os certificados e baixa o XML das notas que ainda
não estão em DANFSE_DIR/xml/<ambiente>/ (pode rodar quantas vezes quiser).
Notas "a confirmar" ou sem chave são listadas para conferência no portal.
Com --pdf, gera também o DANFSe (danfse_pdf.py) de cada XML salvo que ainda não
tem PDF com o mesmo nome em DANFSE_DIR, sem captcha.
Sai com código 1 se algum download ou PDF falhar.

Uso: download_xml.py [--cnpj CNPJ] [--limit N] [--pdf]
"""

import argparse
import sys

from certificates import CertificateError, prepare_certificates
from config import CERTS_MAP_PATH, DANFSE_DIR
from danfse_pdf import save_danfse
from emission_log import EmissionLog
from invoices import parse_cnpj
from nfse_api import (ENVIRONMENT, XML_DIR, NfseApiError, fetch_nfse_xml, issuer_cnpj, read_access_key,
                      save_nfse_xml, saved_access_keys, ssl_context)


def download(log_path, only_cnpj: str | None, limit: int | None) -> int:
    # Baixa os XMLs que faltam; devolve o número de falhas
    saved = saved_access_keys()
    keys_by_issuer: dict[str, list[str]] = {}
    without_key = []
    for row in EmissionLog(log_path).rows():
        if only_cnpj and row["issuer_cnpj"] != only_cnpj:
            continue
        key = str(row.get("access_key") or "").strip()
        if not key:
            without_key.append(row)
        elif key not in saved:
            # O certificado vem do CNPJ da chave, que é o que a API confere
            keys_by_issuer.setdefault(issuer_cnpj(key), []).append(key)

    for row in without_key:
        print(f"SEM CHAVE ({row.get('status') or 'sem situação'}): {row['issuer_cnpj']} | competência "
              f"{row['competence_date']} | tomador {row['taker_document'] or row['foreign_taker']}: confira no portal")

    pending = [(cnpj, key) for cnpj, keys in keys_by_issuer.items() for key in keys]
    if limit is not None:
        pending = pending[:limit]
    print(f"{len(saved)} XML(s) já salvo(s); {len(pending)} a baixar")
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


def generate_pdfs(only_cnpj: str | None) -> int:
    # DANFSe de cada XML salvo sem PDF de mesmo nome; devolve o número de falhas
    generated = failures = 0
    for xml_path in sorted(XML_DIR.glob("*.xml")):
        try:
            xml = xml_path.read_bytes()
            if only_cnpj and issuer_cnpj(read_access_key(xml)) != only_cnpj:
                continue
            path = save_danfse(xml, DANFSE_DIR, xml_path.stem)
        except Exception as error:
            failures += 1
            print(f"FALHOU o DANFSe de {xml_path.name}: {error}")
            continue
        if path:
            generated += 1
            print(f"DANFSe gerado: {path.name}")
    print(f"DANFSe: {generated} gerado(s), {failures} falha(s)")
    return failures


def main() -> int:
    parser = argparse.ArgumentParser(description="Baixa pela API o XML das NFS-e do registro de emissões.")
    parser.add_argument("--cnpj", help="só as notas deste emissor")
    parser.add_argument("--limit", type=int, help="baixa no máximo N notas")
    parser.add_argument("--pdf", action="store_true", help="gera também o DANFSe dos XMLs sem PDF")
    args = parser.parse_args()
    only_cnpj = parse_cnpj(args.cnpj) if args.cnpj else None

    log_path = DANFSE_DIR / f"registro-de-nfse-emitidas-{ENVIRONMENT}.xlsx"
    if not log_path.is_file():
        print(f"Registro não encontrado: {log_path}")
        return 1
    print(f"Ambiente: {ENVIRONMENT} | Registro: {log_path} | Destino: {XML_DIR}")

    failures = download(log_path, only_cnpj, args.limit)
    if args.pdf:
        failures += generate_pdfs(only_cnpj)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
