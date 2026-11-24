"""Confere todos os certificados do mapa, sem abrir o navegador.

Para cada entrada do certificados.json, confere se o arquivo .pfx existe, se
abre com a senha, se o CNPJ de dentro do certificado bate com a chave do mapa
e se o certificado está na validade. Mostra uma linha por certificado e um
resumo no final. Só lê: nada é gravado e as senhas não aparecem no console.
Sai com código 1 se algum certificado tiver problema.
"""

import os
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

from dotenv import load_dotenv

from certificates import EXPIRY_WARNING_DAYS, CertificateError, open_certificate, read_certificate_map

load_dotenv()
# Mesmo padrão do main.py; importar do main exigiria AMBIENTE e as URLs do portal
CERTS_MAP_PATH = Path(os.environ.get("CERTS_MAP_PATH", "./certificados/certificados.json"))

OK, EXPIRING, PROBLEM = "OK", "VENCE EM BREVE", "PROBLEMA"


def check_all(map_path: Path) -> list[tuple[str, str, str]]:
    # Devolve (situação, CNPJ, detalhe) de cada entrada do mapa, na ordem do
    # nome do arquivo, com os erros do próprio mapa (arquivo ausente etc.) no fim
    certificate_map, map_errors = read_certificate_map(map_path)
    now = datetime.now(timezone.utc)
    results = []
    for cnpj, (pfx_path, passphrase) in sorted(certificate_map.items(), key=lambda item: item[1][0].name):
        try:
            certificate = open_certificate(pfx_path, passphrase)
        except ValueError as error:
            results.append((PROBLEM, cnpj, f"{pfx_path.name}: {error}"))
            continue
        expiry = f"{certificate.holder}, válido até {certificate.not_after:%d/%m/%Y}"
        if certificate.cnpj != cnpj:
            results.append((PROBLEM, cnpj, f"{pfx_path.name} pertence ao CNPJ {certificate.cnpj} ({certificate.holder})"))
        elif certificate.not_after <= now:
            results.append((PROBLEM, cnpj, f"{certificate.holder}, venceu em {certificate.not_after:%d/%m/%Y}"))
        elif certificate.not_after - now < timedelta(days=EXPIRY_WARNING_DAYS):
            days = (certificate.not_after - now).days
            results.append((EXPIRING, cnpj, f"{expiry} (faltam {days} dias)"))
        else:
            results.append((OK, cnpj, expiry))
    for error in map_errors:
        key, _, detail = error.partition(": ")
        results.append((PROBLEM, key, detail))
    return results


def main() -> None:
    print(f"Mapa: {CERTS_MAP_PATH}")
    try:
        results = check_all(CERTS_MAP_PATH)
    except CertificateError as error:
        raise SystemExit(str(error)) from None

    width = max(len(status) for status in (OK, EXPIRING, PROBLEM))
    for status, cnpj, detail in results:
        print(f"{status:<{width}}  {cnpj}  {detail}")

    counts = {status: sum(1 for result in results if result[0] == status) for status in (OK, EXPIRING, PROBLEM)}
    print(f"\n{len(results)} certificado(s): {counts[OK]} ok, "
          f"{counts[EXPIRING]} vencendo em menos de {EXPIRY_WARNING_DAYS} dias, {counts[PROBLEM]} com problema")
    if counts[PROBLEM]:
        sys.exit(1)


if __name__ == "__main__":
    main()
