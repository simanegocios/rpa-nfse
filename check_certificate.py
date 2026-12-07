"""Confere um certificado .pfx avulso, fora do mapa, sem abrir o navegador.

Abre o .pfx com a senha informada (a mesma rotina do main.py) e mostra o CNPJ
de dentro do certificado, o titular e a validade. Quando o nome do arquivo
segue o padrão <CNPJ>-<Razao-Social>.pfx, confere também se o CNPJ do nome
bate com o de dentro. Sai com código 1 se houver problema.

Uso:
    python check_certificate.py <caminho.pfx> [senha]

Sem a senha no argumento, ela é pedida no terminal, sem eco: assim ela não
fica no histórico do PowerShell.

Script de linha de comando; usa certificates.py (não lê o .env).
"""

import argparse
import getpass
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

from certificates import EXPIRY_WARNING_DAYS, open_certificate

# Padrão dos arquivos em certificados/; aceita o CNPJ alfanumérico
CNPJ_IN_NAME = re.compile(r"^([0-9A-Z]{14})-", re.IGNORECASE)


def main() -> None:
    parser = argparse.ArgumentParser(description="Confere senha, CNPJ e validade de um certificado .pfx.")
    parser.add_argument("pfx", type=Path, help="caminho do arquivo .pfx")
    parser.add_argument("senha", nargs="?", help="senha do .pfx (sem ela, é pedida no terminal)")
    args = parser.parse_args()

    if not args.pfx.is_file():
        raise SystemExit(f"Arquivo não encontrado: {args.pfx}")
    passphrase = args.senha if args.senha is not None else getpass.getpass("Senha do certificado: ")

    try:
        certificate = open_certificate(args.pfx, passphrase)
    except ValueError as error:
        raise SystemExit(f"PROBLEMA  {args.pfx.name}: {error}") from None

    now = datetime.now(timezone.utc)
    days = (certificate.not_after - now).days
    print(f"Arquivo:  {args.pfx}")
    print("Senha:    ok")
    print(f"CNPJ:     {certificate.cnpj}")
    print(f"Titular:  {certificate.holder}")
    print(f"Validade: {certificate.not_after:%d/%m/%Y %H:%M} UTC")

    problems = []
    name_match = CNPJ_IN_NAME.match(args.pfx.name)
    if name_match and name_match.group(1).upper() != certificate.cnpj:
        problems.append(f"o nome do arquivo traz o CNPJ {name_match.group(1)}, "
                        f"mas o certificado é do CNPJ {certificate.cnpj}")
    if certificate.not_after <= now:
        problems.append(f"o certificado venceu em {certificate.not_after:%d/%m/%Y}")

    if problems:
        for problem in problems:
            print(f"PROBLEMA  {problem}")
        sys.exit(1)
    if days < EXPIRY_WARNING_DAYS:
        print(f"VENCE EM BREVE  faltam {days} dias")
    else:
        print(f"OK  faltam {days} dias para vencer")


if __name__ == "__main__":
    main()
