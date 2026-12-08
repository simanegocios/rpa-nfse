"""Configurações do .env que não dependem do ambiente (homologação ou produção).

Carrega o .env uma vez e expõe as pastas e opções comuns a todos os scripts. Não
exige AMBIENTE nem as URLs do portal: por isso os scripts sem navegador
(check_certificates.py, rename_danfse.py) importam daqui e não do portal.py.
O que depende do ambiente (URLs, origem do certificado, login) fica em portal.py.

environment() valida AMBIENTE só quando chamada (portal.py e nfse_api.py).

Importado por: main.py, portal.py, portal_session.py, check_emissions.py,
check_certificates.py, open_portal.py, rename_danfse.py, nfse_api.py e download_xml.py.
Detalhes de cada variável: CLAUDE.md, seção "Configuração".
"""

import os
from pathlib import Path

from dotenv import load_dotenv

# Carrega as variáveis de ambiente do arquivo .env (certificado, senha, etc.)
load_dotenv()

# Emissão é definitiva: só clica em emitir com EMIT_NFSE=true no .env
EMIT_NFSE = os.environ.get("EMIT_NFSE", "false").strip().lower() == "true"
# DANFSe pelo portal, com hCaptcha resolvido por uma pessoa; o padrão é gerar o PDF
# localmente a partir do XML da API (danfse_pdf.py), sem captcha
DANFSE_PORTAL = os.environ.get("DANFSE_PORTAL", "false").strip().lower() == "true"
DANFSE_DIR = Path(os.environ.get("DANFSE_DIR", "./notas-emitidas"))
# Mapa CNPJ do emissor -> .pfx e senha (fora do Git, em certificados/)
CERTS_MAP_PATH = Path(os.environ.get("CERTS_MAP_PATH", "./certificados/certificados.json"))
# Planilha opcional com os dados fixos de cada emissor; vazio = só a planilha de notas
COMPANIES_PATH = os.environ.get("COMPANIES_PATH", "").strip() or None

# Ambiente: AMBIENTE=homologacao ou producao; escolhe o sufixo das variáveis
# (ex.: CERT_ORIGIN_HOMOLOGACAO). Não é lido na importação, para os scripts que
# não dependem do ambiente continuarem funcionando sem ele
ENVIRONMENTS = {"homologacao": "HOMOLOGACAO", "producao": "PRODUCAO"}


def environment() -> tuple[str, str]:
    # Devolve (ambiente, sufixo das variáveis); valor inválido aborta quem chamou
    name = os.environ.get("AMBIENTE", "").strip().lower()
    if name not in ENVIRONMENTS:
        raise ValueError(f"AMBIENTE inválido no .env: {name!r} (use homologacao ou producao)")
    return name, ENVIRONMENTS[name]
