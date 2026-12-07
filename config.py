"""Configurações do .env que não dependem do ambiente (homologação ou produção).

Carrega o .env uma vez e expõe as pastas e opções comuns a todos os scripts. Não
exige AMBIENTE nem as URLs do portal: por isso os scripts sem navegador
(check_certificates.py, rename_danfse.py) importam daqui e não do portal.py.
O que depende do ambiente (URLs, origem do certificado, login) fica em portal.py.

Importado por: main.py, portal.py, portal_session.py, check_emissions.py,
check_certificates.py, open_portal.py e rename_danfse.py.
Detalhes de cada variável: CLAUDE.md, seção "Configuração".
"""

import os
from pathlib import Path

from dotenv import load_dotenv

# Carrega as variáveis de ambiente do arquivo .env (certificado, senha, etc.)
load_dotenv()

# Emissão é definitiva: só clica em emitir com EMIT_NFSE=true no .env
EMIT_NFSE = os.environ.get("EMIT_NFSE", "false").strip().lower() == "true"
DANFSE_DIR = Path(os.environ.get("DANFSE_DIR", "./notas-emitidas"))
# Mapa CNPJ do emissor -> .pfx e senha (fora do Git, em certificados/)
CERTS_MAP_PATH = Path(os.environ.get("CERTS_MAP_PATH", "./certificados/certificados.json"))
# Planilha opcional com os dados fixos de cada emissor; vazio = só a planilha de notas
COMPANIES_PATH = os.environ.get("COMPANIES_PATH", "").strip() or None
