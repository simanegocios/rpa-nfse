"""Ambiente do Emissor Nacional e login com o certificado A1.

Lê AMBIENTE (homologacao ou producao) e as variáveis com o sufixo do ambiente
(CERT_ORIGIN_*), e entrega o contexto do navegador com o certificado
(open_context) e o login (login). Um AMBIENTE inválido aborta na importação.
Os helpers de preenchimento do formulário (Chosen, select2, radios) ficam no
main.py, que é quem os usa.

Importado por: main.py, portal_session.py e check_emissions.py.
"""

import os

from playwright.sync_api import Browser, Page

import config  # noqa: F401  (carrega o .env antes de ler as variáveis abaixo)
from certificates import Certificate

# Ambiente do portal: AMBIENTE=homologacao ou producao no .env; escolhe o
# sufixo das variáveis (ex.: CERT_ORIGIN_HOMOLOGACAO ou CERT_ORIGIN_PRODUCAO)
ENVIRONMENTS = {"homologacao": "HOMOLOGACAO", "producao": "PRODUCAO"}
ENVIRONMENT = os.environ.get("AMBIENTE", "").strip().lower()
if ENVIRONMENT not in ENVIRONMENTS:
    raise ValueError(f"AMBIENTE inválido no .env: {ENVIRONMENT!r} (use homologacao ou producao)")
ENV_SUFFIX = ENVIRONMENTS[ENVIRONMENT]

# Origem que exige o certificado: apenas esquema + host, SEM caminho
CERT_ORIGIN = os.environ[f"CERT_ORIGIN_{ENV_SUFFIX}"]
CERT_LOGIN_URL = f"{CERT_ORIGIN}/EmissorNacional/Certificado"


def open_context(browser: Browser, certificate: Certificate):
    # Cria um contexto isolado com o certificado A1; o Playwright o apresenta
    # no handshake TLS, então o seletor de certificados do Chrome não aparece.
    # Só cabe um certificado por origem, por isso há um contexto por emissor
    return browser.new_context(
        client_certificates=[{
            "origin": CERT_ORIGIN,
            "pfx": certificate.pfx,
            "passphrase": certificate.passphrase,
        }],
        # ignore_https_errors=True,  # apenas se houver erro de cadeia ICP-Brasil
    )


def login(page: Page):
    # Vai direto para a rota de login por certificado (alternativa: abrir Login e clicar no botão)
    page.goto(CERT_LOGIN_URL)
    page.wait_for_load_state("networkidle")
    print(page.url, page.title())
