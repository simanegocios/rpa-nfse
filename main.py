import os
from pathlib import Path

from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

# Carrega as variáveis de ambiente do arquivo .env (certificado, senha, etc.)
load_dotenv()

# Origem que exige o certificado: apenas esquema + host, SEM caminho
CERT_ORIGIN = "https://certificado.producaorestrita.nfse.gov.br"
CERT_LOGIN_URL = f"{CERT_ORIGIN}/EmissorNacional/Certificado"


def open_context(browser, pfx_path: str, passphrase: str):
    # Cria um contexto isolado com o certificado A1; o Playwright o apresenta
    # no handshake TLS, então o seletor de certificados do Chrome não aparece
    return browser.new_context(
        client_certificates=[{
            "origin": CERT_ORIGIN,
            "pfxPath": str(Path(pfx_path).resolve()),
            "passphrase": passphrase,
        }],
        # ignore_https_errors=True,  # apenas se houver erro de cadeia ICP-Brasil
    )


with sync_playwright() as pw:
    browser = pw.chromium.launch(headless=False)
    context = open_context(browser, os.environ["CERT_PATH"], os.environ["CERT_PASSPHRASE"])
    page = context.new_page()

    # Vai direto para a rota de login por certificado (alternativa: abrir Login e clicar no botão)
    page.goto(CERT_LOGIN_URL)
    page.wait_for_load_state("networkidle")
    print(page.url, page.title())


    page.goto("https://www.producaorestrita.nfse.gov.br/EmissorNacional/DPS/Pessoas")
    context.close()
    browser.close()
