import sys

from playwright.sync_api import sync_playwright

from certificates import load_certificate_map, prepare_certificates
from invoices import parse_cnpj
from main import CERTS_MAP_PATH, ENVIRONMENT, login, open_context


def choose_cnpj() -> str:
    # Lista os certificados pelo nome do arquivo (<CNPJ>-<Razao-Social>.pfx), sem
    # abrir os .pfx: só o escolhido é conferido depois
    entries = sorted(load_certificate_map(CERTS_MAP_PATH).items(), key=lambda entry: entry[1][0].name)
    if not entries:
        raise SystemExit(f"Nenhum certificado no mapa: {CERTS_MAP_PATH}")
    for number, (cnpj, (pfx_path, _)) in enumerate(entries, start=1):
        print(f"{number}. {cnpj} ({pfx_path.name})")
    while True:
        answer = input("Número do certificado: ").strip()
        if answer.isdigit() and 1 <= int(answer) <= len(entries):
            return entries[int(answer) - 1][0]
        print(f"Digite um número de 1 a {len(entries)}.")


def main():
    # O CNPJ pode vir na linha de comando; sem ele, o script pergunta
    cnpj = parse_cnpj(sys.argv[1]) if len(sys.argv) > 1 else choose_cnpj()
    certificate = prepare_certificates(CERTS_MAP_PATH, [cnpj])[cnpj]
    print(f"Ambiente: {ENVIRONMENT} | Emissor: {certificate.holder} ({cnpj})")

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=False)
        context = open_context(browser, certificate)
        page = context.new_page()
        login(page)
        # Abre o Inspector já logado: clique em "Record" para gravar os passos e
        # em "Resume" para encerrar. As ações feitas na janela valem de verdade
        print('Clique em "Record" no Inspector para gravar e em "Resume" para encerrar.')
        page.pause()
        context.close()
        browser.close()


if __name__ == "__main__":
    main()
