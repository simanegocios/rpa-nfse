"""Sessão interativa no Emissor Nacional, compartilhada pelos scripts auxiliares.

Escolhe o certificado (menu ou CNPJ no argumento), confere o .pfx, abre o
navegador já logado e, se pedido, salva os downloads numa pasta definitiva.
Fica fora do main.py (fluxo de emissão) e do certificates.py (sem navegador).

Importado por: open_portal.py e record_session.py.
"""

from contextlib import contextmanager
from pathlib import Path
from typing import Iterator

from playwright.sync_api import BrowserContext, Download, Page, sync_playwright
from playwright.sync_api import Error as PlaywrightError

from certificates import Certificate, load_certificate_map, prepare_certificates
from invoices import parse_cnpj
from config import CERTS_MAP_PATH
from portal import ENVIRONMENT, login, open_context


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


@contextmanager
def logged_in_session(cnpj_arg: str | None) -> Iterator[tuple[Certificate, BrowserContext, Page]]:
    # O CNPJ pode vir na linha de comando; sem ele, pergunta. O certificado é
    # conferido (CNPJ e validade) antes de abrir o navegador
    cnpj = parse_cnpj(cnpj_arg) if cnpj_arg else choose_cnpj()
    certificate = prepare_certificates(CERTS_MAP_PATH, [cnpj])[cnpj]
    print(f"Ambiente: {ENVIRONMENT} | Emissor: {certificate.holder} ({cnpj})")

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=False)
        context = open_context(browser, certificate)
        try:
            page = context.new_page()
            login(page)
            yield certificate, context, page
        finally:
            # Se a pessoa fechou a janela, o navegador pode já ter desconectado
            try:
                context.close()
                browser.close()
            except PlaywrightError:
                pass


def unique_path(path: Path, reserved: set[Path]) -> Path:
    # Nunca sobrescreve: "nota.xml" vira "nota (2).xml", "nota (3).xml"...
    candidate, number = path, 1
    while candidate.exists() or candidate in reserved:
        number += 1
        candidate = path.with_name(f"{path.stem} ({number}){path.suffix}")
    return candidate


def save_downloads(context: BrowserContext, dest_dir: Path) -> None:
    # O Playwright guarda os downloads numa pasta temporária apagada ao fechar o
    # navegador; save_as copia cada um para dest_dir com o nome sugerido pelo portal
    reserved: set[Path] = set()

    def on_download(download: Download) -> None:
        # Só o nome, sem caminho, para o arquivo não sair de dest_dir
        name = Path(download.suggested_filename).name or "download"
        # Reserva o nome antes do save_as: ele bloqueia até o download terminar, e
        # outro download com o mesmo nome escolheria o mesmo caminho livre
        path = unique_path(dest_dir / name, reserved)
        reserved.add(path)
        try:
            dest_dir.mkdir(parents=True, exist_ok=True)
            download.save_as(path)
        except (PlaywrightError, OSError) as error:
            failure = download.failure() if isinstance(error, PlaywrightError) else None
            print(f"AVISO: download de {name} não foi salvo: {failure or error}")
            return
        finally:
            reserved.discard(path)
        print(f"Download salvo em {path}")

    # Cada página tem seus próprios downloads: registra nas que existem e nas
    # abas e pop-ups abertos depois (ex.: links com target="_blank")
    for page in context.pages:
        page.on("download", on_download)
    context.on("page", lambda page: page.on("download", on_download))


def wait_until_closed(context: BrowserContext) -> None:
    # Sem tempo limite (timeout=0): espera a pessoa fechar todas as abas,
    # inclusive as abertas depois do login
    while context.pages:
        try:
            context.pages[0].wait_for_event("close", timeout=0)
        except PlaywrightError:
            # Navegador fechado de uma vez: as páginas somem sem o evento
            break
