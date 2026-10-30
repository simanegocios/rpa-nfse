import os
import re
import unicodedata
from decimal import Decimal
from pathlib import Path
from typing import Callable

from dotenv import load_dotenv
from playwright.sync_api import Browser, Locator, Page, sync_playwright

from invoices import Invoice, load_invoices

# Carrega as variáveis de ambiente do arquivo .env (certificado, senha, etc.)
load_dotenv()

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
DPS_PEOPLE_URL = os.environ[f"DPS_PEOPLE_URL_{ENV_SUFFIX}"]
# Emissão é definitiva: só clica em emitir com EMIT_NFSE=true no .env
EMIT_NFSE = os.environ.get("EMIT_NFSE", "false").strip().lower() == "true"
DANFSE_DIR = Path(os.environ.get("DANFSE_DIR", "./notas-emitidas"))
# Tempo máximo para a pessoa resolver o hCaptcha do download do DANFSe
CAPTCHA_TIMEOUT_MS = 5 * 60 * 1000


def open_context(browser: Browser, pfx_path: str, passphrase: str):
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


def login(page: Page):
    # Vai direto para a rota de login por certificado (alternativa: abrir Login e clicar no botão)
    page.goto(CERT_LOGIN_URL)
    page.wait_for_load_state("networkidle")
    print(page.url, page.title())


def select_chosen(page: Page, select_id: str, value: str):
    # Campos Chosen.js: define o valor no <select> escondido e atualiza o
    # componente visual; o "change" dispara as regras do portal
    page.evaluate(
        "([s, v]) => jQuery(s).val(v).trigger('change').trigger('chosen:updated')",
        [f"#{select_id}", value],
    )


def select_chosen_by_text(page: Page, select_id: str, text: str):
    # Para listas Chosen carregadas depois de outro campo: espera a opção
    # aparecer no <select> e seleciona pelo value dela
    option = page.locator(f"#{select_id} option", has_text=text).first
    option.wait_for(state="attached")
    select_chosen(page, select_id, option.get_attribute("value"))


def search_select2(page: Page, select_id: str, query: str) -> Locator:
    # Campos select2 buscam as opções no servidor: abre a lista, digita a busca
    # e espera a resposta (requisição com "_type=query") antes de ler os resultados
    page.locator(f"#{select_id} + .select2 .select2-selection").click()
    with page.expect_response(lambda r: "_type=query" in r.url):
        page.locator(".select2-container--open .select2-search__field").fill(query)
    page.locator(".select2-container--open .loading-results").wait_for(state="detached")
    return page.locator(".select2-container--open .select2-results__option--selectable")


def normalize_text(text: str) -> str:
    # Remove acentos, ignora maiúsculas/minúsculas e trata hífen e apóstrofo
    # como espaço: "São João del-Rei" e "sao joao del rei" ficam iguais
    without_accents = "".join(
        c for c in unicodedata.normalize("NFKD", text) if not unicodedata.combining(c)
    )
    return " ".join(re.sub(r"[-'’]", " ", without_accents).casefold().split())


def pick_select2_option(options: Locator, matches: Callable[[str], bool], description: str):
    # Clica na primeira opção aceita por "matches"; sem ela, falha na hora
    # listando o que o portal devolveu (em vez de esperar o timeout do clique)
    texts = options.all_inner_texts()
    for index, text in enumerate(texts):
        if matches(text):
            options.nth(index).click()
            return
    raise ValueError(f"{description} não encontrado. Resultados do portal: {', '.join(texts) or 'nenhum'}")


def select_select2(page: Page, select_id: str, query: str, option_text: str):
    # Escolhe o resultado que contém o texto esperado (ex.: código de tributação)
    options = search_select2(page, select_id, query)
    pick_select2_option(options, lambda text: option_text in text, repr(option_text))


def select_city(page: Page, select_id: str, city: str, state: str):
    # Digita só o nome da cidade (a busca do portal não aceita a "/") e escolhe
    # o resultado igual a "Cidade/UF", sem diferenciar acentos nem maiúsculas
    options = search_select2(page, select_id, city)
    expected = normalize_text(f"{city}/{state}")
    pick_select2_option(options, lambda text: normalize_text(text) == expected, f"Município {city}/{state}")


def check_radio(page: Page, name: str, value: str):
    # Os radios do portal repetem o mesmo id e ficam escondidos atrás de um
    # ícone; clica no <label> que envolve o input com o name/value desejado
    page.locator(f'label:has(input[name="{name}"][value="{value}"])').click()


def format_decimal(value: Decimal) -> str:
    # Converte Decimal("1234.5") para "1234,50": os campos do portal usam 2 casas
    return f"{value:.2f}".replace(".", ",")


def answer_ibs_cbs(page: Page, invoice: Invoice):
    # Pergunta "Preencher as informações IBS/CBS?"
    if invoice.ibs_cbs_info:
        # Os campos extras de IBS/CBS ainda não foram mapeados
        raise NotImplementedError("ibs_cbs_info = Sim ainda não é suportado")
    page.locator("#pnlInfoIBSCBS").get_by_text("Não", exact=True).click()


def fill_people_step(page: Page, invoice: Invoice):
    page.goto(DPS_PEOPLE_URL)
    # A ordem muda entre os ambientes: na produção a pergunta do IBS/CBS vem
    # antes da data; na homologação ela só aparece depois da data. O script
    # olha a tela e responde na ordem em que os campos aparecem
    ibs_cbs_no = page.locator("#pnlInfoIBSCBS").get_by_text("Não", exact=True)
    page.locator("#DataCompetencia:enabled").or_(ibs_cbs_no).first.wait_for()
    if ibs_cbs_no.is_visible():
        answer_ibs_cbs(page, invoice)
    # O Tab sai do campo e fecha o calendário
    page.locator("#DataCompetencia").fill(invoice.competence_date)
    page.locator("#DataCompetencia").press("Tab")
    if page.locator('input[name="PreencherInfoIBSCBS"]:checked').count() == 0:
        answer_ibs_cbs(page, invoice)
    select_chosen(page, "SimplesNacional_RegimeApuracaoTributosSN", invoice.simples_regime)
    # O nome do tomador é somente leitura: o portal preenche a partir da busca do CPF/CNPJ
    page.locator("#Tomador_Inscricao").fill(invoice.taker_document)
    page.locator("#btn_Tomador_Inscricao_pesquisar").click()
    page.wait_for_function("() => document.querySelector('#Tomador_Nome').value !== ''")
    page.get_by_role("button", name="Avançar").click()


def fill_service_step(page: Page, invoice: Invoice):
    select_city(page, "LocalPrestacao_CodigoMunicipioPrestacao", invoice.service_city, invoice.service_state)
    select_select2(page, "ServicoPrestado_CodigoTributacaoNacional", invoice.service_code, invoice.service_code)
    # O código complementar só é carregado depois do código de tributação nacional
    select_chosen_by_text(page, "ServicoPrestado_CodigoComplementarMunicipal", invoice.municipal_code)
    # Imunidade, exportação ou não incidência: "Não"
    page.locator("#pnlServicoPrestado").get_by_text("Não", exact=True).click()
    page.locator("#ServicoPrestado_Descricao").fill(invoice.description)
    page.get_by_role("button", name="Avançar").click()


def fill_values_step(page: Page, invoice: Invoice):
    # Seção - Valores do Fornecimento/Serviço Prestado
    page.locator("#Valores_ValorServico").fill(format_decimal(invoice.amount))
    # O Tab sai do campo; só então o portal habilita as perguntas do ISSQN
    page.locator("#Valores_ValorServico").press("Tab")
    # Seção - ISSQN 
    # Chech box - Há retenção do ISSQN pelo Tomador ou pelo Intermediário? (N/S)
    if invoice.iss_withheld:
        # Com retenção, o portal pede quem retém; esses campos ainda não foram mapeados
        raise NotImplementedError("iss_withheld = Sim ainda não é suportado")
    check_radio(page, "ISSQN.HaRetencao", "0")
    # Seção - Outros tributos
    # Situação Tributária do PIS/COFINS: "00 - Nenhum"
    select_chosen(page, "TributacaoFederal_PISCofins_SituacaoTributaria", "0")
    # Tipo de retenção do PIS/COFINS/CSLL: "0 - PIS/COFINS/CSLL Não Retidos"
    select_chosen(page, "TributacaoFederal_PISCofins_TipoRetencao", "0")
    # Seção - Valor aproximado dos tributos: "Informar alíquota do Simples Nacional"
    check_radio(page, "ValorTributos.TipoValorTributos", "4")
    page.locator("#ValorTributos_AliquotaSN").fill(format_decimal(invoice.simples_rate))
    page.get_by_role("button", name="Avançar").click()


def emit_step(page: Page):
    # Tela de revisão: o botão "Prosseguir" emite a NFS-e de forma definitiva
    page.locator("#btnProsseguir").click()
    page.get_by_text("A NFS-e foi gerada com sucesso").wait_for(timeout=60_000)


def download_danfse(page: Page, dest_dir: Path) -> Path:
    # O download do DANFSe exige hCaptcha: o script espera a pessoa resolver o
    # desafio na janela do navegador e só então confirma e salva o PDF
    page.get_by_role("link", name="Baixar DANFSe").click()
    print("Resolva o captcha na janela do navegador para baixar o DANFSe...")
    page.wait_for_function(
        "() => [...document.querySelectorAll('textarea[name=\"h-captcha-response\"]')].some(t => t.value)",
        timeout=CAPTCHA_TIMEOUT_MS,
    )
    with page.expect_download() as download_info:
        page.get_by_role("button", name="Confirmar").click()
    download = download_info.value
    # O Playwright guarda o arquivo numa pasta temporária apagada ao fechar o
    # navegador; save_as copia para a pasta definitiva
    dest_dir.mkdir(parents=True, exist_ok=True)
    path = dest_dir / download.suggested_filename
    download.save_as(path)
    return path


def main():
    print(f"Ambiente: {ENVIRONMENT} | Emissão: {'LIGADA' if EMIT_NFSE else 'desligada'}")
    invoices = load_invoices(os.environ["INVOICES_PATH"])
    print(f"{len(invoices)} nota(s) carregada(s) de {os.environ['INVOICES_PATH']}")

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=False)
        context = open_context(browser, os.environ["CERT_PATH"], os.environ["CERT_PASSPHRASE"])
        page = context.new_page()
        login(page)

        for invoice in invoices:
            fill_people_step(page, invoice)
            fill_service_step(page, invoice)
            fill_values_step(page, invoice)
            if not EMIT_NFSE:
                # Modo de conferência: para na revisão sem emitir; clique em
                # "Resume" no Inspector para seguir para a próxima nota
                print("EMIT_NFSE desligado: conferindo a revisão sem emitir")
                page.pause()
                continue
            emit_step(page)
            print("DANFSe salvo em", download_danfse(page, DANFSE_DIR))

        context.close()
        browser.close()


if __name__ == "__main__":
    main()
