"""Fluxo de emissão de NFS-e no Emissor Nacional (script principal: python main.py).

Lê a planilha de notas (e a de empresas), pula as já registradas, confere os
certificados e, para cada emissor, faz login e preenche a DPS etapa por etapa.
Com EMIT_NFSE=true emite, registra e baixa o DANFSe; com false, para na revisão.

Partes principais, na ordem do arquivo:
- helpers por tipo de componente do portal: select_chosen*, search_select2,
  select_select2, select_city, check_radio;
- etapas da DPS: fill_people_step, fill_service_step, fill_values_step e os
  blocos fill_foreign_taker, fill_foreign_trade (com fill_currency), fill_work_site,
  fill_iss_withholding; fill_invoice junta as três etapas até a revisão;
- emissão: emit_step, read_access_key, download_danfse, emit_invoice;
- main(): skip_registered, print_issuer_summary e o laço por emissor.

Nenhum script importa este módulo, só o test_emit_invoice.py. A configuração vem de config.py e o login de
portal.py. Os contornos do portal estão explicados nos comentários e no
CLAUDE.md ("Particularidades do portal").
"""

import os
import re
import time
from decimal import Decimal
from pathlib import Path
from typing import Callable

from playwright.sync_api import Locator, Page, sync_playwright
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

from certificates import Certificate, prepare_certificates
from danfse import rename_danfse
from danfse_pdf import save_danfse
from nfse_api import NfseApiError, fetch_nfse_xml, save_nfse_xml, ssl_context, xml_filename
from emission_log import STATUS_EMITTED, STATUS_UNCONFIRMED, EmissionLog
from countries import BRAZIL
from currencies import CURRENCIES
from invoices import (LOCATION_ABROAD, LOCATION_BRAZIL, WITHHELD_BY_TAKER, Invoice, IssWithholding, load_invoices,
                      normalize_text)
# O .env é lido em config.py; o ambiente (AMBIENTE) e o login, em portal.py
from config import CERTS_MAP_PATH, COMPANIES_PATH, DANFSE_DIR, DANFSE_PORTAL, EMIT_NFSE
from portal import ENV_SUFFIX, ENVIRONMENT, login, open_context

DPS_PEOPLE_URL = os.environ[f"DPS_PEOPLE_URL_{ENV_SUFFIX}"]
# Registro das notas emitidas, um por ambiente, ao lado dos DANFSe
EMISSION_LOG_PATH = DANFSE_DIR / f"registro-de-nfse-emitidas-{ENVIRONMENT}.xlsx"
# Tempo máximo para a pessoa resolver o hCaptcha do download do DANFSe
CAPTCHA_TIMEOUT_MS = 5 * 60 * 1000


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


def select_chosen_option(page: Page, select_id: str, value: str):
    # Como select_chosen, mas confere antes que a opção existe: o jQuery aceita um value
    # inexistente sem erro e deixaria o campo em "Selecione...", o que só apareceria ao avançar.
    # A espera também cobre a troca de etapa: o "Avançar" anterior não espera a página nova
    try:
        page.locator(f'#{select_id} option[value="{value}"]').wait_for(state="attached", timeout=15_000)
    except PlaywrightTimeoutError:
        options = page.locator(f"#{select_id} option").all_inner_texts()
        raise ValueError(f"A opção {value!r} não existe em #{select_id}; opções do portal: {', '.join(options) or 'nenhuma'}") from None
    select_chosen(page, select_id, value)


def search_select2(page: Page, select_id: str, query: str) -> Locator:
    # Campos select2 buscam as opções no servidor: abre a lista, digita a busca
    # e espera a resposta (requisição com "_type=query") antes de ler os resultados
    page.locator(f"#{select_id} + .select2 .select2-selection").click()
    with page.expect_response(lambda r: "_type=query" in r.url):
        page.locator(".select2-container--open .select2-search__field").fill(query)
    page.locator(".select2-container--open .loading-results").wait_for(state="detached")
    return page.locator(".select2-container--open .select2-results__option--selectable")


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
        raise NotImplementedError("info_ibs_cbs = Sim ainda não é suportado")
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
    # "Você irá emitir esta NFS-e como?": na produção (12/2026) "Prestador" vem marcado; na
    # versão 1.8.0.0 do portal (homologação, 12/2026) vem sem resposta, e sem ela o tomador
    # e o resto da etapa ficam desabilitados. Só marca se ninguém marcou
    if page.locator('input[name="TipoEmitente"]:checked').count() == 0:
        page.locator('input[name="TipoEmitente"]:enabled').first.wait_for(state="attached")
        check_radio(page, "TipoEmitente", "1")
    # O portal carrega os dados do emitente em segundo plano (RecuperarInfoEstabelecimento),
    # depois da data ou da resposta acima. Avançar antes da resposta devolve a etapa com "Não
    # foi possível recuperar informações do contribuinte". O wait_for_load_state("networkidle")
    # não serve: a página já passou por esse estado ao carregar, e ele retorna na hora
    page.wait_for_function("() => document.querySelector('#Prestador_Inscricao').value !== ''")
    select_chosen(page, "SimplesNacional_RegimeApuracaoTributosSN", invoice.simples_regime)
    if invoice.taker_location == LOCATION_BRAZIL:
        # "Brasil" costuma vir marcado (na 1.8.0.0, só depois do emitente); marca se não vier.
        # O nome do tomador é somente leitura: o portal preenche a partir da busca do CPF/CNPJ
        if not page.locator(f'input[name="Tomador.LocalDomicilio"][value="{LOCATION_BRAZIL}"]').is_checked():
            check_radio(page, "Tomador.LocalDomicilio", LOCATION_BRAZIL)
        page.locator("#Tomador_Inscricao").fill(invoice.taker_document)
        page.locator("#btn_Tomador_Inscricao_pesquisar").click()
        page.wait_for_function("() => document.querySelector('#Tomador_Nome').value !== ''")
    elif invoice.taker_location == LOCATION_ABROAD:
        fill_foreign_taker(page, invoice)
    else:
        # Sem tomador o portal muda as etapas seguintes, e isso ainda não foi mapeado
        raise NotImplementedError("localizacao_tomador = Não informado ainda não é suportado")
    page.get_by_role("button", name="Avançar").click()


def fill_foreign_taker(page: Page, invoice: Invoice):
    # Tomador no exterior sem NIF: nome e endereço digitados (não há busca de documento)
    taker = invoice.foreign_taker
    check_radio(page, "Tomador.LocalDomicilio", LOCATION_ABROAD)
    # A pergunta do NIF e o motivo só são habilitados depois da resposta anterior
    page.locator('input[name="Tomador.NIFInformado"]:enabled').first.wait_for(state="attached")
    check_radio(page, "Tomador.NIFInformado", "0")
    page.locator("#Tomador_MotivoNaoInformacaoNIF:enabled").wait_for(state="attached")
    select_chosen_option(page, "Tomador_MotivoNaoInformacaoNIF", taker.nif_reason)
    page.locator("#Tomador_Nome").fill(taker.name)
    page.locator("#Tomador_EnderecoExterior_Logradouro").fill(taker.street)
    page.locator("#Tomador_EnderecoExterior_Numero").fill(taker.number)
    if taker.complement:
        page.locator("#Tomador_EnderecoExterior_Complemento").fill(taker.complement)
    page.locator("#Tomador_EnderecoExterior_Bairro").fill(taker.district)
    page.locator("#Tomador_EnderecoExterior_Cidade").fill(taker.city)
    page.locator("#Tomador_EnderecoExterior_CodigoEnderecamentoPostal").fill(taker.postal_code)
    page.locator("#Tomador_EnderecoExterior_EstadoProvinciaRegiao").fill(taker.region)
    select_chosen_option(page, "Tomador_EnderecoExterior_CodigoPais", taker.country)


def fill_service_step(page: Page, invoice: Invoice):
    if invoice.service_country == BRAZIL:
        select_city(page, "LocalPrestacao_CodigoMunicipioPrestacao", invoice.service_city, invoice.service_state)
    else:
        # O país vem como Brasil; outro país desativa o município de prestação
        select_chosen_option(page, "LocalPrestacao_CodigoPaisPrestacao", invoice.service_country)
        page.locator("#LocalPrestacao_CodigoMunicipioPrestacao:disabled").wait_for(state="attached")
    select_select2(page, "ServicoPrestado_CodigoTributacaoNacional", invoice.service_code, invoice.service_code)
    # O código complementar só é carregado depois do código de tributação nacional; com
    # prestação no exterior o portal não carrega a lista (a nota sai com o sufixo .000)
    if invoice.municipal_code:
        select_chosen_by_text(page, "ServicoPrestado_CodigoComplementarMunicipal", invoice.municipal_code)
    # Imunidade, exportação ou não incidência: "Não". Com tomador ou prestação no
    # exterior, é esta resposta que mostra a seção de comércio exterior
    page.locator("#pnlServicoPrestado").get_by_text("Não", exact=True).click()
    # Opcional: o portal encontra o código NBS só pelos dígitos, sem os pontos
    if invoice.nbs_code:
        select_chosen_by_text(page, "ServicoPrestado_CodigoNBS", invoice.nbs_code)
    page.locator("#ServicoPrestado_Descricao").fill(invoice.description)
    fill_foreign_trade(page, invoice)
    fill_work_site(page, invoice)
    page.get_by_role("button", name="Avançar").click()


def fill_foreign_trade(page: Page, invoice: Invoice):
    # Seção "Informações para Comércio Exterior": o portal a exige quando o tomador ou o
    # local da prestação está no exterior (invoices.py só cria foreign_trade nesses casos)
    trade = invoice.foreign_trade
    if trade is None:
        return
    panel = page.locator("#pnlComercioExterior")
    try:
        panel.wait_for(state="visible", timeout=10_000)
    except PlaywrightTimeoutError:
        raise ValueError(f"Nota para {invoice.taker_label}: o portal não mostrou a seção \"Informações para "
                         f"Comércio Exterior\"; confira localizacao_tomador e pais_prestacao") from None
    select_chosen_option(page, "ComercioExterior_ModoPrestacao", trade.service_mode)
    select_chosen_option(page, "ComercioExterior_VinculoPrestacao", trade.party_link)
    fill_currency(page, trade.currency)
    # Valor do serviço na moeda estrangeira. A 1.8.0.0 trocou o campo "valor em moeda
    # estrangeira" por "Valor Total da Fatura de Serviços", que deixou de ser obrigatório:
    # sem valor na planilha o campo fica vazio
    if trade.foreign_amount is not None:
        amount = page.locator("#ComercioExterior_ValorServicoMoedaEstrangeira")
        if not amount.count():
            amount = page.locator("#ComercioExterior_ValorTotalFatura")
        amount.fill(format_decimal(trade.foreign_amount))
    select_chosen_option(page, "ComercioExterior_MecanismoApoioPrestador", trade.provider_support)
    select_chosen_option(page, "ComercioExterior_MecanismoApoioTomador", trade.taker_support)
    select_chosen_option(page, "ComercioExterior_MovimentacaoTempBens", trade.temporary_goods)
    check_radio(page, "ComercioExterior.CompartilharComMDIC", "1" if trade.share_with_mdic else "0")


def fill_currency(page: Page, currency: str):
    # Moeda: campo de texto com o número ISO 4217 (produção, 12/2026) ou, na 1.8.0.0
    # (homologação), lista Chosen cujo value é o código do Banco Central (dólar = 220; 840 é
    # a rupia de Maurício). Na lista a opção é escolhida pela sigla do começo do texto
    # ("USD - DOLAR DOS EUA"), nunca pelo número da planilha
    field = page.locator("#ComercioExterior_TipoMoeda")
    if field.evaluate("element => element.tagName") != "SELECT":
        field.fill(CURRENCIES[currency][0])
        return
    options = page.locator("#ComercioExterior_TipoMoeda option")
    texts = options.all_inner_texts()
    for index, text in enumerate(texts):
        if text.startswith(f"{currency} - "):
            select_chosen(page, "ComercioExterior_TipoMoeda", options.nth(index).get_attribute("value"))
            return
    raise ValueError(f"A moeda {currency} não existe na lista do portal; opções: {', '.join(texts[1:]) or 'nenhuma'}")


def fill_work_site(page: Page, invoice: Invoice):
    # Seção "Informações para Obra": só aparece com os códigos de tributação de obra
    # (item 07 e alguns dos itens 14 e 99). Sem obra na planilha, a seção fica como
    # está: se o código a exigir, o portal acusa ao avançar
    work_site = invoice.work_site
    if work_site is None:
        return
    panel = page.locator("#pnlObraInformada")
    try:
        # A seção é mostrada pelo portal depois da escolha do código; dá um tempo curto
        panel.wait_for(state="visible", timeout=5_000)
    except PlaywrightTimeoutError:
        # Informar obra num código que não a aceita é rejeitado pelo Ambiente Nacional (E0372)
        # A obra pode ter vindo da planilha de empresas sem a pessoa perceber
        hint = (" (a obra veio da planilha de empresas; para uma nota sem obra, escreva \"-\" em obra_cep)"
                if work_site.from_companies else "")
        raise ValueError(f"Nota para {invoice.taker_label}: a planilha tem endereço de obra, mas o código "
                         f"{invoice.service_code} não libera a seção \"Informações para Obra\" no portal{hint}")
    panel.get_by_text("Endereço no Brasil", exact=True).click()
    # O portal busca o CEP ao sair do campo e preenche município, bairro e logradouro
    page.locator("#Obra_CEP").fill(work_site.postal_code)
    page.locator("#Obra_CEP").press("Tab")
    try:
        page.wait_for_function("() => document.querySelector('#Obra_NomeMunicipio').value !== ''", timeout=15_000)
    except PlaywrightTimeoutError:
        raise ValueError(f"Nota para {invoice.taker_label}: o portal não encontrou o CEP da obra "
                         f"{work_site.postal_code}; confira a coluna obra_cep") from None
    if work_site.street:
        # Planilha vence o CEP (bairro e logradouro sempre vêm juntos, ver parse_work_site)
        page.locator("#Obra_Bairro").fill(work_site.district)
        page.locator("#Obra_Logradouro").fill(work_site.street)
    elif not page.locator("#Obra_Bairro").input_value() or not page.locator("#Obra_Logradouro").input_value():
        # CEP genérico (um só para a cidade toda) não traz bairro nem logradouro
        raise ValueError(f"Nota para {invoice.taker_label}: o CEP {work_site.postal_code} não trouxe bairro e "
                         f"logradouro; preencha obra_bairro e obra_logradouro na planilha")
    page.locator("#Obra_Numero").fill(work_site.number)
    if work_site.complement:
        page.locator("#Obra_Complemento").fill(work_site.complement)
    if work_site.property_registration:
        page.locator("#Obra_InscricaoImobiliaria").fill(work_site.property_registration)


def fill_values_step(page: Page, invoice: Invoice):
    # Seção - Valores do Fornecimento/Serviço Prestado
    page.locator("#Valores_ValorServico").fill(format_decimal(invoice.amount))
    # O Tab sai do campo; só então o portal habilita as perguntas do ISSQN
    page.locator("#Valores_ValorServico").press("Tab")
    # Seção - ISSQN
    # Há retenção do ISSQN pelo Tomador ou pelo Intermediário? (0 = Não, 1 = Sim)
    if invoice.iss_withholding:
        fill_iss_withholding(page, invoice.iss_withholding)
    else:
        check_radio(page, "ISSQN.HaRetencao", "0")
    # Será aplicado algum tipo de Dedução/Redução (ou ajuste) à base de cálculo do ISSQN? "Não".
    # Com Simples Nacional o portal costuma travar a pergunta já respondida, mas para
    # alguns serviços (ex.: 17.06.01 na produção) ela vem habilitada e sem resposta, e o
    # "Avançar" não sai da etapa. Na homologação (11/2026) a pergunta se chama
    # HaAjusteValorBC (painel #AjusteBC) e vem habilitada também na retenção, por isso os
    # dois nomes. Só responde se ninguém respondeu. Dedução/redução não é suportada
    for name in ("ISSQN.HaDeducaoReducao", "ISSQN.HaAjusteValorBC"):
        answer_no = page.locator(f'input[name="{name}"][value="0"]')
        answered = page.locator(f'input[name="{name}"]:checked').count()
        if answer_no.count() and answer_no.is_enabled() and not answered:
            check_radio(page, name, "0")
    # Seção - Outros tributos
    # Situação Tributária do PIS/COFINS: "00 - Nenhum"
    select_chosen(page, "TributacaoFederal_PISCofins_SituacaoTributaria", "0")
    # Tipo de retenção do PIS/COFINS/CSLL: "0 - PIS/COFINS/CSLL Não Retidos"
    select_chosen(page, "TributacaoFederal_PISCofins_TipoRetencao", "0")
    # Seção - Valor aproximado dos tributos: "Informar alíquota do Simples Nacional". A
    # opção fica no painel #pnlOpcaoParaEPP, que o portal só mostra a optante do Simples
    # (ME/EPP); aparece com e sem retenção. O valor vai para o pTotTribSN do XML
    check_radio(page, "ValorTributos.TipoValorTributos", "4")
    page.locator("#ValorTributos_AliquotaSN").fill(format_decimal(invoice.simples_rate))
    page.get_by_role("button", name="Avançar").click()


def fill_iss_withholding(page: Page, withholding: IssWithholding):
    # Retenção do ISSQN. No XML: tpRetISSQN = value do radio de quem retém (2 tomador,
    # 3 intermediário) e pAliq = alíquota informada
    if withholding.withheld_by != WITHHELD_BY_TAKER:
        # A retenção pelo intermediário exige o intermediário na etapa Pessoas, que não é mapeado
        raise NotImplementedError("iss_retido_por = Intermediário ainda não é suportado")
    check_radio(page, "ISSQN.HaRetencao", "1")
    # "Informe abaixo por quem o imposto será retido" só aparece depois do Sim
    taker = page.locator('label:has(input[name="ISSQN.TipoRetencao"][value="2"])')
    try:
        taker.wait_for(state="visible", timeout=15_000)
    except PlaywrightTimeoutError:
        raise ValueError('O portal não mostrou a opção "Retido pelo Tomador" depois de marcar a retenção do ISSQN') from None
    check_radio(page, "ISSQN.TipoRetencao", WITHHELD_BY_TAKER)
    # Máscara de 2 casas, como o valor: format_decimal manda "2,00". O Tab sai do campo
    # para o portal aplicar a máscara e recalcular o ISSQN antes das próximas perguntas
    rate = page.locator("#ISSQN_AliquotaInformada")
    rate.fill(format_decimal(withholding.rate))
    rate.press("Tab")


def fill_invoice(page: Page, invoice: Invoice):
    # Preenche a DPS inteira e para na tela de revisão, sem emitir e sem pausar: é o
    # ponto de entrada do main() e dos testes de integração
    fill_people_step(page, invoice)
    fill_service_step(page, invoice)
    fill_values_step(page, invoice)


def emit_step(page: Page):
    # Tela de revisão: o botão "Prosseguir" emite a NFS-e de forma definitiva
    page.locator("#btnProsseguir").click()
    page.get_by_text("A NFS-e foi gerada com sucesso").wait_for(timeout=60_000)


# Chave de acesso da NFS-e Nacional: 50 caracteres. Na produção (versão anterior) são só
# dígitos; na versão 1.8.0.0 (homologação, 12/2026) o fim tem letras maiúsculas
# (ex.: ...0000CGBU7). As bordas evitam pegar um pedaço de um texto maior
ACCESS_KEY = r"(?<![0-9A-Za-z])([0-9A-Z]{50})(?![0-9A-Za-z])"
# Onde a chave aparece na tela de sucesso: depois do rótulo "Chave de Acesso:" e nos
# links "Baixar XML"/"Baixar DANFSe"/"Visualizar NFS-e" (.../Notas/Download/NFSe/<chave>).
# A chave com letras só é aceita num desses contextos, para não confundir com outro
# código de 50 caracteres. Por último, 50 dígitos em qualquer lugar da página: é a busca
# que funcionava na produção, mantida caso o rótulo ou os links sejam outros lá
ACCESS_KEY_PATTERNS = [
    re.compile(r"Chave de Acesso:\s*" + ACCESS_KEY),
    re.compile(r"/Notas/(?:Download/NFSe|Download/DANFSe|Visualizar/Index)/" + ACCESS_KEY),
    re.compile(r"(?<!\d)(\d{50})(?!\d)"),
]


def page_text_with_links(page: Page) -> str:
    # Texto visível e endereços dos links da página
    return page.evaluate("""() => [
        document.body.innerText,
        ...[...document.querySelectorAll('a[href]')].map(link => link.href),
    ].join('\\n')""")


def save_page_snapshot(page: Page, name: str) -> Path | None:
    # Guarda a tela (PNG) e o HTML em DANFSE_DIR para investigar uma tela que o script
    # não reconheceu. Nunca levanta exceção: é só diagnóstico
    try:
        DANFSE_DIR.mkdir(parents=True, exist_ok=True)
        base = DANFSE_DIR / f"{name}-{time.strftime('%Y%m%d-%H%M%S')}"
        page.screenshot(path=base.with_suffix(".png"), full_page=True)
        base.with_suffix(".html").write_text(page.content(), encoding="utf-8")
        return base
    except Exception as error:
        print(f"AVISO: não foi possível salvar a tela para diagnóstico: {error}")
        return None


def read_access_key(page: Page) -> str:
    # Tela de sucesso da emissão: a chave aparece junto com a mensagem de sucesso, antes
    # do download do DANFSe. Procura no texto e nos links da página para não depender do
    # id do elemento. Nunca levanta exceção: a nota já saiu e precisa ser registrada
    # mesmo sem a chave; nesse caso salva a tela para diagnóstico
    try:
        text = page_text_with_links(page)
        for pattern in ACCESS_KEY_PATTERNS:
            match = pattern.search(text)
            if match:
                return match.group(1)
    except Exception as error:
        print(f"AVISO: não foi possível ler a tela de sucesso: {error}")
    snapshot = save_page_snapshot(page, "tela-sucesso-sem-chave")
    if snapshot:
        print(f"A tela de sucesso foi salva em {snapshot}.png e .html para diagnóstico")
    return ""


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
    # O PDF já está salvo: uma falha ao renomear não pode interromper as próximas
    # notas, e o arquivo continua com o nome da chave de acesso
    try:
        return rename_danfse(path)
    except (ValueError, OSError) as error:
        print(f"AVISO: DANFSe mantido como {path.name}, não foi possível renomear: {error}")
        return path


def skip_registered(emission_log: EmissionLog, invoices: list[Invoice]) -> list[Invoice]:
    # Pula as notas que já constam no registro deste ambiente (execução anterior
    # interrompida ou planilha rodada de novo) e devolve as que faltam emitir
    pending, emitted, suspects = emission_log.split_pending(invoices)
    for invoice, entry in emitted:
        work_site = f" | obra {invoice.work_site.key()}" if invoice.work_site else ""
        service = f" | serviço {invoice.service_name}" if invoice.service_name else ""
        print(f"Pulando (registrada como {entry['status']!r} em {entry['emitted_at']}): "
              f"{invoice.taker_label} | {invoice.competence_date} | R$ {format_decimal(invoice.amount)}"
              f"{service}{work_site}")
    if emitted:
        print(f"{len(emitted)} nota(s) já registrada(s) em {EMISSION_LOG_PATH}; {len(pending)} a emitir")
    if suspects:
        # Mesmo tomador, competência e valor de uma nota registrada, só com outro código
        # municipal: quase sempre o código mudou na planilha de empresas e uma planilha
        # antiga rodou de novo. Emitir seria definitivo, então para antes do navegador
        for invoice, entry in suspects:
            print(f"Possível duplicata: {invoice.taker_label} | {invoice.competence_date} | "
                  f"R$ {format_decimal(invoice.amount)} | código {invoice.municipal_code}, mas o registro tem "
                  f"código {entry['municipal_code']} ({entry['status']!r} em {entry['emitted_at']})")
        raise SystemExit(
            f"{len(suspects)} nota(s) parecem já ter sido emitidas com outro código complementar municipal. "
            f"Confira no portal: se a nota já saiu, corrija o código na planilha; se é outra nota, "
            f"apague ou ajuste a linha correspondente em {EMISSION_LOG_PATH}")
    return pending


def print_issuer_summary(certificates: dict[str, Certificate], invoices_by_issuer: dict[str, list[Invoice]]):
    # Resumo por emissor, antes de abrir o navegador, para a pessoa conferir o que vai sair
    for cnpj, issuer_invoices in invoices_by_issuer.items():
        certificate = certificates[cnpj]
        # A alíquota efetiva do Simples muda todo mês: mostrá-la ajuda a notar um valor
        # desatualizado na planilha de empresas antes de emitir
        rates = ", ".join(sorted({f"{format_decimal(invoice.simples_rate)}%" for invoice in issuer_invoices}))
        # A alíquota do ISS retido do Simples também segue a faixa do RBT12
        iss_rates = sorted({f"{format_decimal(invoice.iss_withholding.rate)}%"
                            for invoice in issuer_invoices if invoice.iss_withholding})
        if iss_rates:
            rates += f" (ISS retido {', '.join(iss_rates)})"
        print(f"{certificate.holder} ({cnpj}): {len(issuer_invoices)} nota(s), alíquota {rates}, "
              f"certificado válido até {certificate.not_after:%d/%m/%Y}")
        # Serviço da aba Serviços usado em cada nota, para conferir a escolha antes de emitir
        if any(invoice.service_name for invoice in issuer_invoices):
            for invoice in issuer_invoices:
                print(f"  {invoice.taker_label} | R$ {format_decimal(invoice.amount)} | "
                      f"serviço {invoice.service_name or '(nenhum)'} | código {invoice.service_code}")


def download_xml(api_context, certificate: Certificate, access_key: str) -> bytes | None:
    # XML pela API, sem captcha. Nunca interrompe: a nota já está no registro, e o
    # download_xml.py baixa depois o que faltou
    if api_context is None:
        print("AVISO: XML não baixado (sem conexão com a API); rode o download_xml.py --pdf depois")
        return None
    try:
        xml = fetch_nfse_xml(api_context, certificate, access_key)
        print("XML salvo em", save_nfse_xml(xml))
        return xml
    except (NfseApiError, OSError) as error:
        print(f"AVISO: XML não baixado ({error}); rode o download_xml.py --pdf depois")
        return None


def generate_danfse(xml: bytes | None):
    # DANFSe gerado do XML (NT 008), sem captcha. Como o XML, nunca interrompe: o
    # download_xml.py --pdf gera depois o que faltou
    if xml is None:
        return
    try:
        path = save_danfse(xml, DANFSE_DIR, xml_filename(xml))
        if path:
            print("DANFSe gerado em", path)
        else:
            print("DANFSe com o mesmo nome já existia em", DANFSE_DIR, "e foi mantido")
    except Exception as error:
        print(f"AVISO: DANFSe não gerado ({error}); rode o download_xml.py --pdf depois")


def open_api(certificate: Certificate):
    # Conexão com a API do XML, uma por emissor. Uma falha aqui não impede a emissão:
    # o XML fica para o download_xml.py
    try:
        return ssl_context(certificate)
    except (NfseApiError, ValueError, OSError) as error:
        print(f"AVISO: sem conexão com a API do XML ({error}); os XMLs ficam para o download_xml.py")
        return None


def emit_invoice(page: Page, invoice: Invoice, emission_log: EmissionLog, certificate: Certificate, api_context):
    # Emite a nota que está na tela de revisão. A ordem é o que impede nota duplicada ou
    # sem registro: emitir -> registrar (com a chave) -> XML pela API -> DANFSe gerado do
    # XML. Com DANFSE_PORTAL=true o DANFSe vem do portal, com o captcha resolvido por uma
    # pessoa; ele pode falhar sem afetar o registro
    try:
        emit_step(page)
    except BaseException:
        # O clique em emitir pode ter funcionado mesmo sem a mensagem de
        # sucesso: registra como "a confirmar" para não emitir de novo
        emission_log.record(invoice, STATUS_UNCONFIRMED)
        print(f"Não foi possível confirmar a emissão da nota para {invoice.taker_label}. Ela foi registrada "
              f"como 'a confirmar' em {EMISSION_LOG_PATH}: confira no portal e, se não foi emitida, apague a linha")
        raise
    access_key = read_access_key(page)
    emission_log.record(invoice, STATUS_EMITTED, access_key)
    if not access_key:
        # A nota saiu e está no registro, então não será emitida de novo. Para
        # aqui para alguém olhar a tela antes das próximas notas
        raise SystemExit(
            f"A nota para {invoice.taker_label} foi emitida e registrada em {EMISSION_LOG_PATH}, mas a "
            f"chave de acesso não foi encontrada na tela de sucesso. Copie a chave do portal para a "
            f"coluna chave_acesso, baixe o DANFSe pelo portal e rode de novo para as próximas notas")
    print("Chave de acesso:", access_key)
    xml = download_xml(api_context, certificate, access_key)
    if not DANFSE_PORTAL:
        generate_danfse(xml)
        return
    try:
        print("DANFSe salvo em", download_danfse(page, DANFSE_DIR))
    except BaseException:
        print(f"A nota para {invoice.taker_label} foi emitida e registrada, mas o DANFSe não foi baixado: baixe-o pelo portal")
        raise


def main():
    print(f"Ambiente: {ENVIRONMENT} | Emissão: {'LIGADA' if EMIT_NFSE else 'desligada'}")
    invoices = load_invoices(os.environ["INVOICES_PATH"], COMPANIES_PATH)
    print(f"{len(invoices)} nota(s) carregada(s) de {os.environ['INVOICES_PATH']}")
    if COMPANIES_PATH:
        completed = sum(invoice.from_companies for invoice in invoices)
        print(f"{completed} nota(s) completada(s) com dados de {COMPANIES_PATH}")

    emission_log = EmissionLog(EMISSION_LOG_PATH)
    pending = skip_registered(emission_log, invoices)
    if not pending:
        print("Nada a emitir.")
        return
    if EMIT_NFSE:
        emission_log.ensure_writable()

    # Agrupa as notas por emissor, na ordem em que cada CNPJ aparece na planilha
    invoices_by_issuer: dict[str, list[Invoice]] = {}
    for invoice in pending:
        invoices_by_issuer.setdefault(invoice.issuer_cnpj, []).append(invoice)

    # Confere todos os certificados antes de abrir o navegador: um CNPJ errado
    # ou certificado vencido para a execução antes de qualquer emissão
    certificates = prepare_certificates(CERTS_MAP_PATH, list(invoices_by_issuer))
    print_issuer_summary(certificates, invoices_by_issuer)

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=False)

        for cnpj, issuer_invoices in invoices_by_issuer.items():
            certificate = certificates[cnpj]
            print(f"--- Emissor: {certificate.holder} ({cnpj})")
            context = open_context(browser, certificate)
            api_context = open_api(certificate) if EMIT_NFSE else None
            page = context.new_page()
            login(page)

            for invoice in issuer_invoices:
                fill_invoice(page, invoice)
                if not EMIT_NFSE:
                    # Modo de conferência: para na revisão sem emitir e espera o Enter no
                    # terminal. O Inspector (page.pause) ficou só no record_session.py, que
                    # é quem grava fluxos novos
                    print(f"EMIT_NFSE desligado: conferindo a revisão sem emitir ({invoice.taker_label})")
                    input("Confira a revisão no navegador e tecle Enter para seguir para a próxima nota...")
                    continue
                emit_invoice(page, invoice, emission_log, certificate, api_context)

            context.close()

        browser.close()


if __name__ == "__main__":
    main()
