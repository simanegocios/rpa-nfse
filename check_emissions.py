"""Verifica, para cada certificado do mapa, se houve NFS-e nos últimos 30 dias.

Script auxiliar, só leitura, separado do fluxo de emissão. Loga com cada
certificado, lê o painel "Últimas NFS-e emitidas nos últimos 30 dias" da home
do Emissor Nacional e gera uma planilha de relatório. Nunca emite nada, nunca
toca no hCaptcha (a home não exige) e não imprime senhas no console.

Script de linha de comando; usa certificates.py, config.py e portal.py.
"""

import argparse
import os

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright

from certificates import load_certificate_map, prepare_certificates
from config import CERTS_MAP_PATH, DANFSE_DIR
from portal import ENV_SUFFIX, ENVIRONMENT, login, open_context

# A home fica na mesma base do portal, sem o "/Login" do final
HOME_URL = os.environ[f"PORTAL_{ENV_SUFFIX}"].removesuffix("/Login")
# Texto que o painel mostra quando o emissor não tem notas no período
NO_NOTES_TEXT = "Até o momento nenhuma NFS-e"
REPORT_PATH = DANFSE_DIR / "verificacao-nfse-ultimos-30-dias.xlsx"
# Situações possíveis de cada emissor
EMITTED, NOT_EMITTED, ERROR = "emitiu", "não emitiu", "erro"


def read_panel(page) -> dict:
    # Lê o painel da home e devolve a situação do emissor. O único sinal
    # confiável é o texto "Até o momento nenhuma NFS-e": presente = não emitiu
    page.goto(HOME_URL)
    page.wait_for_load_state("networkidle")
    no_notes = page.get_by_text(NO_NOTES_TEXT)
    heading = page.get_by_role("columnheader", name="Geração")
    # Espera o painel resolver: ou o texto de "nenhuma", ou a tabela de notas.
    # Se nenhum aparecer (ex.: voltou para o /Login), o wait estoura e vira erro
    no_notes.or_(heading).first.wait_for()
    if no_notes.count() and no_notes.first.is_visible():
        return {"situation": NOT_EMITTED}

    # Há tabela: captura a quantidade do painel e a data/valor da primeira linha
    table = page.get_by_role("table").filter(has=heading)
    rows = table.get_by_role("row")
    result = {"situation": EMITTED, "count": max(rows.count() - 1, 0)}
    if result["count"]:
        # Colunas: Geração (0), Emitida para (1), Valor (2) e uma 4ª vazia de ação
        cells = rows.nth(1).get_by_role("cell")
        result["date"] = cells.nth(0).inner_text().strip()
        if cells.count() > 2:
            result["value"] = cells.nth(2).inner_text().strip()
    return result


def write_report(rows: list[dict]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Verificação"
    headers = ["CNPJ", "Razão social", "Situação", "Qtd. no painel",
               "Data mais recente", "Valor (R$)", "Erro"]
    sheet.append(headers)
    for row in rows:
        sheet.append([row["cnpj"], row["holder"], row["situation"],
                      row.get("count", ""), row.get("date", ""),
                      row.get("value", ""), row.get("error", "")])
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"
    for index, header in enumerate(headers, start=1):
        letter = get_column_letter(index)
        width = max([len(header)] + [len(str(sheet.cell(r, index).value or ""))
                                     for r in range(2, len(rows) + 2)])
        sheet.column_dimensions[letter].width = min(width + 2, 60)
    os.makedirs(os.path.dirname(REPORT_PATH), exist_ok=True)
    workbook.save(REPORT_PATH)


def run(limit: int, headful: bool) -> None:
    if ENVIRONMENT != "producao":
        raise SystemExit(f"AMBIENTE={ENVIRONMENT}: rode em produção. Em homologação o "
                         f"painel não mostra as notas reais e o relatório sairia todo "
                         f"'{NOT_EMITTED}'.")
    cnpjs = list(load_certificate_map(CERTS_MAP_PATH))
    if limit:
        cnpjs = cnpjs[:limit]
    # Abre e valida os certificados antes do navegador (CNPJ e validade)
    certificates = prepare_certificates(CERTS_MAP_PATH, cnpjs)
    total = len(cnpjs)
    print(f"Verificando {total} emissor(es) em {HOME_URL}")

    rows, counts = [], {EMITTED: 0, NOT_EMITTED: 0, ERROR: 0}
    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=not headful)
        for index, cnpj in enumerate(cnpjs, start=1):
            certificate = certificates[cnpj]
            row = {"cnpj": cnpj, "holder": certificate.holder}
            context = open_context(browser, certificate)
            try:
                page = context.new_page()
                page.set_default_timeout(30_000)
                login(page)
                row.update(read_panel(page))
            except Exception as error:
                # Um login ou home que falha não derruba o lote: registra e segue
                row["situation"] = ERROR
                row["error"] = str(error).splitlines()[0]
            finally:
                context.close()
            counts[row["situation"]] += 1
            rows.append(row)
            detail = f" ({row['count']} nota(s))" if row.get("count") else ""
            print(f"  {index}/{total} {cnpj} ({certificate.holder}) -> "
                  f"{row['situation']}{detail}", flush=True)
        browser.close()

    write_report(rows)
    print(f"\n===== RESUMO =====\nTotal: {total} | emitiram {counts[EMITTED]} | "
          f"não emitiram {counts[NOT_EMITTED]} | erros {counts[ERROR]}")
    print(f"Relatório: {REPORT_PATH}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Verifica NFS-e nos últimos 30 dias por emissor.")
    parser.add_argument("--limit", type=int, default=0, help="processa só os N primeiros certificados")
    parser.add_argument("--headful", action="store_true", help="abre o navegador visível")
    args = parser.parse_args()
    run(args.limit, args.headful)


if __name__ == "__main__":
    main()
