"""Testes dos modelos de planilha (build_templates.py e solicitacoes/*.exemplo.xlsx).

Os modelos versionados são o ponto de partida das planilhas reais. Estes testes
conferem que eles estão em dia com o build_templates.py (alguém mudou o script e
esqueceu de gerar e versionar os modelos) e que os dois modelos funcionam juntos.
"""

import os
import subprocess
import sys
from pathlib import Path

from openpyxl import load_workbook

from conftest import EXAMPLE_COMPANIES, EXAMPLE_INVOICES, REPO_ROOT, write_xlsx
from invoices import FOREIGN_TAKER_COLUMNS, TAKER_LOCATION_COLUMN, load_invoices


def sheet_values(path: Path) -> dict[str, list[tuple]]:
    # Conteúdo de todas as abas (inclusive a oculta de listas), sem a formatação
    workbook = load_workbook(path)
    return {name: list(workbook[name].iter_rows(values_only=True)) for name in workbook.sheetnames}


def test_committed_templates_match_the_script(tmp_path):
    """Roda o build_templates.py numa pasta temporária e compara com os modelos versionados.

    Se falhar: rode .venv\\Scripts\\python.exe build_templates.py e versione os dois modelos.
    """
    # O script grava em solicitacoes/ relativo à pasta atual: roda numa pasta temporária,
    # para nunca mexer nos modelos versionados
    (tmp_path / "solicitacoes").mkdir()
    subprocess.run([sys.executable, str(REPO_ROOT / "build_templates.py")], cwd=tmp_path, check=True,
                   env={**os.environ, "PYTHONPATH": str(REPO_ROOT)}, capture_output=True)
    for template in (EXAMPLE_INVOICES, EXAMPLE_COMPANIES):
        generated = tmp_path / "solicitacoes" / template.name
        assert sheet_values(generated) == sheet_values(template), f"{template.name} desatualizado"


def test_notes_with_the_companies_template_give_the_same_invoices(tmp_path, example_invoices):
    """As 3 notas do modelo, escritas só com o que muda a cada nota e o serviço escolhido.

    Com a planilha de empresas de exemplo, o resultado tem que ser igual ao do modelo
    completo: é a prova de que a herança Notas → Serviço → Empresa completa tudo.
    """
    source = load_workbook(EXAMPLE_INVOICES)["Notas"]
    header = [cell.value for cell in source[1]]
    full_rows = [dict(zip(header, row)) for row in source.iter_rows(min_row=2, max_row=4, values_only=True)]
    # A alíquota do Simples fica na nota porque as 3 notas de exemplo têm alíquotas
    # diferentes; a empresa de exemplo traz só uma
    per_invoice = ("cnpj_emissor", "data_competencia", "valor", "documento_tomador", TAKER_LOCATION_COLUMN,
                   *FOREIGN_TAKER_COLUMNS, "complemento_tomador", "valor_moeda_estrangeira", "aliquota_simples")
    services = ("Consultoria", "Serviço no exterior", "Consultoria com ISS retido")
    short_rows = [{"servico": service, **{column: row.get(column) for column in per_invoice}}
                  for service, row in zip(services, full_rows)]

    notes_path = write_xlsx(tmp_path / "notas.xlsx", {"Notas": short_rows})
    assert load_invoices(notes_path, str(EXAMPLE_COMPANIES)) == example_invoices
