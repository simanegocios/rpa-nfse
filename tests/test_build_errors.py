"""Base de erros da NFS-e (build_errors.py).

As regras que mais importam aqui:

- um arquivo existente nunca é reescrito: quem o mantém são pessoas;
- um Anexo novo que muda a regra de um código só gera aviso;
- nenhum código do Anexo some em silêncio (célula mesclada, aba ou coluna com outro nome).

O Anexo é montado no tmp_path, no formato do oficial. Os últimos testes leem o Anexo I
versionado em docs/gov-docs/.
"""

import sys

import pytest
from openpyxl import Workbook, load_workbook

import build_errors
from build_cards import frontmatter
from build_errors import END_MARKER, START_MARKER, latest_annex, read_annex

PATH = "NFSe/infNFSe/DPS/infDPS/"
HEADER = ["#", "CAMINHO NO XML", "CAMPO", "REGRAS DE NEGÓCIO PARA A NOTA FISCAL", None, None, None, None, None,
          "NÍVEL\nDA REGRA", "EMISSORES PÚBLICOS", "ADN NFS-e", "OBSERVAÇÕES DE NEGÓCIO"]
SUBHEADER = [None] * 10 + ["RNs EXECUTADAS NA RECEPÇÃO DE DPS EVIADAS PELO EMITENTE PRESTADOR (V)",
                           "RNs EXECUTADAS NA RECEPÇÃO DE NFS-e COM EMITENTE PRESTADOR (V)"]
COLUMNS = [None, None, None, "REGRAS DE NEGÓCIO", None, "APLIC.", "EFEITO", "CÓD. ERRO", "MSG. ERRO"]


def rule_row(code, message, rule, path=None, field=None, applies="V", notes="-"):
    return [1, path, field, rule, None, "Obrig.", "Rej.", code, message, 1, applies, "V", notes]


ROWS = [
    rule_row("E0006", "Ambiente diverge.", "O ambiente deve ser o mesmo.", PATH, "tpAmb"),
    rule_row("E0008", "Data de emissão inválida.", "Regra da data.\nSegunda linha.", PATH, "dhEmi", notes="Ver o fuso."),
    rule_row("E1294", "Prazo excedido.", "Mais de 6 anos.", applies="X"),  # caminho e campo na mescla de cima
    [4, PATH, "serie", *["-"] * 10],  # campo sem regra
]


def write_annex(path, rows=ROWS, main_sheet="RN DPS_NFS-e 1.02", header=COLUMNS):
    workbook = Workbook()
    reception = workbook.active
    reception.title = "RN_RECEP_DPS"
    reception.append(["#", "REGRAS DE NEGÓCIO", None, "APLIC.", "EFEITO", "CÓD. ERRO", "MSG. ERRO", "NOTAS EXPLICATIVAS"])
    reception.append([1, "Certificado revogado", None, "Obrig.", "Rej.", "E1207", "Certificado revogado.", "-"])
    sheet = workbook.create_sheet(main_sheet)
    for row in (HEADER, SUBHEADER, header, *rows):
        sheet.append(row)
    sheet.merge_cells("B5:B6")
    sheet.merge_cells("C5:C6")
    workbook.save(path)
    return path


@pytest.fixture
def annex(tmp_path):
    return write_annex(tmp_path / "anexo-i-v1.02-20261210.xlsx")


@pytest.fixture
def run(monkeypatch, capsys, tmp_path, annex):
    def run(*args, annex=annex):
        source = [] if "--pendentes" in args else ["--anexo", str(annex)]
        monkeypatch.setattr(sys, "argv", ["build_errors.py", "--saida", str(tmp_path / "erros"), *source, *args])
        build_errors.main()
        return capsys.readouterr().out
    return run


@pytest.fixture
def errors(tmp_path):
    return tmp_path / "erros"


def names(folder):
    return sorted(path.name for path in folder.iterdir())


def fill(path, approve=False):
    # Como o analista edita; com BOM e CRLF, como o Bloco de Notas pode gravar
    content = path.read_text(encoding="utf-8").replace("(a preencher)", "Texto do analista.")
    if approve:
        content = content.replace('status: rascunho\naprovada_por: ""\naprovada_em: ""',
                                  'status: aprovada\naprovada_por: "Fulana"\naprovada_em: 2026-12-21')
    path.write_bytes(b"\xef\xbb\xbf" + content.replace("\n", "\r\n").encode())


# --- leitura do Anexo -------------------------------------------------------------------

def test_reads_the_rules_of_both_sheets(annex):
    rules = read_annex(annex)
    assert sorted(rules) == ["E0006", "E0008", "E1207", "E1294"]
    [rule] = rules["E0008"]
    assert rule.message == "Data de emissão inválida."
    assert rule.rule == "Regra da data.\nSegunda linha."
    assert (rule.field, rule.level, rule.notes, rule.applies) == (f"{PATH}dhEmi", "1", "Ver o fuso.", "sim")


def test_merged_field_is_inherited_by_the_rows_below(annex):
    [rule] = read_annex(annex)["E1294"]
    assert rule.field == f"{PATH}dhEmi"
    assert rule.applies == "não"


def test_hidden_old_column_is_ignored(annex):
    """Na v1.02 a coluna do prestador aparece duas vezes: a da versão anterior ficou oculta."""
    workbook = load_workbook(annex)
    sheet = workbook["RN DPS_NFS-e 1.02"]
    sheet["N2"] = SUBHEADER[10]
    sheet["N4"] = "X"  # o valor novo; na coluna K, a antiga, está V
    sheet.column_dimensions["K"].hidden = True
    workbook.save(annex)
    assert read_annex(annex)["E0006"][0].applies == "não"


def test_same_code_in_two_rules(tmp_path):
    annex = write_annex(tmp_path / "a.xlsx", [*ROWS, rule_row("E0006", "Outra mensagem.", "Outra regra.")])
    assert [rule.message for rule in read_annex(annex)["E0006"]] == ["Ambiente diverge.", "Outra mensagem."]


@pytest.mark.parametrize("change, message", [
    ({"main_sheet": "Regras"}, "esperava uma aba de regras da DPS/NFS-e"),
    ({"header": [*COLUMNS[:7], "CÓDIGO", "MSG. ERRO"]}, "colunas não encontradas .CÓD. ERRO"),
    ({"rows": []}, "nenhum código de erro"),
])
def test_annex_in_another_format_stops_the_script(tmp_path, change, message):
    with pytest.raises(SystemExit, match=message):
        read_annex(write_annex(tmp_path / "a.xlsx", **change))


# --- criação ----------------------------------------------------------------------------

def test_creates_one_draft_per_code(run, errors):
    assert "4 criados, 0 mantidos" in run()
    assert names(errors) == ["E0006.md", "E0008.md", "E1207.md", "E1294.md"]
    content = (errors / "E0008.md").read_text(encoding="utf-8")
    fields = frontmatter(content)
    assert (fields["codigo"], fields["status"], fields["anexo"]) == ("E0008", "rascunho", "Anexo I v1.02 (20261210)")
    assert fields["conferida_na_emissao"] == "sim"
    assert frontmatter((errors / "E1294.md").read_text(encoding="utf-8"))["conferida_na_emissao"] == "não"
    assert "> Data de emissão inválida." in content and "> Regra da data.\n> Segunda linha." in content


def test_only_the_codes_given(run, errors):
    run("e0008")
    assert names(errors) == ["E0008.md"]


def test_unknown_code_writes_nothing(run, errors):
    with pytest.raises(SystemExit, match="E9999"):
        run("E0008", "E9999")
    assert not errors.exists()


# --- arquivo existente ------------------------------------------------------------------

def test_existing_file_is_never_rewritten(run, errors):
    run()
    fill(errors / "E0008.md", approve=True)
    before = {path.name: path.read_bytes() for path in errors.iterdir()}
    output = run()
    assert "0 criados, 4 mantidos" in output
    # Nem as edições fora do trecho oficial nem o CRLF contam como diferença
    assert "Diferentes" not in output
    assert {path.name: path.read_bytes() for path in errors.iterdir()} == before


def test_line_breaks_in_the_official_block_are_not_a_change(run, errors):
    """Um editor pode juntar as linhas da citação: o texto da regra continua o mesmo."""
    run()
    path = errors / "E0008.md"
    path.write_text(path.read_text(encoding="utf-8").replace("Regra da data.\n> Segunda", "Regra da data. Segunda"),
                    encoding="utf-8")
    assert "Diferentes" not in run()


def test_file_renamed_by_hand_is_found_by_the_code(run, errors):
    run()
    (errors / "E0008.md").rename(errors / "E0008 - data de emissão.md")
    assert "0 criados" in run()


def test_two_files_for_the_same_code_block_both(run, errors):
    run()
    (errors / "E0008.md").rename(errors / "E0008 - a.md")
    (errors / "E0008 - b.md").write_bytes((errors / "E0008 - a.md").read_bytes())
    output = run()
    assert "0 criados" in output and "E0008: mais de um arquivo" in output


def test_new_annex_only_warns(run, errors, tmp_path):
    run()
    before = {path.name: path.read_bytes() for path in errors.iterdir()}
    changed = [ROWS[0], rule_row("E0008", "Mensagem de 2027.", "Regra da data.\nSegunda linha.", PATH, "dhEmi",
                                 notes="Ver o fuso."), rule_row("E0010", "Série inválida.", "Regra da série.")]
    output = run(annex=write_annex(tmp_path / "anexo-i-v1.03-20270115.xlsx", changed))
    assert "1 criados, 3 mantidos" in output
    assert "Diferentes do Anexo I v1.03 (20270115)" in output
    assert "E0008.md\n  - mensagem nova: Mensagem de 2027." in output
    assert "regra nova" not in output  # a regra não mudou
    assert "E0006.md" not in output  # sem mudança: a versão nova sozinha não é aviso
    assert "E1294.md: o código não está mais no Anexo I v1.03" in output
    assert {name: (errors / name).read_bytes() for name in before} == before


def test_file_written_by_hand_for_a_code_outside_the_annex(run, errors):
    """Códigos de outras APIs (ex.: E2401) não estão no Anexo I: o script não reclama deles."""
    run()
    (errors / "E2401.md").write_text("# E2401\n", encoding="utf-8")
    assert "E2401" not in run()


# --- pendentes --------------------------------------------------------------------------

def test_pending_separates_untouched_from_in_review(run, errors):
    run()
    fill(errors / "E0006.md", approve=True)
    fill(errors / "E0008.md")
    before = {path.name: path.read_bytes() for path in errors.iterdir()}
    output = run("--pendentes")
    assert "1 aprovados sem pendência, 1 em revisão, 2 ainda não preenchidos" in output
    assert "E0008.md [rascunho]\n  - preenchido, falta a aprovação" in output
    assert "E1207.md" not in output  # não preenchidos: só a contagem
    assert {path.name: path.read_bytes() for path in errors.iterdir()} == before


# --- o Anexo I versionado ---------------------------------------------------------------

@pytest.fixture(scope="module")
def official():
    return read_annex(latest_annex())


def test_every_code_of_the_official_annex_is_read(official):
    """494 códigos da DPS/NFS-e e 13 da recepção, na v1.02. Mudou o Anexo: confira e atualize."""
    assert len(official) == 494 + 13
    assert all(rule.message and rule.rule for rules in official.values() for rule in rules)


def test_code_hidden_under_a_merged_cell(official):
    """O E0954 está embaixo da célula mesclada do E0949: o Excel não mostra, e o openpyxl comum descarta."""
    assert "não deve ser informada" in official["E0954"][0].message
    assert len(official["E0949"]) == 1


def test_known_official_rules(official):
    assert len(official["E0653"]) == 2  # dois erros diferentes com o mesmo código
    [work_site] = official["E0372"]
    assert work_site.field == "NFSe/infNFSe/DPS/infDPS/serv/obra"
    assert "não é permitido" in work_site.message and work_site.applies == "sim"


def test_rendered_block_has_both_markers(official):
    block = build_errors.render_rules(official["E0653"])
    assert block.startswith(START_MARKER) and block.endswith(END_MARKER)
