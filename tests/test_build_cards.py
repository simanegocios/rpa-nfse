"""Fichas de serviço por cliente (build_cards.py).

As regras que mais importam aqui:

- uma ficha existente nunca é reescrita: quem a mantém são pessoas;
- o --atualizar-historico muda só o trecho entre os marcadores e mantém o resto igual,
  inclusive o BOM e o CRLF do Bloco de Notas;
- dados pessoais: só o tomador com CNPJ aparece pelo nome, e as descrições saem só das
  notas para CNPJ, só quando se repetem e com os números mascarados;
- a aprovação é de uma pessoa: o script nunca muda o status.

O acervo e a planilha de empresas são fictícios e montados no tmp_path.
"""

import sys

import pytest

import build_cards
from build_cards import (
    END_MARKER, START_MARKER, CardText, check_manual_names, find_cards, frontmatter, nickname, review_card,
)
from helpers import (
    ISSUER_CNPJ, TAKER_CNPJ, access_key, archive_event, archive_note, write_files, write_xlsx,
)

COMPANY = "EMPRESA EXEMPLO LTDA"
EMITTED_DIR = f"{COMPANY}/2026/11/Emitidas"
CARD_NAME = f"{ISSUER_CNPJ} - EMPRESA.md"
CPF = "12345678900"  # dígitos verificadores inválidos de propósito: não é de ninguém
APPROVAL = ('status: rascunho\naprovada_por: ""\naprovada_em: ""',
            'status: aprovada\naprovada_por: "Fulana Revisora"\naprovada_em: 2026-12-01')

SERVICES = [
    {"cnpj_emissor": ISSUER_CNPJ, "servico": "Consultoria", "codigo_tributacao_nacional": "17.06.01",
     "codigo_complementar_municipal": "17.06.01.001", "codigo_nbs": "1.2301.22.00",
     "descricao_do_servico": "Consultoria em gestão", "municipio_prestacao": "Rio de Janeiro/RJ", "iss_retido": "Não"},
    {"cnpj_emissor": ISSUER_CNPJ, "servico": "Treinamento", "codigo_tributacao_nacional": "17.06.01",
     "codigo_complementar_municipal": "17.06.01.002", "codigo_nbs": "1.2301.22.00",
     "municipio_prestacao": "Rio de Janeiro/RJ", "iss_retido": "Não"},
]


def key(number: int) -> str:
    return access_key(ISSUER_CNPJ, number)


@pytest.fixture
def setup(tmp_path):
    # Acervo com tomador PJ, pessoa física e exterior, e a planilha de empresas
    archive = write_files(tmp_path / "acervo", {
        f"{EMITTED_DIR}/1.xml": archive_note(key(1), 1, description="Consultoria ref. contrato 123"),
        f"{EMITTED_DIR}/2.xml": archive_note(key(2), 2, description="Consultoria ref. contrato 456"),
        # Descrição de uma nota só: não se repete, não entra na ficha
        f"{EMITTED_DIR}/3.xml": archive_note(key(3), 3, description="Projeto especial XPTO"),
        # Pessoa física: só contagem, e a descrição (repetida) não aparece
        f"{EMITTED_DIR}/4.xml": archive_note(key(4), 4, taker_cpf=CPF, taker_name="PESSOA FISICA EXEMPLO",
                                             description="Consulta da paciente MARIA SILVA"),
        f"{EMITTED_DIR}/5.xml": archive_note(key(5), 5, taker_cpf=CPF, taker_name="PESSOA FISICA EXEMPLO",
                                             description="Consulta da paciente MARIA SILVA"),
        # Exterior: só o país
        f"{EMITTED_DIR}/6.xml": archive_note(key(6), 6, taker_country="US", taker_name="ACME INC"),
        # Código que não está na planilha: pendência
        f"{EMITTED_DIR}/7.xml": archive_note(key(7), 7, municipal_code="009"),
        # Cancelada: fora da ficha
        f"{EMITTED_DIR}/8.xml": archive_note(key(8), 8, taker_name="CLIENTE CANCELADO SA"),
        f"{COMPANY}/2026/11/Eventos/c.xml": archive_event(key(8)),
    })
    companies = write_xlsx(tmp_path / "empresas.xlsx", {
        "Empresas": [{"cnpj_emissor": ISSUER_CNPJ, "razao_social": COMPANY}], "Serviços": SERVICES})
    return archive, companies, tmp_path / "fichas"


def run(monkeypatch, capsys, *args) -> str:
    monkeypatch.setattr(sys, "argv", ["build_cards.py", *map(str, args)])
    build_cards.main()
    return capsys.readouterr().out


def create(monkeypatch, capsys, setup) -> tuple[str, object]:
    archive, companies, cards = setup
    output = run(monkeypatch, capsys, archive, "--saida", cards, "--empresas", companies)
    return output, cards / CARD_NAME


def as_notepad(path, text):
    # Como o Bloco de Notas pode gravar: BOM e CRLF
    path.write_bytes(b"\xef\xbb\xbf" + text.replace("\n", "\r\n").encode("utf-8"))


# --- criação ----------------------------------------------------------------------------

def test_creates_one_draft_card_per_company(monkeypatch, capsys, setup):
    output, card = create(monkeypatch, capsys, setup)
    assert "1 criadas" in output
    assert [path.name for path in setup[2].iterdir()] == [CARD_NAME]
    text = card.read_text(encoding="utf-8")
    assert frontmatter(text)["status"] == "rascunho"
    assert START_MARKER in text and END_MARKER in text
    # Dois serviços cadastrados: a escolha fica para a equipe preencher
    assert "- **Consultoria**: (a preencher)" in text and "- **Treinamento**: (a preencher)" in text
    assert "1 fichas ainda não aprovadas" in output


def test_card_lists_pending_items(monkeypatch, capsys, setup):
    text = create(monkeypatch, capsys, setup)[1].read_text(encoding="utf-8")
    assert "sem serviço cadastrado: código 17.06.01.009" in text
    assert "serviço **Treinamento** sem notas no período" in text


# --- dados pessoais ---------------------------------------------------------------------

def test_only_takers_with_cnpj_appear_by_name(monkeypatch, capsys, setup):
    text = create(monkeypatch, capsys, setup)[1].read_text(encoding="utf-8")
    assert "CLIENTE EXEMPLO SA" in text and "01.685.053/0001-56" in text
    for hidden in ("PESSOA FISICA EXEMPLO", CPF, "123.456.789-00", "ACME INC", "CLIENTE CANCELADO SA"):
        assert hidden not in text
    assert "Pessoas físicas ou tomador não informado: 2 notas" in text
    assert "Tomadores no exterior (Estados Unidos)" in text


def test_descriptions_only_repeated_for_cnpj_and_with_numbers_masked(monkeypatch, capsys, setup):
    text = create(monkeypatch, capsys, setup)[1].read_text(encoding="utf-8")
    assert '"Consultoria ref. contrato #"' in text
    for hidden in ("contrato 123", "contrato 456", "Projeto especial XPTO", "MARIA SILVA"):
        assert hidden not in text


# --- ficha existente --------------------------------------------------------------------

def test_existing_card_is_never_rewritten(monkeypatch, capsys, setup):
    archive, companies, cards = setup
    _, card = create(monkeypatch, capsys, setup)
    as_notepad(card, card.read_text(encoding="utf-8").replace("## Cuidados\n\n(a preencher)",
                                                               "## Cuidados\n\nConferir o contrato."))
    before = card.read_bytes()
    # Um XML novo no acervo não muda nada sem --atualizar-historico
    write_files(archive, {f"{EMITTED_DIR}/9.xml": archive_note(key(9), 9)})
    output = run(monkeypatch, capsys, archive, "--saida", cards, "--empresas", companies)
    assert card.read_bytes() == before
    assert "0 criadas, 0 com o histórico refeito, 1 mantidas sem alteração" in output


def test_card_renamed_by_hand_is_found_by_the_cnpj(monkeypatch, capsys, setup):
    archive, companies, cards = setup
    _, card = create(monkeypatch, capsys, setup)
    renamed = card.rename(cards / f"{ISSUER_CNPJ} - Empresa Exemplo (cliente desde 2020).md")
    run(monkeypatch, capsys, archive, "--saida", cards, "--empresas", companies)
    assert [path.name for path in cards.iterdir()] == [renamed.name]


def test_two_cards_for_the_same_cnpj_block_both(monkeypatch, capsys, setup):
    archive, companies, cards = setup
    _, card = create(monkeypatch, capsys, setup)
    # Nenhuma das duas com o nome padrão: se a proteção falhasse, surgiria uma terceira
    card = card.rename(cards / f"{ISSUER_CNPJ} - Empresa Exemplo.md")
    (cards / f"{ISSUER_CNPJ} - copia.md").write_bytes(card.read_bytes())
    before = {path.name: path.read_bytes() for path in cards.iterdir()}
    output = run(monkeypatch, capsys, archive, "--saida", cards, "--empresas", companies, "--atualizar-historico")
    assert {path.name: path.read_bytes() for path in cards.iterdir()} == before
    assert "mais de uma ficha" in output and "nenhuma foi alterada" in output


def test_card_not_in_utf8_is_left_alone(monkeypatch, capsys, setup):
    archive, companies, cards = setup
    _, card = create(monkeypatch, capsys, setup)
    # Gravada em ANSI (cp1252) por outro editor
    card.write_bytes(f"# {COMPANY}\n\nAtenção: conferir a emissão.\n".encode("cp1252"))
    before = card.read_bytes()
    output = run(monkeypatch, capsys, archive, "--saida", cards, "--empresas", companies, "--atualizar-historico")
    assert card.read_bytes() == before
    assert "não está em UTF-8" in output


# --- --atualizar-historico --------------------------------------------------------------

def test_refresh_changes_only_the_generated_part(monkeypatch, capsys, setup):
    archive, companies, cards = setup
    _, card = create(monkeypatch, capsys, setup)
    edited = card.read_text(encoding="utf-8").replace(*APPROVAL).replace(
        "## Cuidados\n\n(a preencher)", "## Cuidados\n\nConferir o contrato.")
    as_notepad(card, edited)
    write_files(archive, {f"{EMITTED_DIR}/9.xml": archive_note(key(9), 9)})

    output = run(monkeypatch, capsys, archive, "--saida", cards, "--empresas", companies, "--atualizar-historico")
    assert "1 com o histórico refeito" in output
    raw = card.read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf")
    assert raw.count(b"\n") == raw.count(b"\r\n")  # continua todo em CRLF
    after = CardText.read(card).text

    start, end = edited.index(START_MARKER), edited.index(END_MARKER) + len(END_MARKER)
    new_start, new_end = after.index(START_MARKER), after.index(END_MARKER) + len(END_MARKER)
    # Antes do trecho gerado: igual, inclusive a aprovação, que só uma pessoa muda
    assert after[:new_start] == edited[:start]
    assert frontmatter(after)["status"] == "aprovada"
    # O trecho gerado foi refeito com a nota nova
    assert "Notas emitidas e ativas do acervo: 8" in after[new_start:new_end]
    # Depois do trecho: igual, mais uma linha no "Histórico de alterações"
    tail = after[new_end:]
    assert tail.startswith(edited[end:])
    assert tail[len(edited[end:]):].startswith("- ") and "retrato do histórico refeito (8 notas" in tail


def test_refresh_only_the_cnpjs_given(monkeypatch, capsys, setup):
    archive, companies, cards = setup
    _, card = create(monkeypatch, capsys, setup)
    before = card.read_bytes()
    run(monkeypatch, capsys, archive, "--saida", cards, "--empresas", companies,
        "--atualizar-historico", "01.685.053/0001-56")
    assert card.read_bytes() == before


def test_card_without_markers_is_left_alone(monkeypatch, capsys, setup):
    archive, companies, cards = setup
    _, card = create(monkeypatch, capsys, setup)
    card.write_text(card.read_text(encoding="utf-8").replace(START_MARKER, "<!-- inicio"), encoding="utf-8")
    before = card.read_bytes()
    output = run(monkeypatch, capsys, archive, "--saida", cards, "--empresas", companies, "--atualizar-historico")
    assert card.read_bytes() == before
    assert "sem os marcadores do retrato do histórico" in output


# --- aprovação e --pendentes ------------------------------------------------------------

def card_text(status_lines: str = "status: rascunho", choice: str = "- **Consultoria**: sempre este",
              care: str = "Conferir o contrato.") -> str:
    return "\n".join([
        "---", f'cnpj: "{ISSUER_CNPJ}"', status_lines, "---", "", "# EMPRESA", "",
        "## Qual serviço usar", "", choice, "", "## Cuidados", "", care, "",
        f"{START_MARKER} -->", "## Retrato do histórico de notas", "", "### Pendências", "", "(a preencher)", "",
        END_MARKER, "", "## Histórico de alterações", "", "- 01/12/2026: criada.", "",
    ])


APPROVED = 'status: aprovada\naprovada_por: "Fulana Revisora"\naprovada_em: 2026-12-01'


def test_approved_card_without_issues():
    # "(a preencher)" dentro do retrato do histórico não conta: é o gerador que escreve ali
    assert review_card(card_text(APPROVED), SERVICES) == ("aprovada", [])


@pytest.mark.parametrize("status_lines, expected", [
    ("", "sem o campo status no topo: vale rascunho"),
    ("status: publicada", "status 'publicada' desconhecido"),
    ('status: aprovada\naprovada_em: 2026-12-01', "aprovada sem aprovada_por"),
    ('status: aprovada\naprovada_por: "Fulana"\naprovada_em: 01/12/2026', "aprovada sem aprovada_em válida"),
])
def test_card_issues(status_lines, expected):
    _, issues = review_card(card_text(status_lines), SERVICES)
    assert any(expected in issue for issue in issues)


def test_to_fill_and_unknown_service_names_are_issues():
    status, issues = review_card(card_text(APPROVED, choice="- **Consultoria**: sim\n- **Inexistente**: não",
                                           care="(a preencher)"), SERVICES)
    assert status == "aprovada"
    assert "(a preencher) em: Cuidados" in issues
    assert any("**Inexistente**" in issue for issue in issues)


def test_service_names_are_compared_without_accent_or_case():
    target = build_cards.Company(ISSUER_CNPJ, COMPANY, [{**SERVICES[0], "servico": "Manutenção"}])
    assert check_manual_names(card_text(choice="- **MANUTENCAO**: sempre"), target) == []


def test_pending_lists_only_cards_not_yet_approved(monkeypatch, capsys, tmp_path):
    cards = tmp_path / "fichas"
    cards.mkdir()
    (cards / f"{ISSUER_CNPJ} - EMPRESA.md").write_text(card_text(APPROVED), encoding="utf-8")
    as_notepad(cards / f"{TAKER_CNPJ} - CLIENTE.md", card_text().replace(ISSUER_CNPJ, TAKER_CNPJ))
    output = run(monkeypatch, capsys, "--pendentes", "--saida", cards)
    assert "1 aprovadas sem pendência, 1 pendentes" in output
    assert f"{TAKER_CNPJ} - CLIENTE.md [rascunho]" in output
    # --pendentes só lê
    assert sorted(path.name for path in cards.iterdir()) == [f"{TAKER_CNPJ} - CLIENTE.md", f"{ISSUER_CNPJ} - EMPRESA.md"]


# --- arquivos ---------------------------------------------------------------------------

def test_find_cards_by_cnpj_or_cpf_at_the_start_of_the_name(tmp_path):
    for name in (f"{ISSUER_CNPJ} - EMPRESA.md", f"{CPF} - PROFISSIONAL.md", "anotacoes.md", f"x{TAKER_CNPJ}.md"):
        (tmp_path / name).write_text("", encoding="utf-8")
    cards, duplicated = find_cards(tmp_path)
    assert sorted(cards) == [ISSUER_CNPJ, CPF]
    assert duplicated == []


def test_card_text_keeps_bom_and_crlf(tmp_path):
    path = tmp_path / "ficha.md"
    as_notepad(path, "# Título\n\nAção.\n")
    original = path.read_bytes()
    card = CardText.read(path)
    assert card.text == "# Título\n\nAção.\n"
    card.write(path)
    assert path.read_bytes() == original


def test_nickname_from_the_company_name():
    assert nickname("EMPRESA EXEMPLO LTDA") == "EMPRESA"
    assert nickname("AAA CORRETORA DE SEGUROS") == "AAA CORRETORA"
    assert nickname("") == "SEM NOME"
