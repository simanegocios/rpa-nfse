"""Testes da conferência da documentação oficial no gov.br (check_gov_docs.py), sem rede.

A função fetch, que faz o pedido HTTP, é trocada por um portal simulado: duas páginas no
mesmo formato das reais (links num JSON com "/" e aspas escapados) e o conteúdo de cada
arquivo. Tudo é gravado no tmp_path. As regras que mais importam:

- sem --baixar, nada é gravado;
- um documento nunca é sobrescrito, e conteúdo inesperado nunca é gravado;
- uma mudança na página é erro, nunca "nada novo".

O último teste confere os documentos versionados em docs/gov-docs/.
"""

import hashlib
import json
import sys

import pytest

import check_gov_docs
from check_gov_docs import DOWNLOAD_SUFFIX, PAGES, GovDocsError, describe_version, parse_page, tracked_label
from helpers import REPO_ROOT

CURRENT, RTC = PAGES
ANNEX_I = "anexo-i-sefin-adn-dps-nfse-snnfse-v1-02-20261210.xlsx"
ANNEX_I_OLD = "anexo-i-sefin-adn-dps-nfse-snnfse-v1.01-20260209.xlsx"
ANNEX_I_REPLACED = "anexo-i-sefin-adn-dps-nfse-snnfse-v1.02-20261208.xlsx"
ANNEX_C = "anexo-c-indop-ibscbs-snnfse-v1.01.xlsx"
NT_008 = "nt-008-se-cgnfse-danfse-20261215-v-1-03-01.pdf"
TRACKED_FILES = [ANNEX_I_OLD, ANNEX_I, "anexo-a-municipio-ibge-v1.00-20251210.xlsx",
                 "anexo-b-nbs2-lista-servico-v1.01-20260122.xlsx", "esquemas-xsd-v1.02-20261208.zip"]


def page_html(page_url: str, in_text: list[str], only_listed: list[str] = (), modified: str = "18/12/2026 16:40") -> str:
    # O texto da página traz os links em href; a listagem da pasta, em "@id"
    links = "".join(f'<a href=\\"{page_url}/{name}\\">x</a>' for name in in_text)
    listing = ",".join(f'{{"@id":"{page_url}/{name}"}}' for name in (*in_text, *only_listed))
    data = f'{{"text":"{links}","items":[{listing}]}}'.replace("/", "\\u002F")
    return f"<span>Modificado em {modified}</span><script>window.__data={data}</script>"


class Portal:
    # As páginas e os arquivos publicados; content troca o conteúdo de um arquivo
    def __init__(self):
        self.pages = {CURRENT: page_html(CURRENT, [*TRACKED_FILES, ANNEX_C], [ANNEX_I_REPLACED]),
                      RTC: page_html(RTC, [NT_008])}
        self.content: dict[str, bytes] = {}
        self.downloads: list[str] = []

    def fetch(self, context, url: str) -> bytes:
        if url in self.pages:
            return self.pages[url].encode()
        # O link sem o sufixo abre um visualizador em HTML, também com status 200
        if not url.endswith(DOWNLOAD_SUFFIX):
            return b"<!doctype html>"
        name = url.removesuffix(DOWNLOAD_SUFFIX).rsplit("/", 1)[-1]
        self.downloads.append(name)
        return self.content.get(name, (b"%PDF " if name.endswith(".pdf") else b"PK ") + name.encode())


@pytest.fixture
def portal(monkeypatch, tmp_path):
    portal = Portal()
    monkeypatch.setattr(check_gov_docs, "fetch", portal.fetch)
    monkeypatch.setattr(check_gov_docs, "DOCS_DIR", tmp_path / "gov-docs")
    return portal


@pytest.fixture
def run(monkeypatch, capsys, portal):
    # Roda o main() e devolve (código de saída, texto do terminal)
    def run(*args):
        monkeypatch.setattr(sys, "argv", ["check_gov_docs.py", *args])
        try:
            check_gov_docs.main()
            code = 0
        except SystemExit as error:
            code = error.code
        return code, capsys.readouterr().out
    return run


@pytest.fixture
def docs(tmp_path):
    return tmp_path / "gov-docs"


def snapshot(folder) -> dict[str, bytes]:
    return {path.name: path.read_bytes() for path in folder.iterdir()}


def forget(docs, name: str):
    # Apaga a entrada do documento no manifesto, sem mexer no arquivo
    path = docs / "fontes.json"
    data = json.loads(path.read_text(encoding="utf-8"))
    data["documentos"] = [entry for entry in data["documentos"] if entry["nome"] != name]
    path.write_text(json.dumps(data), encoding="utf-8")


# --- nomes e versões --------------------------------------------------------------------

@pytest.mark.parametrize("name, expected", [
    (ANNEX_I, "v1.02 (20261210)"),  # a data não pode ser lida como parte da versão
    (ANNEX_I_OLD, "v1.01 (20260209)"),
    (NT_008, "v1.03.01 (20261215)"),
    ("nt-008-se-cgnfse-danfse-20260505.pdf", "sem versão no nome (20260505)"),
])
def test_version_in_the_file_name(name, expected):
    assert describe_version(name) == expected


@pytest.mark.parametrize("name, expected", [
    (ANNEX_I, "Anexo I"),
    ("ANEXO_I-SEFIN_ADN-v1.03.xlsx", "Anexo I"),
    ("anexo-ii-sefin-adn-v1.02-20261208.xlsx", None),
    ("anexo-iv-adn-snnfse-v1.00-20251216.xlsx", None),
    ("nota-tecnica-008-se-cgnfse-v2-00.pdf", "NT 008"),  # o portal já usou os dois prefixos
    ("nt-009-se-cgnfse-v1-02.pdf", None),
    ("esquemas-xsd-v1.01-20260209.zip", None),  # só a partir da 1.02
    ("esquemas-xsd-v1.03-20270101.zip", "Esquemas XSD"),
])
def test_which_documents_are_tracked(name, expected):
    assert tracked_label(name) == expected


# --- leitura da página ------------------------------------------------------------------

def test_page_separates_text_links_from_the_folder_listing():
    modified, documents = parse_page(CURRENT, page_html(CURRENT, [ANNEX_I], [ANNEX_I_REPLACED]), "2026-12-21")
    assert modified == "18/12/2026 16:40"
    assert {d.nome: d.no_texto for d in documents} == {ANNEX_I: True, ANNEX_I_REPLACED: False}
    assert documents[0].url == f"{CURRENT}/{ANNEX_I}"


@pytest.mark.parametrize("link, message", [
    (f"https://exemplo.invalid/{ANNEX_I}", "fora do gov.br"),
    (f"{CURRENT}/anexo-i-..%5C..%5Cx.xlsx", "nome de arquivo inesperado"),
])
def test_suspicious_link_of_a_tracked_document_is_refused(link, message):
    """O nome do link vira arquivo local: não pode apontar para outra pasta nem outro site."""
    with pytest.raises(GovDocsError, match=message):
        parse_page(CURRENT, f'<a href="{link}">x</a>', "2026-12-21")


# --- conferir e baixar ------------------------------------------------------------------

def test_check_only_reads(run, portal, docs):
    code, output = run()
    assert code == 1
    assert "Anexo I v1.02 (20261210): novo; não temos nenhuma versão" in output
    assert "NT 008 v1.03.01 (20261215): novo" in output
    assert not docs.exists() and portal.downloads == []


def test_download_saves_only_the_tracked_documents(run, docs):
    assert run("--baixar")[0] == 0
    assert set(snapshot(docs)) == {*TRACKED_FILES, NT_008, "fontes.json", "SHA256SUMS", "LEIAME.md"}
    sums = (docs / "SHA256SUMS").read_bytes()
    assert b"\r" not in sums  # com CRLF o sha256sum -c não acha os arquivos
    for line in sums.decode().splitlines():
        digest, name = line.split("  ")
        assert hashlib.sha256((docs / name).read_bytes()).hexdigest() == digest
    readme = (docs / "LEIAME.md").read_text(encoding="utf-8")
    assert f"- URL: {CURRENT}/{ANNEX_I}\n- Baixado em: " in readme
    assert f"[{ANNEX_I_REPLACED}]({CURRENT}/{ANNEX_I_REPLACED}) (só na listagem)" in readme


def test_nothing_new_after_downloading(run, docs):
    run("--baixar")
    before = snapshot(docs)
    code, output = run()
    assert code == 0 and "nada novo" in output
    run("--baixar")
    assert snapshot(docs) == before


def test_new_version_is_added_next_to_the_old_one(run, portal, docs):
    """A produção aceita os leiautes 1.01 e 1.02 ao mesmo tempo: a versão anterior fica."""
    run("--baixar")
    new = "anexo-i-sefin-adn-dps-nfse-snnfse-v1.03-20270115.xlsx"
    portal.pages[CURRENT] = portal.pages[CURRENT].replace(ANNEX_I, new)
    code, output = run()
    assert code == 1
    assert "Anexo I v1.03 (20270115): novo; temos v1.01 (20260209), v1.02 (20261210)" in output
    assert "Saíram do texto da página" in output
    assert run("--baixar")[0] == 0
    assert {ANNEX_I, new} <= set(snapshot(docs))
    assert ANNEX_I in (docs / "SHA256SUMS").read_text(encoding="utf-8")


def test_new_untracked_document_is_only_listed(run, portal):
    run("--baixar")
    portal.pages[CURRENT] = portal.pages[CURRENT].replace(ANNEX_C, "anexo-c-indop-ibscbs-snnfse-v1.02.xlsx")
    code, output = run()
    assert code == 0
    assert "anexo-c-indop-ibscbs-snnfse-v1.02.xlsx" in output


# --- nunca sobrescreve ------------------------------------------------------------------

def test_forgotten_entry_comes_back_without_rewriting_the_file(run, docs):
    run("--baixar")
    before, written_at = snapshot(docs), (docs / ANNEX_I).stat().st_mtime_ns
    forget(docs, ANNEX_I)
    assert run()[0] == 1
    code, output = run("--baixar")
    assert code == 0 and "já existia, igual ao publicado" in output
    assert (docs / ANNEX_I).stat().st_mtime_ns == written_at
    assert snapshot(docs) == before


def test_existing_file_with_other_content_is_kept(run, docs):
    run("--baixar")
    forget(docs, ANNEX_I)
    (docs / ANNEX_I).write_bytes(b"PK outro")
    code, output = run("--baixar")
    assert code == 1 and "já existe com outro conteúdo" in output
    assert (docs / ANNEX_I).read_bytes() == b"PK outro"


def test_content_replaced_at_the_portal_under_the_same_name(run, portal, docs):
    run("--baixar")
    (docs / ANNEX_I).unlink()
    portal.content[ANNEX_I] = b"PK trocado"
    code, output = run("--baixar")
    assert code == 1 and "outro conteúdo com o mesmo nome" in output
    assert not (docs / ANNEX_I).exists()


def test_edited_local_document_is_a_problem(run, docs):
    run("--baixar")
    (docs / ANNEX_I).write_bytes(b"PK editado")
    code, output = run()
    assert code == 1 and "não bate com o SHA-256 registrado" in output


def test_html_instead_of_the_file_is_not_saved(run, portal, docs):
    """O portal responde 200 também com uma página HTML: ela não pode virar um .xlsx."""
    portal.content[ANNEX_I] = b"<!doctype html>"
    code, output = run("--baixar")
    assert code == 1 and "não é do formato do arquivo" in output
    assert not (docs / ANNEX_I).exists()
    assert (docs / NT_008).exists()  # a falha de um não impede os outros


# --- a página mudou ---------------------------------------------------------------------

def test_page_without_documents_is_an_error(run, portal):
    portal.pages[RTC] = "<html>em manutenção</html>"
    assert "nenhum documento encontrado" in run()[0]


def test_tracked_document_missing_from_the_pages_is_an_error(run, portal, docs):
    run("--baixar")
    before = snapshot(docs)
    portal.pages[CURRENT] = portal.pages[CURRENT].replace("anexo-i-", "planilha-1-")
    assert "Anexo I não está mais nas páginas" in run("--baixar")[0]
    assert snapshot(docs) == before


def test_invalid_manifest_is_an_error(run, docs):
    docs.mkdir()
    (docs / "fontes.json").write_text("{", encoding="utf-8")
    assert "fontes.json inválido" in run("--baixar")[0]


# --- os documentos versionados ----------------------------------------------------------

def test_committed_documents_match_the_checksums():
    """Os documentos oficiais nunca são editados, e a pasta não tem arquivo fora do SHA256SUMS.

    Se todos falharem no Windows, confira o .gitattributes: o Git não pode trocar os fins de linha.
    """
    folder = REPO_ROOT / "docs" / "gov-docs"
    lines = (folder / "SHA256SUMS").read_bytes().decode().split("\n")
    expected = {name: digest for digest, name in (line.split("  ") for line in lines if line)}
    actual = {name: hashlib.sha256(content).hexdigest() for name, content in snapshot(folder).items()
              if name not in ("SHA256SUMS", "LEIAME.md", "fontes.json")}
    assert actual == expected
    manifest = json.loads((folder / "fontes.json").read_text(encoding="utf-8"))["documentos"]
    assert {entry["nome"]: entry["sha256"] for entry in manifest if entry["sha256"]} == expected
