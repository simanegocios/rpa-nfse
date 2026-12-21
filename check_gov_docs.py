"""Confere se há versão nova da documentação oficial da NFS-e no gov.br.

Lê as páginas de PAGES, compara os links com o manifesto docs/gov-docs/fontes.json
e mostra o que é novo. Só alguns documentos são acompanhados (TRACKED): os que os
scripts usam. Os outros aparecem na lista, mas não são baixados.

Sem argumento, só lê. Com --baixar, grava em docs/gov-docs/ os acompanhados que
faltam e atualiza fontes.json, SHA256SUMS e LEIAME.md. Os documentos nunca são
sobrescritos: um nome já existente com outro conteúdo só gera aviso.
Sai com código 1 se faltar baixar um documento acompanhado ou se houver problema.

Script de linha de comando; os arquivos são públicos (sem certificado, sem .env).
"""

import argparse
import hashlib
import http.client
import json
import re
import ssl
import urllib.request
from dataclasses import asdict, dataclass
from datetime import date
from pathlib import Path
from urllib.parse import unquote, urljoin, urlsplit

import certifi

BASE_URL = "https://www.gov.br/nfse/pt-br/biblioteca/documentacao-tecnica/"
PAGES = (BASE_URL + "documentacao-atual", BASE_URL + "rtc")
DOCS_DIR = Path(__file__).resolve().parent / "docs" / "gov-docs"
MANIFEST_NAME, SUMS_NAME, README_NAME = "fontes.json", "SHA256SUMS", "LEIAME.md"
TIMEOUT_SECONDS = 60
# O link da página abre um visualizador em HTML (com status 200), não o arquivo
DOWNLOAD_SUFFIX = "/@@download/file"

# Primeiros bytes de cada formato: o portal pode responder 200 com uma página de erro
SIGNATURES = {".xlsx": b"PK", ".zip": b"PK", ".pdf": b"%PDF"}


@dataclass(frozen=True)
class Tracked:
    label: str
    pattern: re.Pattern
    used_by: str
    since: tuple[int, ...] = ()  # versões anteriores a esta não são acompanhadas


# O separador e o "nt"/"nota-tecnica" variam de um arquivo para outro no próprio portal
TRACKED = (
    Tracked("Anexo I", re.compile(r"anexo[-_]i[-_]", re.I), "regras e códigos de erro da DPS/NFS-e"),
    Tracked("Anexo A", re.compile(r"anexo[-_]a[-_]", re.I), "municípios e países (`municipalities.py`)"),
    Tracked("Anexo B", re.compile(r"anexo[-_]b[-_]", re.I), "NBS e lista de serviços nacional"),
    Tracked("NT 008", re.compile(r"(?:nt|nota[-_]tecnica)[-_]008[-_]", re.I), "leiaute do DANFSe (`danfse_pdf.py`)"),
    Tracked("Esquemas XSD", re.compile(r"esquemas[-_]xsd[-_]", re.I), "leiaute 1.02 da DPS/NFS-e", since=(1, 2)),
)

VERSION_RE = re.compile(r"v[-.]?(\d+)[-.](\d{1,2})(?:[-.](\d{1,2}))?(?!\d)", re.I)
DATE_RE = re.compile(r"(?<!\d)20\d{6}(?!\d)")
MODIFIED_RE = re.compile(r"Modificado em (\d{2}/\d{2}/\d{4} \d{2}:\d{2})")
# O nome vira arquivo local: nada de barra, espaço ou caractere especial
SAFE_NAME_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]*")


class GovDocsError(Exception):
    pass


@dataclass
class Document:
    # Os nomes dos campos são as chaves do fontes.json
    nome: str
    url: str
    pagina: str
    acompanhado: str | None  # label do Tracked
    no_texto: bool  # False: só na listagem da pasta, em geral uma versão substituída
    visto_em: str
    baixado_em: str | None = None
    sha256: str | None = None


def version_of(name: str) -> tuple[int, ...]:
    match = VERSION_RE.search(name)
    return tuple(int(part) for part in match.groups() if part) if match else ()


def describe_version(name: str) -> str:
    match, day = VERSION_RE.search(name), DATE_RE.search(name)
    version = "v" + ".".join(part for part in match.groups() if part) if match else "sem versão no nome"
    return f"{version} ({day.group()})" if day else version


def tracked_label(name: str) -> str | None:
    for tracked in TRACKED:
        if tracked.pattern.match(name):
            version = version_of(name)
            # Sem versão no nome, acompanha: melhor um aviso a mais que perder um documento
            return tracked.label if not version or version >= tracked.since else None
    return None


def fetch(context: ssl.SSLContext, url: str) -> bytes:
    request = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (compatible; check-gov-docs)"})
    try:
        with urllib.request.urlopen(request, context=context, timeout=TIMEOUT_SECONDS) as response:
            return response.read()
    # URLError, HTTPError e tempo esgotado são OSError
    except (OSError, http.client.HTTPException) as error:
        raise GovDocsError(f"{url}: {error}") from None


def parse_page(page_url: str, html: str, today: str) -> tuple[str | None, list[Document]]:
    # O conteúdo da página vem num JSON dentro do HTML, com "/" e aspas escapados. O
    # texto traz os links em href; a listagem da pasta, em "@id", inclusive os
    # arquivos já substituídos que o texto não mostra mais
    text = html.replace("\\u002F", "/").replace('\\"', '"')
    found: dict[str, bool] = {}
    for pattern, in_text in ((r'href="([^"]+)"', True), (r'"@id":"([^"]+)"', False)):
        for link in re.findall(pattern, text):
            url = urljoin(page_url, link.strip()).partition("#")[0]
            if Path(urlsplit(url).path).suffix.lower() in SIGNATURES:
                found.setdefault(url, in_text)
    documents = []
    for url, in_text in found.items():
        parts = urlsplit(url)
        name = unquote(parts.path.rsplit("/", 1)[-1])
        label = tracked_label(name)
        if label and (parts.scheme, parts.hostname) != ("https", "www.gov.br"):
            raise GovDocsError(f"{label} aponta para fora do gov.br, confira à mão: {url}")
        if label and not SAFE_NAME_RE.fullmatch(name):
            raise GovDocsError(f"{label} com nome de arquivo inesperado, confira à mão: {url}")
        documents.append(Document(name, url, page_url, label, in_text, today))
    modified = MODIFIED_RE.search(text)
    return (modified.group(1) if modified else None), documents


def read_pages(context: ssl.SSLContext, today: str) -> tuple[dict[str, str | None], dict[str, Document]]:
    modified, documents = {}, {}
    for page_url in PAGES:
        html = fetch(context, page_url).decode("utf-8", errors="replace")
        modified[page_url], page_documents = parse_page(page_url, html, today)
        if not page_documents:
            raise GovDocsError(f"nenhum documento encontrado em {page_url}: o formato da página mudou?")
        for document in page_documents:
            known = documents.setdefault(document.url, document)
            known.no_texto = known.no_texto or document.no_texto
    # Sem isto, uma mudança no nome dos arquivos passaria por "nada novo"
    for tracked in TRACKED:
        if not any(d.acompanhado == tracked.label and d.no_texto for d in documents.values()):
            raise GovDocsError(f"{tracked.label} não está mais nas páginas: o nome do arquivo mudou? (ver TRACKED)")
    return modified, documents


def read_manifest() -> tuple[dict[str, str | None], dict[str, Document]]:
    path = DOCS_DIR / MANIFEST_NAME
    if not path.exists():
        return {}, {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data["paginas"], {entry["url"]: Document(**entry) for entry in data["documentos"]}
    except (ValueError, KeyError, TypeError) as error:
        raise GovDocsError(f"{path} inválido: {error!r}") from None


def sha256_of(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def is_saved(document: Document) -> bool:
    return document.sha256 is not None and (DOCS_DIR / document.nome).exists()


def merge(known: dict[str, Document], current: dict[str, Document]) -> dict[str, Document]:
    # Um documento que saiu das páginas continua no manifesto, porque o arquivo fica
    merged = {url: Document(**{**asdict(old), "no_texto": False}) for url, old in known.items()}
    for url, document in current.items():
        old = known.get(url)
        if old:
            document = Document(**{**asdict(document), "visto_em": old.visto_em,
                                   "baixado_em": old.baixado_em, "sha256": old.sha256})
        merged[url] = document
    return merged


def download(context: ssl.SSLContext, document: Document, today: str) -> str:
    # Devolve o que foi feito; só preenche o sha256 do documento se ele ficou salvo
    content = fetch(context, document.url + DOWNLOAD_SUFFIX)
    if not content.startswith(SIGNATURES[Path(document.nome).suffix.lower()]):
        raise GovDocsError(f"{document.nome}: o conteúdo baixado não é do formato do arquivo")
    digest = hashlib.sha256(content).hexdigest()
    path = DOCS_DIR / document.nome
    if document.sha256 not in (None, digest):
        raise GovDocsError(f"{document.nome}: o gov.br publica hoje outro conteúdo com o mesmo nome. Nada foi gravado")
    if path.exists():
        if sha256_of(path) != digest:
            raise GovDocsError(f"{document.nome}: já existe com outro conteúdo. Nada foi gravado")
        action = "já existia, igual ao publicado"
    else:
        DOCS_DIR.mkdir(parents=True, exist_ok=True)
        # Troca atômica: uma execução interrompida não deixa documento pela metade
        partial = path.with_name(path.name + ".parcial")
        partial.write_bytes(content)
        partial.rename(path)
        action = "gravado"
    document.sha256, document.baixado_em = digest, document.baixado_em or today
    return action


def render_readme(documents: list[Document]) -> str:
    used_by = {tracked.label: tracked.used_by for tracked in TRACKED}
    lines = [
        "# Documentação oficial do Sistema Nacional NFS-e",
        "",
        "Gerado pelo `check_gov_docs.py --baixar`: não edite à mão. Os documentos vêm das páginas:",
        "",
        *(f"- {page}" for page in PAGES),
        "",
        "Licença: as páginas declaram que o conteúdo está sob a Creative Commons",
        "Atribuição-SemDerivações 3.0 Não Adaptada",
        "(https://creativecommons.org/licenses/by-nd/3.0/deed.pt_BR). Aqui os arquivos são",
        "redistribuídos sem alteração e nunca são editados. O `SHA256SUMS` confere cada um",
        "(`sha256sum -c SHA256SUMS`, no Git Bash). Versão nova entra como arquivo novo, sem",
        "apagar a anterior. O link abre a página do documento no portal; o arquivo em si vem de",
        f"`<URL>{DOWNLOAD_SUFFIX}`.",
        "",
        "## Documentos nesta pasta",
    ]
    for document in documents:
        if document.sha256:
            lines += ["", f"### `{document.nome}`", "",
                      f"- {document.acompanhado} {describe_version(document.nome)}: "
                      f"{used_by.get(document.acompanhado, 'não é mais acompanhado')}",
                      f"- URL: {document.url}", f"- Baixado em: {document.baixado_em}"]
            if not document.no_texto:
                lines.append("- Não está mais no texto da página (substituído ou retirado)")
    lines += ["", "## Vistos nas páginas, não baixados", "",
              "\"Só na listagem\": o arquivo está na pasta do portal, mas o texto da página não aponta",
              "para ele. Em geral é uma versão substituída.", ""]
    lines += [f"- [{d.nome}]({d.url}){'' if d.no_texto else ' (só na listagem)'}"
              for d in documents if not d.sha256]
    return "\n".join(lines) + "\n"


def write_index(modified: dict[str, str | None], merged: dict[str, Document]) -> None:
    documents = sorted(merged.values(), key=lambda document: (document.nome.lower(), document.url))
    saved = {document.nome: document.sha256 for document in documents if document.sha256}
    manifest = {"paginas": modified, "documentos": [asdict(document) for document in documents]}
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    for name, text in (
        (SUMS_NAME, "".join(f"{digest}  {name}\n" for name, digest in saved.items())),
        (README_NAME, render_readme(documents)),
        (MANIFEST_NAME, json.dumps(manifest, ensure_ascii=False, indent=2) + "\n"),
    ):
        # newline="\n": com CRLF o sha256sum -c não acha os arquivos
        (DOCS_DIR / name).write_text(text, encoding="utf-8", newline="\n")


def print_news(known: dict[str, Document], merged: dict[str, Document], pending: list[Document]) -> None:
    if not pending:
        print("  nada novo")
    for document in pending:
        saved = sorted({describe_version(d.nome) for d in merged.values()
                        if d.acompanhado == document.acompanhado and is_saved(d)})
        have = f"temos {', '.join(saved)}" if saved else "não temos nenhuma versão"
        # Já registrado com hash, mas sem o arquivo: alguém apagou da pasta
        state = "falta o arquivo na pasta" if document.sha256 else "novo"
        print(f"  {document.acompanhado} {describe_version(document.nome)}: {state}; {have}\n    {document.url}")

    others = [d for url, d in merged.items() if url not in known and d not in pending]
    if others:
        print("\nOutros documentos novos nas páginas (não são baixados):")
        for document in sorted(others, key=lambda d: d.nome.lower()):
            print(f"  {document.nome}{'' if document.no_texto else ' (só na listagem)'}")
    removed = [d for url, d in known.items() if d.no_texto and not merged[url].no_texto]
    if removed:
        print("\nSaíram do texto da página (substituídos ou retirados):")
        for document in removed:
            print(f"  {document.nome}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Confere a documentação oficial da NFS-e no gov.br.")
    parser.add_argument("--baixar", action="store_true",
                        help="grava em docs/gov-docs/ os documentos acompanhados que faltam")
    args = parser.parse_args()
    today = date.today().isoformat()
    # Mesmo pacote de CAs do nfse_api.py: o repositório do Windows pode não ter a raiz
    context = ssl.create_default_context(cafile=certifi.where())

    try:
        known_modified, known = read_manifest()
        modified, current = read_pages(context, today)
    except GovDocsError as error:
        raise SystemExit(f"Erro: {error}") from None

    for page_url, when in modified.items():
        before = known_modified.get(page_url)
        note = f" (no último --baixar: {before})" if before and before != when else ""
        print(f"{page_url}\n  Modificado em {when or '(data não encontrada)'}{note}")

    merged = merge(known, current)
    # Conteúdo alterado na pasta: o arquivo oficial nunca é editado
    problems = [f"{d.nome}: o arquivo em {DOCS_DIR} não bate com o SHA-256 registrado"
                for d in merged.values() if is_saved(d) and sha256_of(DOCS_DIR / d.nome) != d.sha256]
    pending = [d for d in merged.values() if d.acompanhado and d.no_texto and not is_saved(d)]

    print("\nDocumentos acompanhados:")
    print_news(known, merged, pending)

    if args.baixar:
        print(f"\nBaixando para {DOCS_DIR}:")
        failed = []
        for document in pending:
            try:
                print(f"  {document.nome}: {download(context, document, today)}")
            except GovDocsError as error:
                problems.append(str(error))
                failed.append(document)
        pending = failed
        write_index(modified, merged)
        print(f"  {MANIFEST_NAME}, {SUMS_NAME} e {README_NAME} atualizados")
    elif pending:
        print("\nPara baixar: .venv\\Scripts\\python.exe check_gov_docs.py --baixar")

    if problems:
        print("\nProblemas:")
        for problem in problems:
            print(f"  {problem}")
    if pending or problems:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
