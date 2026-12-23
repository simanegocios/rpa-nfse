"""Base de erros da NFS-e (.md), um arquivo por código, para o analista e o agente de IA.

Cada arquivo (<código>.md, ex.: E0372.md) traz a regra oficial, copiada do Anexo I de
docs/gov-docs/, e as seções que uma pessoa escreve: o que significa, em linguagem
simples, e como corrigir. O ciclo de vida é o das fichas (build_cards.py):

- só cria os arquivos que faltam e nunca reescreve um que já existe;
- quando um Anexo novo muda a regra ou a mensagem de um código, só avisa, para um
  analista revisar o arquivo;
- arquivo novo nasce como rascunho, e quem aprova é uma pessoa, no frontmatter
  (status: aprovada, aprovada_por e aprovada_em);
- com --pendentes, só lista o que falta revisar, sem ler o Anexo nem gravar nada.

O arquivo é achado pelo código no começo do nome. Um código que não está no Anexo (ex.:
E2401, da consulta pela API) pode ter um arquivo escrito à mão, que o script não confere.

Só lê arquivos locais: sem rede, sem certificado e sem navegador.
"""

import argparse
import re
import sys
import warnings
from collections import defaultdict
from dataclasses import dataclass
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

import check_gov_docs
from build_cards import CHANGELOG_HEADING, STATUS_APPROVED, STATUS_DRAFT, TO_FILL, CardText, read_card, review_card
from invoices import normalize_text

ANNEX_LABEL = "Anexo I"
DEFAULT_OUTPUT = Path("solicitacoes") / "erros"
START_MARKER = "<!-- anexo:inicio"
END_MARKER = "<!-- anexo:fim -->"
CODE_PATTERN = re.compile(r"E\d{4}")
HEADER_ROWS = 3
# Coluna -> cabeçalho no Anexo. A posição muda entre as versões; as duas primeiras são
# as que identificam a tabela
REQUIRED_HEADERS = {"code": "CÓD. ERRO", "message": "MSG. ERRO", "rule": "REGRAS DE NEGÓCIO"}
OPTIONAL_HEADERS = {"path": "CAMINHO NO XML", "field": "CAMPO", "level": "NÍVEL DA REGRA"}
NOTES_HEADERS = ("OBSERVAÇÕES DE NEGÓCIO", "NOTAS EXPLICATIVAS")
APPLIES_HEADER_TERMS = ("recepção de DPS", "prestador")
APPLIES = {"V": "sim", "X": "não"}


@dataclass
class Rule:
    code: str
    message: str
    rule: str
    field: str = ""  # caminho no XML + campo
    level: str = ""
    notes: str = ""
    applies: str = ""  # sim/não: conferida na DPS enviada pelo prestador; vazio = o Anexo não diz


# ---------------------------------------------------------------- leitura do Anexo I


def latest_annex() -> Path:
    # A versão mais nova entre as baixadas pelo check_gov_docs.py
    documents = [document for document in check_gov_docs.read_manifest()[1].values()
                 if document.acompanhado == ANNEX_LABEL and check_gov_docs.is_saved(document)]
    if not documents:
        sys.exit(f"Nenhum {ANNEX_LABEL} em {check_gov_docs.DOCS_DIR}: rode check_gov_docs.py --baixar")

    def version(document):
        day = check_gov_docs.DATE_RE.search(document.nome)
        return check_gov_docs.version_of(document.nome), day.group() if day else ""
    newest = max(documents, key=version)
    path = check_gov_docs.DOCS_DIR / newest.nome
    if check_gov_docs.sha256_of(path) != newest.sha256:
        sys.exit(f"{path} não bate com o SHA-256 registrado: rode check_gov_docs.py")
    return path


def text(value: object) -> str:
    # "-" é o vazio do Anexo
    result = "" if value is None else str(value).replace("\r\n", "\n").strip()
    return "" if result == "-" else result


def read_sheet(raw_sheet, sheet) -> list[Rule]:
    # raw_sheet (read_only) traz também o valor escondido embaixo de uma célula mesclada,
    # que o modo comum descarta: na v1.02 o E0954 está embaixo do E0949 e sumiria. sheet
    # (modo comum) diz quais células são mescladas e quais colunas estão ocultas
    width = sheet.max_column
    rows = [[*row, *[None] * (width - len(row))] for row in raw_sheet.iter_rows(values_only=True)]
    for merged in sheet.merged_cells.ranges:
        # Uma mescla vertical vale para as linhas de baixo (ex.: caminho e campo do XML)
        column = merged.min_col - 1
        for row in range(max(merged.min_row, HEADER_ROWS), merged.max_row):
            if rows[row][column] is None:
                rows[row][column] = rows[merged.min_row - 1][column]

    headers: dict[str, int] = {}
    for row in rows[:HEADER_ROWS]:
        for column, value in enumerate(row):
            if value is not None:
                headers.setdefault(normalize_text(str(value)), column)
    columns = {name: headers.get(normalize_text(header))
               for name, header in {**REQUIRED_HEADERS, **OPTIONAL_HEADERS}.items()}
    missing = [REQUIRED_HEADERS[name] for name in REQUIRED_HEADERS if columns[name] is None]
    if missing:
        sys.exit(f"Aba {sheet.title!r}: colunas não encontradas ({', '.join(missing)}). O formato do Anexo mudou?")
    columns["notes"] = next((headers[normalize_text(header)] for header in NOTES_HEADERS
                             if normalize_text(header) in headers), None)
    columns["applies"] = applies_column(rows, sheet)

    def cell(row, name: str) -> str:
        return text(row[columns[name]]) if columns[name] is not None else ""

    rules: list[Rule] = []
    for row in rows[1:]:
        code = cell(row, "code").upper()
        if not CODE_PATTERN.fullmatch(code):
            continue
        rule = Rule(code, cell(row, "message"), cell(row, "rule"), "/".join(filter(None, (cell(row, "path").rstrip("/"), cell(row, "field")))),
                    cell(row, "level"), cell(row, "notes"), APPLIES.get(cell(row, "applies").upper(), ""))
        # A linha de baixo de uma mescla que abrange o código repete a mesma regra
        if rule not in rules[-1:]:
            rules.append(rule)
    return rules


def applies_column(rows: list[list[object]], sheet) -> int | None:
    # A coluna V/X das regras conferidas na DPS do emitente prestador, o caso do RPA. Na
    # v1.02 ela aparece duas vezes, e a antiga está oculta
    hidden = set()
    for dimension in sheet.column_dimensions.values():
        if dimension.hidden:
            hidden.update(range(dimension.min - 1, dimension.max))
    found = [column for column, value in enumerate(rows[1]) if column not in hidden
             and all(normalize_text(term) in normalize_text(str(value)) for term in APPLIES_HEADER_TERMS)]
    return found[0] if found else None


def read_annex(path: Path) -> dict[str, list[Rule]]:
    raw, workbook = load_workbook(path, read_only=True, data_only=True), load_workbook(path, data_only=True)
    try:
        # O nome das abas muda com a versão ("RN DPS_NFS-e", "RN DPS_NFS-e 1.02")
        rules: dict[str, list[Rule]] = defaultdict(list)
        for label, pattern in (("regras da DPS/NFS-e", r"RN DPS"), ("recepção da DPS", r"RN_RECEP")):
            names = [name for name in workbook.sheetnames if re.match(pattern, name.strip(), re.I)]
            if len(names) != 1:
                sys.exit(f"{path.name}: esperava uma aba de {label}, achei {names or 'nenhuma'}. O formato do Anexo mudou?")
            found = read_sheet(raw[names[0]], workbook[names[0]])
            if not found:
                sys.exit(f"{path.name}: nenhum código de erro na aba {names[0]!r}. O formato do Anexo mudou?")
            for rule in found:
                rules[rule.code].append(rule)
    finally:
        raw.close()
    return dict(rules)


# ---------------------------------------------------------------- o arquivo de cada código


def quote(value: str) -> str:
    return "\n".join(f"> {line.rstrip()}".rstrip() for line in value.split("\n"))


def render_rules(rules: list[Rule]) -> str:
    # Sem a versão do Anexo (ela fica no frontmatter): uma versão nova que não muda a regra
    # não pode virar aviso
    lines = [f"{START_MARKER} (cópia do Anexo I; não edite) -->", "## Regra oficial"]
    for position, rule in enumerate(rules, start=1):
        if len(rules) > 1:
            lines += ["", f"### Regra {position} de {len(rules)} com este código"]
        lines += ["", "Mensagem:", "", quote(rule.message), "", "Regra:", "", quote(rule.rule), ""]
        if rule.field:
            lines.append(f"- Campo no XML: `{rule.field}`")
        if rule.level:
            lines.append(f"- Nível da regra: {rule.level}")
        if rule.applies:
            lines.append(f"- Conferida na DPS enviada pelo prestador: {rule.applies}")
        if rule.notes:
            lines += ["", "Observações:", "", quote(rule.notes)]
    return "\n".join(lines).rstrip("\n") + f"\n{END_MARKER}"


def new_error(code: str, rules: list[Rule], annex: str, today: date) -> str:
    applies = {rule.applies for rule in rules}
    return "\n".join([
        "---",
        f"codigo: {code}",
        f'anexo: "{annex}"',
        # Para priorizar a revisão: "não" é regra só do compartilhamento dos municípios
        f"conferida_na_emissao: {'sim' if 'sim' in applies else 'não' if applies == {'não'} else 'não informado'}",
        f"criado_em: {today.isoformat()}",
        f"status: {STATUS_DRAFT}",
        'aprovada_por: ""',
        'aprovada_em: ""',
        "---",
        "",
        f"# {code}",
        "",
        "> Edite fora do trecho \"Regra oficial\". Registre cada mudança em \"Histórico de alterações\". "
        f"Depois da revisão pela equipe fiscal, troque no topo `status: {STATUS_DRAFT}` por "
        f"`status: {STATUS_APPROVED}` e preencha `aprovada_por` e `aprovada_em` (AAAA-MM-DD).",
        "",
        "## O que significa",
        "",
        TO_FILL,
        "",
        "## Como corrigir",
        "",
        TO_FILL,
        "",
        "## Casos já vistos",
        "",
        "Nenhum registrado. Sem nome, CPF ou CNPJ de cliente.",
        "",
        render_rules(rules),
        "",
        CHANGELOG_HEADING,
        "",
        f"- {today:%d/%m/%Y}, gerador (build_errors.py): criado a partir do {annex}.",
        "",
    ])


def find_errors(folder: Path) -> tuple[dict[str, Path], list[str]]:
    files: dict[str, list[Path]] = defaultdict(list)
    for path in sorted(folder.glob("*.md")):
        match = re.match(r"(E\d{4})(?=\s|-|\.md$)", path.name, re.I)
        if match:
            files[match.group(1).upper()].append(path)
    duplicated = [f"{code}: mais de um arquivo ({', '.join(path.name for path in paths)}); nenhum foi conferido"
                  for code, paths in files.items() if len(paths) > 1]
    return {code: paths[0] for code, paths in files.items() if len(paths) == 1}, duplicated


def flat(value: str) -> str:
    # Compara o texto, não as quebras de linha nem as marcas de citação
    return " ".join(re.sub(r"^> ?", "", value, flags=re.MULTILINE).split())


def official_block(content: str) -> str | None:
    start = content.find(START_MARKER)
    end = content.find(END_MARKER, start)
    return content[start:end + len(END_MARKER)] if 0 <= start < end else None


def compare_rules(content: str, rules: list[Rule]) -> list[str]:
    # O que mudou no Anexo desde que o arquivo foi criado
    block = official_block(content)
    if block is None:
        return ["sem o trecho \"Regra oficial\": não dá para comparar com o Anexo"]
    if flat(block) == flat(render_rules(rules)):
        return []
    old = flat(block)
    changes = [f"{label} nova: {flat(value)}" for rule in rules
               for label, value in (("mensagem", rule.message), ("regra", rule.rule)) if flat(value) not in old]
    return changes or ["mudou o campo, o nível, as observações ou a quantidade de regras"]


# ---------------------------------------------------------------- linha de comando


def list_pending(folder: Path) -> int:
    files, notices = find_errors(folder)
    if not files and not notices:
        sys.exit(f"Nenhum arquivo de erro em {folder.resolve()}")
    approved, untouched, pending = 0, [], []
    for code, path in sorted(files.items()):
        card = read_card(path, notices)
        if card is None:
            continue
        status, issues = review_card(card.text, None)
        if status == STATUS_APPROVED and not issues:
            approved += 1
        elif status == STATUS_DRAFT and issues == [f"{TO_FILL} em: O que significa, Como corrigir"]:
            untouched.append(code)  # como o gerador criou: são centenas, então só a contagem
        else:
            pending.append((path.name, status, issues))
    print(f"Erros em {folder.resolve()}: {approved} aprovados sem pendência, {len(pending)} em revisão, "
          f"{len(untouched)} ainda não preenchidos.")
    for name, status, issues in pending:
        print(f"\n{name} [{status}]")
        for issue in issues or ["preenchido, falta a aprovação"]:
            print("  -", issue)
    for notice in notices:
        print("Aviso:", notice)
    return len(pending)


def main():
    parser = argparse.ArgumentParser(description="Base de erros da NFS-e, a partir do Anexo I oficial.")
    parser.add_argument("codigos", nargs="*", metavar="CODIGO", help="só estes códigos (ex.: E0312); padrão: todos")
    parser.add_argument("--saida", type=Path, default=DEFAULT_OUTPUT, help=f"pasta dos arquivos (padrão: {DEFAULT_OUTPUT})")
    parser.add_argument("--anexo", type=Path, help="outro Anexo I (padrão: o mais novo de docs/gov-docs/)")
    parser.add_argument("--pendentes", action="store_true",
                        help="só lista o que falta revisar ou aprovar; não lê o Anexo nem grava")
    args = parser.parse_args()
    warnings.filterwarnings("ignore", category=UserWarning, module=r"openpyxl\..*")

    if args.pendentes:
        if args.codigos or args.anexo:
            sys.exit("--pendentes não combina com códigos nem com --anexo")
        list_pending(args.saida)
        return

    annex_path = args.anexo or latest_annex()
    if not annex_path.is_file():
        sys.exit(f"Anexo não encontrado: {annex_path}")
    annex = f"{ANNEX_LABEL} {check_gov_docs.describe_version(annex_path.name)}"
    rules = read_annex(annex_path)
    print(f"{annex}: {len(rules)} códigos de erro ({annex_path.name})")

    codes = sorted({code.upper() for code in args.codigos}) or sorted(rules)
    unknown = [code for code in codes if code not in rules]
    if unknown:
        sys.exit(f"Códigos que não estão no {annex}: {', '.join(unknown)}. Nada foi gravado")

    args.saida.mkdir(parents=True, exist_ok=True)
    existing, notices = find_errors(args.saida)
    blocked = {notice.partition(":")[0] for notice in notices}
    created = kept = 0
    changed: list[tuple[str, list[str]]] = []
    for code in codes:
        if code in blocked:
            continue
        if code not in existing:
            # "x": nunca grava sobre um arquivo que já existe
            with (args.saida / f"{code}.md").open("x", encoding="utf-8", newline="\n") as file:
                file.write(new_error(code, rules[code], annex, date.today()))
            created += 1
            continue
        kept += 1
        card: CardText | None = read_card(existing[code], notices)
        if card:
            changes = compare_rules(card.text, rules[code])
            if changes:
                changed.append((existing[code].name, changes))
    if not args.codigos:
        # Só os gerados: um arquivo sem o trecho oficial foi escrito à mão
        for code in sorted(set(existing) - set(rules)):
            card = read_card(existing[code], notices)
            if card and official_block(card.text) is not None:
                notices.append(f"{existing[code].name}: o código não está mais no {annex}")

    print(f"{created} criados, {kept} mantidos sem alteração em {args.saida.resolve()}")
    if changed:
        print(f"\nDiferentes do {annex}: revise à mão, o script não altera ({len(changed)}):")
        for name, changes in changed:
            print(f"\n{name}")
            for change in changes:
                print("  -", change)
    for notice in notices:
        print("Aviso:", notice)


if __name__ == "__main__":
    main()
