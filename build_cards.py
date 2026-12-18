"""Fichas de serviço por cliente (.md), para orientar o analista e o agente de IA.

Cada ficha diz **qual serviço usar** num pedido do cliente. Ela é criada uma vez por
empresa a partir do acervo de XMLs (o mesmo do analyze_xml.py) e da planilha de
empresas. Depois disso, quem a mantém é um analista, ou o agente a pedido de um
analista. Por isso o script:

- só cria as fichas que faltam (empresa nova no acervo ou na planilha) e nunca
  reescreve uma ficha que já existe;
- com --atualizar-historico, refaz só o trecho entre os marcadores do "Retrato do
  histórico" e mantém o resto do arquivo igual, byte a byte;
- confere, em todas as fichas, se os nomes em negrito de "Qual serviço usar" existem
  na coluna servico da planilha (só avisa);
- com --pendentes, só lista as fichas que ainda não estão aprovadas pela equipe fiscal
  ou que têm seções "(a preencher)", sem ler o acervo nem gravar nada.

A aprovação é um ato de pessoa: no frontmatter, status: aprovada, aprovada_por e
aprovada_em (AAAA-MM-DD), mais uma linha no "Histórico de alterações". Ficha nova nasce
como rascunho, e ficha sem status (criada antes do campo) vale rascunho.

A ficha é achada pelo CNPJ no começo do nome do arquivo (<cnpj> - <apelido>.md),
mesmo que tenha sido renomeada à mão. O cliente de um e-mail é identificado fora da
ficha (Acessórias), e o agente abre a ficha pelo CNPJ.

Dados pessoais: só o tomador com CNPJ aparece pelo nome. Pessoa física, tomador não
informado e tomador no exterior (que pode ser pessoa física) entram só como contagem; o
do exterior, por país. As descrições vêm só das notas para CNPJ, só quando o texto se
repete (um nome de paciente muda de uma nota para outra) e com os números mascarados
(#), porque o agrupamento ignora números. Mesmo assim, revise antes de publicar.

Só lê arquivos locais: sem rede, sem certificado e sem navegador.
"""

import argparse
import re
import sys
import warnings
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from analyze_xml import (
    ACTIVE, EMITTED, NUMBER_PATTERN, Note, Registry, apply_events, build_services, classify, company_cnpjs,
    compare_service, normalize_description, parse_month, scan,
)
from config import COMPANIES_PATH
from danfse import clean_filename
from danfse_pdf import format_cnpj
from invoices import SERVICE_KEY_COLUMN, normalize_text, parse_cnpj

DEFAULT_OUTPUT = Path("solicitacoes") / "fichas"
START_MARKER = "<!-- historico:inicio"
END_MARKER = "<!-- historico:fim -->"
CHANGELOG_HEADING = "## Histórico de alterações"
CHOICE_HEADING = "## Qual serviço usar"
TO_FILL = "(a preencher)"
STATUS_DRAFT, STATUS_APPROVED = "rascunho", "aprovada"
MAX_TAKERS = 25
FREQUENT_DESCRIPTIONS = 3
DESCRIPTION_LIMIT = 200
NICKNAME_MIN_LENGTH = 4


@dataclass
class Company:
    cnpj: str
    name: str
    services: list[dict[str, object]] = field(default_factory=list)  # cadastro (Registry)
    notes: list[tuple[Note, str]] = field(default_factory=list)  # (nota ativa, serviço cadastrado ou "")
    pending: list[str] = field(default_factory=list)


def month(value: date | None) -> str:
    return f"{value:%m/%Y}" if value else "-"


def cell(value: object) -> str:
    # Texto numa célula de tabela Markdown: sem quebra de linha e sem "|"
    return " ".join(str(value or "").replace("|", "/").split()) or "-"


def description_cell(value: object) -> str:
    # Sem descrição na planilha (nem herdada da empresa), ela vem em cada nota
    text = cell(value)
    if text in ("-", ""):
        return "vem na nota"
    return text if len(text) <= DESCRIPTION_LIMIT else text[:DESCRIPTION_LIMIT].rstrip() + "..."


def notes_count(count: int) -> str:
    return f"{count} nota" if count == 1 else f"{count} notas"


def nickname(name: str) -> str:
    # Primeiras palavras da razão social até ter um apelido reconhecível ("AAA CORRETORA",
    # "LIKA"): o nome do arquivo começa pelo CNPJ, que é o que o agente procura
    words, result = clean_filename(name).split(), []
    for word in words:
        result.append(word)
        if len(" ".join(result)) >= NICKNAME_MIN_LENGTH:
            break
    return " ".join(result) or "SEM NOME"


def has_cnpj(note: Note) -> bool:
    # Só o tomador com CNPJ aparece pelo nome. Pessoa física, tomador no exterior (que pode
    # ser pessoa física, com NIF ou sem) e "não informado" ficam só na contagem
    return note["localizacao_tomador"] == "Brasil" and len(str(note["documento_tomador"])) == 14


# ---------------------------------------------------------------- dados das empresas


def gather(registry: Registry, active: list[Note], folder_cnpjs: dict[str, str]) -> dict[str, Company]:
    companies: dict[str, Company] = {}

    def company(cnpj: str, name: str) -> Company:
        if cnpj not in companies:
            companies[cnpj] = Company(cnpj, name)
        elif name and not companies[cnpj].name:
            companies[cnpj].name = name
        return companies[cnpj]

    for cnpj, row in registry.companies.items():
        company(cnpj, str(row.get("razao_social") or ""))
    for cnpj, services in registry.services.items():
        company(cnpj, "").services = services
    for folder, cnpj in folder_cnpjs.items():
        company(cnpj, "")
    for row in build_services(active):
        compare_service(row, registry)
        registered = str(row.get("servico_cadastrado") or "")
        target = company(str(row["cnpj_emissor"]), str(row["razao_social"]))
        target.notes.extend((note, registered) for note in row["_notas"])
        if not registered:
            target.pending.append(
                f"{notes_count(len(row['_notas']))} sem serviço cadastrado: código {row['codigo_complementar_municipal']}"
                f" ({row['codigo_tributacao_nacional']}), última em {month(row['ultima_competencia'])}")
        elif row.get("diferencas"):
            target.pending.append(f"notas do serviço **{registered}** diferentes do cadastro: {row['diferencas']}")
    for target in companies.values():
        target.name = target.name or next((str(note["razao_social"]) for note, _ in target.notes), "")
        used = Counter(service for _, service in target.notes)
        for service in target.services:
            if not used[str(service[SERVICE_KEY_COLUMN])]:
                target.pending.append(f"serviço **{service[SERVICE_KEY_COLUMN]}** sem notas no período")
    return companies


# ---------------------------------------------------------------- conteúdo da ficha


def period(target: Company) -> str:
    dates = [note["data_competencia"] for note, _ in target.notes if note["data_competencia"]]
    return f"{month(min(dates))} a {month(max(dates))}" if dates else "sem notas"


def render_history(target: Company, today: date, name_warnings: list[str]) -> str:
    lines = [f"{START_MARKER} (gerado por build_cards.py em {today:%d/%m/%Y}; "
             f"refeito só com --atualizar-historico) -->",
             "## Retrato do histórico de notas", "",
             f"Notas emitidas e ativas do acervo: {len(target.notes)} ({period(target)}). Os códigos estão aqui "
             "só para reconhecer o serviço: quem vale é a planilha de empresas, que é o que o RPA lê.", ""]

    by_service: dict[str, list[Note]] = defaultdict(list)
    for note, service in target.notes:
        by_service[service].append(note)

    lines += ["### Serviços cadastrados", ""]
    if target.services:
        lines += ["| Serviço | Código municipal | ISS retido | Descrição na planilha | Notas | Última |",
                  "|---|---|---|---|---|---|"]
        for service in target.services:
            name = str(service[SERVICE_KEY_COLUMN])
            notes = by_service.get(name, [])
            last = max((note["data_competencia"] for note in notes if note["data_competencia"]), default=None)
            lines.append(f"| **{cell(name)}** | {cell(service.get('codigo_complementar_municipal'))} | "
                         f"{cell(service.get('iss_retido'))} | {description_cell(service.get('descricao_do_servico'))} | "
                         f"{len(notes)} | {month(last)} |")
    else:
        lines.append("Nenhum serviço na planilha de empresas.")
    lines.append("")

    lines += ["### Tomadores PJ → serviço usado", ""]
    takers: dict[str, list[tuple[Note, str]]] = defaultdict(list)
    people = 0
    abroad: dict[str, Counter] = defaultdict(Counter)  # país -> serviços, sem o nome do tomador
    for note, service in target.notes:
        if has_cnpj(note):
            takers[str(note["documento_tomador"])].append((note, service))
        elif note["localizacao_tomador"] == "Exterior":
            abroad[str(note["pais_tomador"]) or "país não informado"][service or "sem serviço cadastrado"] += 1
        else:
            people += 1
    if takers:
        lines += ["| Tomador | Documento | Serviço (notas) | Última |", "|---|---|---|---|"]
        ranked = sorted(takers.values(), key=lambda group: -len(group))
        for group in ranked[:MAX_TAKERS]:
            latest = max(group, key=lambda item: item[0]["data_competencia"] or date.min)[0]
            label = format_cnpj(str(latest["documento_tomador"]))
            used = Counter(service or "sem serviço cadastrado" for _, service in group)
            lines.append(f"| {cell(latest['nome_tomador'])} | {label} | "
                         f"{', '.join(f'{name} ({count})' for name, count in used.most_common())} | "
                         f"{month(latest['data_competencia'])} |")
        if len(ranked) > MAX_TAKERS:
            lines.append(f"\nE mais {len(ranked) - MAX_TAKERS} tomadores PJ com menos notas.")
    else:
        lines.append("Nenhum tomador PJ no período.")
    for country, used in sorted(abroad.items()):
        lines.append(f"\nTomadores no exterior ({cell(country)}): "
                     f"{', '.join(f'{name} ({count})' for name, count in used.most_common())}; nomes omitidos de propósito.")
    if people:
        lines.append(f"\nPessoas físicas ou tomador não informado: {people} notas (nomes e documentos omitidos de propósito).")
    lines.append("")

    lines += ["### Descrições que se repetem (notas para PJ)", ""]
    described = False
    for service, notes in sorted(by_service.items()):
        texts = Counter()
        originals = {}
        for note in notes:
            if has_cnpj(note) and note["descricao_do_servico"]:
                key = normalize_description(str(note["descricao_do_servico"]))
                texts[key] += 1
                originals[key] = str(note["descricao_do_servico"])
        repeated = [(key, count) for key, count in texts.most_common(FREQUENT_DESCRIPTIONS) if count > 1]
        for key, count in repeated:
            described = True
            # Os números saem mascarados: o agrupamento ignora números, então duas notas que
            # só diferem num CPF, matrícula ou prontuário contam como "repetidas"
            text = NUMBER_PATTERN.sub("#", " ".join(originals[key].split()))
            if len(text) > DESCRIPTION_LIMIT:
                text = text[:DESCRIPTION_LIMIT].rstrip() + "..."
            lines.append(f"- **{service or 'sem serviço cadastrado'}** ({count}x): \"{text}\"")
    if not described:
        lines.append("Nenhuma descrição repetida no período.")
    lines.append("")

    pending = [*target.pending, *name_warnings]
    lines += ["### Pendências", ""]
    lines += [f"- {item}" for item in pending] or ["Nenhuma."]
    lines += ["", END_MARKER]
    return "\n".join(lines)


def new_card(target: Company, today: date, history: str) -> str:
    services = [str(service[SERVICE_KEY_COLUMN]) for service in target.services]
    if len(services) == 1:
        choice = (f"- **{services[0]}**: único serviço cadastrado; o RPA usa ele sozinho "
                  f"(a coluna `servico` da nota pode ficar vazia).")
    else:
        choice = "\n".join([*(f"- **{name}**: {TO_FILL}" for name in services), "- Na dúvida: perguntar, não emitir."])
    return "\n".join([
        "---",
        f'cnpj: "{target.cnpj}"',
        f'razao_social: "{target.name.replace(chr(34), "")}"',
        f"criada_em: {today.isoformat()}",
        f"status: {STATUS_DRAFT}",
        'aprovada_por: ""',
        'aprovada_em: ""',
        "---",
        "",
        f"# {target.name}",
        "",
        f"CNPJ {format_cnpj(target.cnpj) if len(target.cnpj) == 14 else target.cnpj}",
        "",
        "> Edite fora do trecho \"Retrato do histórico\": ele pode ser refeito pelo gerador "
        "(`build_cards.py --atualizar-historico`). Registre cada mudança em \"Histórico de alterações\". "
        f"Depois da revisão pela equipe fiscal, troque no topo `status: {STATUS_DRAFT}` por "
        f"`status: {STATUS_APPROVED}` e preencha `aprovada_por` e `aprovada_em` (AAAA-MM-DD).",
        "",
        CHOICE_HEADING,
        "",
        choice,
        "",
        "## O que o pedido precisa trazer",
        "",
        "- Competência e valor de cada nota.",
        "- Tomador: CNPJ ou CPF (ou nome e endereço, se for do exterior).",
        f"- Dados que a descrição exige: {TO_FILL}",
        "",
        "## Cuidados",
        "",
        TO_FILL,
        "",
        "## Exemplos de e-mail",
        "",
        TO_FILL,
        "",
        history,
        "",
        CHANGELOG_HEADING,
        "",
        f"- {today:%d/%m/%Y}, gerador (build_cards.py): ficha criada a partir de {len(target.notes)} notas "
        f"({period(target)}).",
        "",
    ])


# ---------------------------------------------------------------- leitura e escrita


@dataclass
class CardText:
    # Texto da ficha com o que precisa voltar igual na gravação: BOM e quebra de linha
    # (o Bloco de Notas pode gravar com BOM e CRLF)
    text: str
    bom: bool
    newline: str

    @classmethod
    def read(cls, path: Path) -> "CardText":
        raw = path.read_bytes()
        bom = raw.startswith(b"\xef\xbb\xbf")
        text = raw.decode("utf-8-sig").replace("\r\n", "\n")
        return cls(text, bom, "\r\n" if b"\r\n" in raw else "\n")

    def write(self, path: Path):
        data = self.text.replace("\n", self.newline).encode("utf-8")
        path.write_bytes((b"\xef\xbb\xbf" if self.bom else b"") + data)


def read_card(path: Path, notices: list[str]) -> CardText | None:
    # Uma ficha gravada fora de UTF-8 (ex.: ANSI por outro editor) vira aviso e fica como
    # está, sem derrubar a execução das outras
    try:
        return CardText.read(path)
    except UnicodeDecodeError:
        notices.append(f"{path.name}: não está em UTF-8 (salve como UTF-8 no editor); não foi lida nem alterada")
        return None


def find_cards(folder: Path) -> tuple[dict[str, Path], list[str]]:
    cards: dict[str, list[Path]] = defaultdict(list)
    for path in folder.glob("*.md"):
        # CNPJ (14, alfanumérico desde 07/2026) ou CPF (11) do emissor no começo do nome
        match = re.match(r"([0-9A-Za-z]{14}|[0-9]{11})(?=\s|-|\.md$)", path.name)
        if match:
            cards[match.group(1).upper()].append(path)
    duplicated = [f"{cnpj}: mais de uma ficha ({', '.join(path.name for path in paths)}); nenhuma foi alterada"
                  for cnpj, paths in cards.items() if len(paths) > 1]
    return {cnpj: paths[0] for cnpj, paths in cards.items() if len(paths) == 1}, duplicated


def section(text: str, heading: str) -> str:
    match = re.search(rf"^{re.escape(heading)}\s*$(.*?)(?=^## |\Z)", text, re.MULTILINE | re.DOTALL)
    return match.group(1) if match else ""


def check_manual_names(text: str, target: Company) -> list[str]:
    # Os nomes em negrito de "Qual serviço usar" têm de ser os da coluna servico: é o
    # que o agente vai escrever na planilha de notas
    known = {normalize_text(str(service[SERVICE_KEY_COLUMN])) for service in target.services}
    names = re.findall(r"\*\*(.+?)\*\*", section(text, CHOICE_HEADING))
    return [f"\"Qual serviço usar\" cita **{name}**, que não está na coluna `servico` da planilha"
            for name in names if normalize_text(name) not in known]


def frontmatter(text: str) -> dict[str, str]:
    # Só o necessário do YAML: linhas "chave: valor" entre os dois "---" do topo
    match = re.match(r"---\n(.*?)\n---\n", text, re.DOTALL)
    fields = {}
    for line in (match.group(1).splitlines() if match else []):
        key, sep, value = line.partition(":")
        if sep:
            fields[key.strip()] = value.strip().strip('"').strip("'")
    return fields


def review_card(text: str, services: list[dict[str, object]] | None) -> tuple[str, list[str]]:
    # Situação da ficha (rascunho ou aprovada) e o que falta para ela valer sem ressalva
    fields = frontmatter(text)
    status = fields.get("status", "").casefold()
    issues = []
    if not status:
        status = STATUS_DRAFT
        issues.append(f"sem o campo status no topo: vale {STATUS_DRAFT}")
    elif status not in (STATUS_DRAFT, STATUS_APPROVED):
        issues.append(f"status {fields['status']!r} desconhecido (use {STATUS_DRAFT} ou {STATUS_APPROVED})")
    if status == STATUS_APPROVED:
        if not fields.get("aprovada_por"):
            issues.append("aprovada sem aprovada_por")
        try:
            date.fromisoformat(fields.get("aprovada_em", ""))
        except ValueError:
            issues.append("aprovada sem aprovada_em válida (AAAA-MM-DD)")
    # Seções escritas por pessoas que ainda têm "(a preencher)"; o retrato do histórico não conta
    start, end = text.find(START_MARKER), text.find(END_MARKER)
    manual = text[:start] + text[end + len(END_MARKER):] if 0 <= start < end else text
    to_fill = [heading.removeprefix("## ").strip()
               for heading, body in re.findall(r"^(## .+?)\s*$(.*?)(?=^## |\Z)", manual, re.MULTILINE | re.DOTALL)
               if TO_FILL in body]
    if to_fill:
        issues.append(f"{TO_FILL} em: {', '.join(to_fill)}")
    if services is not None:
        issues += check_manual_names(text, Company("", "", services))
    return status, issues


def list_pending(folder: Path, registry: Registry | None) -> int:
    cards, duplicated = find_cards(folder)
    if not cards and not duplicated:
        sys.exit(f"Nenhuma ficha em {folder.resolve()}")
    approved, pending, notices = 0, [], list(duplicated)
    for cnpj, path in sorted(cards.items(), key=lambda item: item[1].name):
        services = registry.services.get(cnpj, []) if registry else None
        card = read_card(path, notices)
        if card is None:
            continue
        status, issues = review_card(card.text, services)
        if status == STATUS_APPROVED and not issues:
            approved += 1
        else:
            pending.append((path.name, status, issues))
    print(f"Fichas em {folder.resolve()}: {approved} aprovadas sem pendência, {len(pending)} pendentes.")
    for name, status, issues in pending:
        print(f"\n{name} [{status}]")
        for issue in issues:
            print("  -", issue)
    for notice in notices:
        print("Aviso:", notice)
    return len(pending)


def refresh_history(card: CardText, history: str, line: str) -> bool:
    start = card.text.find(START_MARKER)
    end = card.text.find(END_MARKER, start)
    if start < 0 or end < 0:
        return False
    text = card.text[:start] + history + card.text[end + len(END_MARKER):]
    # A linha nova vai no fim da seção "Histórico de alterações" (criada se não existe)
    match = re.search(rf"^{re.escape(CHANGELOG_HEADING)}\s*$(.*?)(?=^## |\Z)", text, re.MULTILINE | re.DOTALL)
    if match:
        body = match.group(1).rstrip("\n")
        tail = text[match.end():]
        text = text[:match.start(1)] + body + f"\n{line}\n" + ("\n" + tail if tail else "")
    else:
        text = text.rstrip("\n") + f"\n\n{CHANGELOG_HEADING}\n\n{line}\n"
    card.text = text
    return True


def main():
    parser = argparse.ArgumentParser(description="Fichas de serviço por cliente, a partir do acervo de XMLs.")
    parser.add_argument("pasta", type=Path, nargs="?", help="acervo de XMLs (uma subpasta por empresa)")
    parser.add_argument("--saida", type=Path, default=DEFAULT_OUTPUT, help=f"pasta das fichas (padrão: {DEFAULT_OUTPUT})")
    parser.add_argument("--empresas", type=Path, default=Path(COMPANIES_PATH) if COMPANIES_PATH else None,
                        help="planilha de empresas (padrão: COMPANIES_PATH do .env)")
    parser.add_argument("--desde", type=parse_month, help="só notas com competência a partir deste mês (AAAA-MM)")
    parser.add_argument("--atualizar-historico", nargs="*", metavar="CNPJ",
                        help="refaz o retrato do histórico das fichas existentes (todas, ou só as dos CNPJs)")
    parser.add_argument("--pendentes", action="store_true",
                        help="só lista as fichas não aprovadas ou com \"(a preencher)\"; não lê o acervo nem grava")
    args = parser.parse_args()
    warnings.filterwarnings("ignore", category=UserWarning, module=r"openpyxl\..*")

    if args.pendentes:
        if args.atualizar_historico is not None:
            sys.exit("--pendentes não combina com --atualizar-historico")
        registry = None
        if args.empresas and args.empresas.is_file():
            try:
                registry = Registry.read(args.empresas)
            except ValueError as error:
                sys.exit(f"Planilha de empresas: {error}")
        else:
            print("Sem planilha de empresas: os nomes de \"Qual serviço usar\" não são conferidos.")
        list_pending(args.saida, registry)
        return
    if args.pasta is None:
        parser.error("informe a pasta do acervo de XMLs (ou use --pendentes)")
    root = args.pasta.resolve()
    if not root.is_dir():
        sys.exit(f"Pasta não encontrada: {root}")
    if not args.empresas or not args.empresas.is_file():
        sys.exit("Planilha de empresas não encontrada (--empresas ou COMPANIES_PATH): "
                 "sem ela a ficha não tem os nomes dos serviços.")
    refresh = None
    if args.atualizar_historico is not None:
        try:
            refresh = {parse_cnpj(value) for value in args.atualizar_historico}
        except ValueError as error:
            sys.exit(f"--atualizar-historico: {error}")

    try:
        registry = Registry.read(args.empresas)
    except ValueError as error:
        sys.exit(f"Planilha de empresas: {error}")
    for notice in registry.notices:
        print("Aviso:", notice)

    notes, events, problems = scan(root)
    apply_events(notes, events, root, problems)
    if args.desde:
        notes = [note for note in notes if note["data_competencia"] and note["data_competencia"] >= args.desde]
    folder_cnpjs = company_cnpjs(notes)
    classify(notes, folder_cnpjs, problems)
    active = [note for note in notes if note["direcao"] == EMITTED and note["situacao"] == ACTIVE]
    companies = gather(registry, active, folder_cnpjs)

    args.saida.mkdir(parents=True, exist_ok=True)
    cards, duplicated = find_cards(args.saida)
    today = date.today()
    created, kept, refreshed, notices = [], [], [], list(duplicated)
    blocked = {notice.split(":", 1)[0] for notice in duplicated}
    for cnpj, target in sorted(companies.items(), key=lambda item: item[1].name):
        if cnpj in blocked:
            continue
        path = cards.get(cnpj)
        if path is None:
            path = args.saida / f"{cnpj} - {nickname(target.name)}.md"
            if path.exists():
                # Nunca grava por cima: um arquivo com esse nome que find_cards não reconheceu
                notices.append(f"{path.name}: já existe e não foi reconhecido como ficha; não foi alterado")
                continue
            path.write_text(new_card(target, today, render_history(target, today, [])), encoding="utf-8", newline="\n")
            created.append(path.name)
            continue
        card = read_card(path, notices)
        if card is None:
            continue
        name_warnings = check_manual_names(card.text, target)
        notices += [f"{path.name}: {warning}" for warning in name_warnings]
        if refresh is not None and (not refresh or cnpj in refresh):
            line = (f"- {today:%d/%m/%Y}, gerador (build_cards.py): retrato do histórico refeito "
                    f"({len(target.notes)} notas, {period(target)}).")
            if refresh_history(card, render_history(target, today, name_warnings), line):
                card.write(path)
                refreshed.append(path.name)
            else:
                notices.append(f"{path.name}: sem os marcadores do retrato do histórico; não foi alterada")
            continue
        kept.append(path.name)

    print(f"{len(active)} notas emitidas e ativas, {len(companies)} empresas; {len(problems)} problemas na leitura "
          f"dos XMLs (veja com o analyze_xml.py).")
    print(f"Fichas em {args.saida.resolve()}: {len(created)} criadas, {len(refreshed)} com o histórico refeito, "
          f"{len(kept)} mantidas sem alteração.")
    for name in created:
        print("  criada:", name)
    for name in refreshed:
        print("  histórico refeito:", name)
    for notice in notices:
        print("Aviso:", notice)
    cards, _ = find_cards(args.saida)
    texts = [card.text for card in (read_card(path, []) for path in cards.values()) if card]
    drafts = sum(review_card(text, None)[0] != STATUS_APPROVED for text in texts)
    if drafts:
        print(f"{drafts} fichas ainda não aprovadas pela equipe fiscal: veja com --pendentes.")


if __name__ == "__main__":
    main()
