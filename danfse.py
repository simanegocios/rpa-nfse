"""Renomeia o PDF do DANFSe para "NFSe <número> - <prestador> x <tomador>.pdf".

Lê o texto do PDF com a pypdf (read_pdf_lines, read_number, read_section_name)
e renomeia sem nunca sobrescrever (rename_danfse).

Importado por: main.py (logo após o download) e rename_danfse.py (PDFs antigos).
"""

import re
from pathlib import Path

from pypdf import PdfReader
from pypdf.errors import PyPdfError

NUMBER_LABEL = "NÚMERO DA NFS-e"
ISSUER_SECTION = "PRESTADOR / FORNECEDOR"
TAKER_SECTION = "TOMADOR / ADQUIRENTE"
NAME_LABEL = "Nome / Nome Empresarial"
# Rótulo logo abaixo do nome: um nome longo pode ocupar mais de uma linha até ele
AFTER_NAME_LABEL = "Município / Sigla UF"


def read_pdf_lines(path: Path) -> list[str]:
    try:
        text = PdfReader(path).pages[0].extract_text()
    except (PyPdfError, IndexError) as error:
        raise ValueError(f"não foi possível ler o PDF: {error}") from None
    return [line.strip() for line in text.splitlines() if line.strip()]


def read_number(lines: list[str]) -> str:
    # O valor vem na linha abaixo do rótulo. O rótulo é comparado inteiro porque
    # "N° NFS-e" e "NÚMERO DA DPS" também aparecem na página
    if NUMBER_LABEL not in lines[:-1]:
        raise ValueError(f"{NUMBER_LABEL!r} não encontrado no PDF")
    number = lines[lines.index(NUMBER_LABEL) + 1]
    if not number.isdigit():
        raise ValueError(f"{NUMBER_LABEL!r} inválido no PDF: {number!r}")
    return number


def read_section_name(lines: list[str], section: str) -> str:
    # Prestador e tomador repetem os mesmos rótulos: localiza primeiro a seção.
    # O título divide a linha com "CNPJ / CPF / NIF", por isso o startswith
    start = next((index for index, line in enumerate(lines) if line.startswith(section)), None)
    if start is None:
        raise ValueError(f"seção {section!r} não encontrada no PDF")
    try:
        name_start = lines.index(NAME_LABEL, start) + 1
        name_end = lines.index(AFTER_NAME_LABEL, name_start)
    except ValueError:
        raise ValueError(f"nome da seção {section!r} não encontrado no PDF") from None
    name = " ".join(lines[name_start:name_end])
    if not name or name == "-":
        raise ValueError(f"nome da seção {section!r} vazio no PDF")
    return name


def clean_filename(name: str) -> str:
    # Troca os caracteres que o Windows não aceita em nome de arquivo (ex.: "A/B LTDA")
    return " ".join(re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", name).split())


def danfse_filename(path: Path) -> str:
    lines = read_pdf_lines(path)
    number = read_number(lines)
    issuer = read_section_name(lines, ISSUER_SECTION)
    taker = read_section_name(lines, TAKER_SECTION)
    return clean_filename(f"NFSe {number} - {issuer} x {taker}") + ".pdf"


def rename_danfse(path: Path) -> Path:
    # Nunca sobrescreve: o número da NFS-e pode se repetir entre homologação e
    # produção, que gravam na mesma pasta
    target = path.with_name(danfse_filename(path))
    if target == path:
        return path
    if target.exists():
        raise ValueError(f"já existe um arquivo com esse nome: {target.name}")
    path.rename(target)
    return target
