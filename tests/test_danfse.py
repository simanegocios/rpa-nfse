"""Testes do DANFSe (PDF) gerado a partir do XML (danfse_pdf.py) e do nome do arquivo (danfse.py).

O PDF é gerado de um XML fictício e lido de volta com a pypdf, como o rename_danfse.py
faz com os PDFs reais. Assim o teste confere as duas pontas: o que o gerador escreve e
o que o leitor entende.
"""

import pytest

from danfse import clean_filename, danfse_filename, read_pdf_lines, rename_danfse
from danfse_pdf import render_danfse, save_danfse


def test_generated_pdf_is_named_from_its_own_content(tmp_path, make_access_key, make_nfse_xml):
    """O nome "NFSe <número> - <prestador> x <tomador>.pdf" sai do texto do próprio PDF."""
    path = save_danfse(make_nfse_xml(make_access_key(), number="123"), tmp_path, "temporario")
    assert danfse_filename(path) == "NFSe 123 - EMPRESA EXEMPLO LTDA x CLIENTE EXEMPLO SA.pdf"


def test_homologation_invoice_has_the_no_legal_value_banner(tmp_path, make_access_key, make_nfse_xml):
    """Nota de homologação (tpAmb = 2) sai com a tarja exigida pela NT 008."""
    homologation = save_danfse(make_nfse_xml(make_access_key(), environment="2"), tmp_path, "homologacao")
    production = save_danfse(make_nfse_xml(make_access_key(), environment="1"), tmp_path, "producao")
    assert "NFS-e SEM VALIDADE JURÍDICA" in read_pdf_lines(homologation)
    assert "NFS-e SEM VALIDADE JURÍDICA" not in read_pdf_lines(production)


def test_cancelled_watermark(tmp_path, make_access_key, make_nfse_xml):
    path = save_danfse(make_nfse_xml(make_access_key()), tmp_path, "cancelada", watermark="CANCELADA")
    assert "CANCELADA" in read_pdf_lines(path)


def test_render_returns_a_pdf(make_access_key, make_nfse_xml):
    assert render_danfse(make_nfse_xml(make_access_key())).startswith(b"%PDF")


def test_save_never_overwrites(tmp_path, make_access_key, make_nfse_xml):
    """Um DANFSe que já existe (ex.: baixado do portal) nunca é substituído."""
    xml = make_nfse_xml(make_access_key())
    first = save_danfse(xml, tmp_path, "nota")
    content = first.read_bytes()
    assert save_danfse(xml, tmp_path, "nota", watermark="CANCELADA") is None
    assert first.read_bytes() == content


def test_rename_never_overwrites(tmp_path, make_access_key, make_nfse_xml):
    """O número da NFS-e se repete entre homologação e produção, que gravam na mesma pasta."""
    xml = make_nfse_xml(make_access_key(), number="5")
    renamed = rename_danfse(save_danfse(xml, tmp_path, "primeira"))
    assert renamed.name == "NFSe 5 - EMPRESA EXEMPLO LTDA x CLIENTE EXEMPLO SA.pdf"

    second = save_danfse(xml, tmp_path, "segunda")
    with pytest.raises(ValueError, match="já existe um arquivo com esse nome"):
        rename_danfse(second)
    assert second.exists()


def test_clean_filename():
    """Troca os caracteres que o Windows não aceita em nome de arquivo."""
    assert clean_filename('NFSe 1 - A/B "LTDA" x C:D') == "NFSe 1 - A B LTDA x C D"
