"""Configuração do pytest: ambiente isolado e fixtures.

Os testes não usam rede, portal, certificado real nem o .env da máquina: rodam iguais
no computador de quem desenvolve e na CI, e nada aqui emite nota. Os dados fictícios e
as funções de apoio que os testes importam ficam em helpers.py.
"""

import os
import tempfile
from pathlib import Path

import pytest

from helpers import EXAMPLE_INVOICES, access_key, nfse_xml  # não importa nada do projeto

# config.py lê o .env na importação, e o load_dotenv não sobrescreve o que já está no
# ambiente. Fixar os valores antes de qualquer import do projeto impede que o .env de
# quem roda os testes (com AMBIENTE=producao, por exemplo) mude o resultado
os.environ["AMBIENTE"] = "homologacao"
os.environ["EMIT_NFSE"] = "false"
os.environ["DANFSE_PORTAL"] = "false"
os.environ["COMPANIES_PATH"] = ""
os.environ["NFSE_API_URL_HOMOLOGACAO"] = "https://sefin.exemplo.invalid/SefinNacional"
# O portal.py e o main.py leem estas duas na importação (test_emit_invoice.py). O domínio
# .invalid nunca resolve: se um teste tentasse abrir o portal, falharia sem chegar a ele
os.environ["CERT_ORIGIN_HOMOLOGACAO"] = "https://certificado.exemplo.invalid"
os.environ["DPS_PEOPLE_URL_HOMOLOGACAO"] = "https://portal.exemplo.invalid/EmissorNacional/DPS/Pessoas"
# Nenhum teste deve gravar em notas-emitidas/: quem grava recebe uma pasta do tmp_path,
# e o padrão aponta para fora do projeto por garantia
os.environ["DANFSE_DIR"] = str(Path(tempfile.gettempdir()) / "rpa-nfse-testes")

from invoices import Invoice, load_invoices  # noqa: E402  (depois de fixar o ambiente)


@pytest.fixture
def example_invoices() -> list[Invoice]:
    # As 3 notas do modelo versionado: tomador no Brasil, tomador no exterior e ISS retido
    return load_invoices(str(EXAMPLE_INVOICES))


@pytest.fixture
def make_access_key():
    return access_key


@pytest.fixture
def make_nfse_xml():
    return nfse_xml
