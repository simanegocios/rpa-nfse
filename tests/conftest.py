"""Configuração e dados comuns dos testes.

Os testes não usam rede, portal, certificado real nem o .env da máquina: rodam iguais
no computador de quem desenvolve e na CI, e nada aqui emite nota. Os dados são
fictícios (o CNPJ 11.222.333/0001-81 é o exemplo clássico de documentação).
"""

import os
import tempfile
from pathlib import Path

import pytest
from openpyxl import Workbook

# config.py lê o .env na importação, e o load_dotenv não sobrescreve o que já está no
# ambiente. Fixar os valores antes de qualquer import do projeto impede que o .env de
# quem roda os testes (com AMBIENTE=producao, por exemplo) mude o resultado
os.environ["AMBIENTE"] = "homologacao"
os.environ["EMIT_NFSE"] = "false"
os.environ["DANFSE_PORTAL"] = "false"
os.environ["COMPANIES_PATH"] = ""
os.environ["NFSE_API_URL_HOMOLOGACAO"] = "https://sefin.exemplo.invalid/SefinNacional"
# Nenhum teste deve gravar em notas-emitidas/: quem grava recebe uma pasta do tmp_path,
# e o padrão aponta para fora do projeto por garantia
os.environ["DANFSE_DIR"] = str(Path(tempfile.gettempdir()) / "rpa-nfse-testes")

from invoices import Invoice, load_invoices  # noqa: E402  (depois de fixar o ambiente)

REPO_ROOT = Path(__file__).resolve().parent.parent
EXAMPLE_INVOICES = REPO_ROOT / "solicitacoes" / "notas.exemplo.xlsx"
EXAMPLE_COMPANIES = REPO_ROOT / "solicitacoes" / "empresas.exemplo.xlsx"

ISSUER_CNPJ = "11222333000181"
TAKER_CNPJ = "01685053000156"


def write_xlsx(path, sheets: dict[str, list[dict]]) -> str:
    # Planilha montada do zero: uma aba por chave, com o cabeçalho formado pela união das
    # colunas das linhas, na ordem em que aparecem
    workbook = Workbook()
    for position, (name, rows) in enumerate(sheets.items()):
        sheet = workbook.active if position == 0 else workbook.create_sheet(name)
        sheet.title = name
        columns = list(dict.fromkeys(column for row in rows for column in row))
        sheet.append(columns)
        for row in rows:
            sheet.append([row.get(column) for column in columns])
    workbook.save(path)
    return str(path)


@pytest.fixture
def example_invoices() -> list[Invoice]:
    # As 3 notas do modelo versionado: tomador no Brasil, tomador no exterior e ISS retido
    return load_invoices(str(EXAMPLE_INVOICES))


def access_key(cnpj: str = ISSUER_CNPJ, number: int = 123, with_letters: bool = False) -> str:
    # Chave de 50 caracteres no leiaute da NFS-e: município (7), ambiente (1), tipo de
    # inscrição (1), CNPJ (14, posições 10 a 23), número (13), AAMM (4), código (9) e DV (1).
    # A partir da versão 1.8.0.0 do portal a chave termina com letras maiúsculas
    key = "3304557" + "2" + "2" + cnpj + f"{number:013d}" + "2612" + "123456789" + "0"
    return key[:-5] + "CGBU7" if with_letters else key


@pytest.fixture
def make_access_key():
    return access_key


def nfse_xml(key: str, number: str = "123", issuer: str = "EMPRESA EXEMPLO LTDA",
             taker: str | None = "CLIENTE EXEMPLO SA", environment: str = "2") -> bytes:
    # XML mínimo de uma NFS-e (leiaute 1.01), com só os campos que o RPA lê
    taker_xml = f"<toma><CNPJ>{TAKER_CNPJ}</CNPJ><xNome>{taker}</xNome></toma>" if taker else ""
    return f"""<?xml version="1.0" encoding="utf-8"?>
<NFSe versao="1.01" xmlns="http://www.sped.fazenda.gov.br/nfse">
  <infNFSe Id="NFS{key}">
    <xLocEmi>Rio de Janeiro</xLocEmi>
    <xLocPrestacao>Rio de Janeiro</xLocPrestacao>
    <nNFSe>{number}</nNFSe>
    <cLocIncid>3304557</cLocIncid>
    <xLocIncid>Rio de Janeiro</xLocIncid>
    <xTribNac>Consultoria</xTribNac>
    <ambGer>2</ambGer>
    <cStat>100</cStat>
    <dhProc>2026-12-01T10:00:00-03:00</dhProc>
    <emit>
      <CNPJ>{ISSUER_CNPJ}</CNPJ>
      <xNome>{issuer}</xNome>
      <enderNac><xLgr>Rua Exemplo</xLgr><nro>1</nro><xBairro>Centro</xBairro><cMun>3304557</cMun><UF>RJ</UF><CEP>20040002</CEP></enderNac>
    </emit>
    <valores><vBC>259.71</vBC><vLiq>259.71</vLiq></valores>
    <DPS versao="1.01">
      <infDPS Id="DPS330455721122233300018100900000000000000001">
        <tpAmb>{environment}</tpAmb>
        <dhEmi>2026-12-01T10:00:00-03:00</dhEmi>
        <serie>900</serie>
        <nDPS>1</nDPS>
        <dCompet>2026-12-01</dCompet>
        <tpEmit>1</tpEmit>
        <prest><CNPJ>{ISSUER_CNPJ}</CNPJ><regTrib><opSimpNac>3</opSimpNac><regApTribSN>1</regApTribSN><regEspTrib>0</regEspTrib></regTrib></prest>
        {taker_xml}
        <serv><locPrest><cLocPrestacao>3304557</cLocPrestacao></locPrest><cServ><cTribNac>170601</cTribNac><xDescServ>Consultoria em gestao</xDescServ></cServ></serv>
        <valores><vServPrest><vServ>259.71</vServ></vServPrest><trib><tribMun><tribISSQN>1</tribISSQN><tpRetISSQN>1</tpRetISSQN></tribMun><totTrib><pTotTribSN>8.39</pTotTribSN></totTrib></trib></valores>
      </infDPS>
    </DPS>
  </infNFSe>
</NFSe>
""".encode()


@pytest.fixture
def make_nfse_xml():
    return nfse_xml
