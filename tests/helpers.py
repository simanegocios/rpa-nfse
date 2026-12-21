"""Dados fictícios e funções de apoio que os testes importam.

Fica separado do conftest.py, que é do pytest: lá ficam só a configuração do ambiente
e as fixtures. Este módulo não importa nada do projeto, então pode ser importado em
qualquer ordem. Os dados são fictícios (o CNPJ 11.222.333/0001-81 é o exemplo clássico
de documentação).
"""

from pathlib import Path

from openpyxl import Workbook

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


def access_key(cnpj: str = ISSUER_CNPJ, number: int = 123, with_letters: bool = False) -> str:
    # Chave de 50 caracteres no leiaute da NFS-e: município (7), ambiente (1), tipo de
    # inscrição (1), CNPJ (14, posições 10 a 23), número (13), AAMM (4), código (9) e DV (1).
    # A partir da versão 1.8.0.0 do portal a chave termina com letras maiúsculas
    key = "3304557" + "2" + "2" + cnpj + f"{number:013d}" + "2612" + "123456789" + "0"
    return key[:-5] + "CGBU7" if with_letters else key


def write_files(root: Path, files: dict[str, bytes]) -> Path:
    # Grava cada arquivo no caminho relativo à raiz, criando as pastas
    for relative, content in files.items():
        path = root / relative
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(content)
    return root


def archive_note(key: str, number: int = 1, issuer: str = ISSUER_CNPJ, issuer_name: str = "EMPRESA EXEMPLO LTDA",
                 taker_cnpj: str | None = TAKER_CNPJ, taker_cpf: str | None = None,
                 taker_name: str = "CLIENTE EXEMPLO SA", taker_country: str | None = None,
                 competence: str = "2026-11-01", service_code: str = "170601", municipal_code: str | None = "001",
                 nbs: str | None = "123012200", description: str = "Consultoria em gestão",
                 value: str = "1000.00", service_country: str | None = None, withheld_rate: str | None = None,
                 simples_rate: str | None = "8.39", tax_option: str = "3", layout: str = "1.01",
                 status: str = "100", work_site: tuple[str, str] | None = None) -> bytes:
    # NFS-e do acervo baixado do portal, com os campos que o analyze_xml.py lê. O tomador é
    # o CNPJ, o CPF ou, com taker_country, um tomador no exterior sem NIF; sem nenhum dos
    # três, a nota fica sem tomador
    if taker_country:
        taker = (f"<toma><cNaoNIF>1</cNaoNIF><xNome>{taker_name}</xNome>"
                 f"<end><endExt><cPais>{taker_country}</cPais><cEndPost>10001</cEndPost>"
                 f"<xCidade>Nova York</xCidade><xEstProvReg>NY</xEstProvReg></endExt></end></toma>")
    elif taker_cpf:
        taker = f"<toma><CPF>{taker_cpf}</CPF><xNome>{taker_name}</xNome></toma>"
    elif taker_cnpj:
        taker = f"<toma><CNPJ>{taker_cnpj}</CNPJ><xNome>{taker_name}</xNome></toma>"
    else:
        taker = ""
    place = (f"<cPaisPrestacao>{service_country}</cPaisPrestacao>" if service_country
             else "<cLocPrestacao>3304557</cLocPrestacao>")
    municipal = f"<cTribMun>{municipal_code}</cTribMun>" if municipal_code else ""
    nbs_xml = f"<cNBS>{nbs}</cNBS>" if nbs else ""
    trade = ("<comExt><mdPrestacao>1</mdPrestacao><vincPrest>0</vincPrest><tpMoeda>220</tpMoeda>"
             "<vServMoeda>200.00</vServMoeda><mecAFComexP>01</mecAFComexP><mecAFComexT>01</mecAFComexT>"
             "<movTempBens>1</movTempBens><mdic>0</mdic></comExt>") if (service_country or taker_country) else ""
    work = (f"<obra><end><CEP>{work_site[0]}</CEP><nro>{work_site[1]}</nro></end></obra>"
            if work_site else "")
    retention = (f"<tpRetISSQN>2</tpRetISSQN><pAliq>{withheld_rate}</pAliq>" if withheld_rate
                 else "<tpRetISSQN>1</tpRetISSQN>")
    simples = f"<totTrib><pTotTribSN>{simples_rate}</pTotTribSN></totTrib>" if simples_rate else ""
    return f"""<?xml version="1.0" encoding="utf-8"?>
<NFSe versao="{layout}" xmlns="http://www.sped.fazenda.gov.br/nfse">
  <infNFSe Id="NFS{key}">
    <nNFSe>{number}</nNFSe>
    <xTribNac>Consultoria</xTribNac>
    <verAplic>teste</verAplic>
    <cStat>{status}</cStat>
    <dhProc>{competence}T10:00:00-03:00</dhProc>
    <emit><CNPJ>{issuer}</CNPJ><xNome>{issuer_name}</xNome></emit>
    <DPS versao="{layout}">
      <infDPS Id="DPS{key[:45]}">
        <tpAmb>1</tpAmb>
        <nDPS>{number}</nDPS>
        <dCompet>{competence}</dCompet>
        <prest><CNPJ>{issuer}</CNPJ><regTrib><opSimpNac>{tax_option}</opSimpNac><regApTribSN>1</regApTribSN><regEspTrib>0</regEspTrib></regTrib></prest>
        {taker}
        <serv>
          <locPrest>{place}</locPrest>
          <cServ><cTribNac>{service_code}</cTribNac>{municipal}<xDescServ>{description}</xDescServ>{nbs_xml}</cServ>
          {trade}{work}
        </serv>
        <valores><vServPrest><vServ>{value}</vServ></vServPrest><trib><tribMun><tribISSQN>1</tribISSQN>{retention}</tribMun>{simples}</trib></valores>
      </infDPS>
    </DPS>
  </infNFSe>
</NFSe>
""".encode()


def archive_event(key: str, kind: str = "101101", reason: str = "Erro na emissão") -> bytes:
    # Evento do acervo: 101101 cancelamento, 105102 cancelamento por substituição
    return f"""<?xml version="1.0" encoding="utf-8"?>
<evento versao="1.01" xmlns="http://www.sped.fazenda.gov.br/nfse">
  <infEvento Id="EVT{key}{kind}001">
    <pedRegEvento versao="1.01">
      <infPedReg Id="PRE{key}{kind}001">
        <chNFSe>{key}</chNFSe>
        <e{kind}><xDesc>Cancelamento de NFS-e</xDesc><xMotivo>{reason}</xMotivo></e{kind}>
      </infPedReg>
    </pedRegEvento>
  </infEvento>
</evento>
""".encode()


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
