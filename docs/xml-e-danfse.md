# XML e DANFSe (PDF)

O XML vem da API da SEFIN Nacional, com o certificado A1 do emissor, e o DANFSe é
gerado a partir dele, no leiaute da NT 008. Nada disso usa o navegador nem tem
captcha. Os scripts só leem da API: nenhum emite, cancela ou altera nota.

## `download_xml.py`: pelo registro de emissões

Baixa o XML de todas as notas do registro do ambiente atual que ainda não estão
em `notas-emitidas/xml/<ambiente>/`. Pode rodar quantas vezes quiser: o que já foi
baixado é pulado.

```powershell
# Só os XMLs
.venv\Scripts\python.exe download_xml.py

# XMLs e DANFSe
.venv\Scripts\python.exe download_xml.py --pdf

# Só as notas de um emissor
.venv\Scripts\python.exe download_xml.py --cnpj 53336529000147 --pdf

# No máximo 5 XMLs nesta execução
.venv\Scripts\python.exe download_xml.py --limit 5
```

As linhas do registro sem chave de acesso (notas `a confirmar` ou registradas antes
da coluna existir) aparecem como `SEM CHAVE ... confira no portal`. É só um aviso:
para essas notas, use o `--chave` abaixo.

## `download_xml.py --chave`: notas avulsas

Baixa só as chaves informadas, sem ler o registro. Serve para notas emitidas fora
do RPA ou antes do registro ter a chave. As chaves podem ser de emissores
diferentes, desde que estejam no mapa de certificados.

```powershell
.venv\Scripts\python.exe download_xml.py --chave 33045572224796022000178000000000014726112759393310 --pdf

# Várias chaves de uma vez
.venv\Scripts\python.exe download_xml.py --chave <chave1> <chave2> <chave3> --pdf
```

`--chave` não combina com `--cnpj` nem com `--limit`.

## Como o DANFSe é gerado

- Arquivo: `notas-emitidas/NFSe <número> - <prestador> x <tomador>.pdf`.
- **Nunca sobrescreve.** Se já existe um PDF com esse nome (por exemplo, baixado do
  portal), ele é mantido e nada é gerado. Para refazer um PDF, apague-o e rode de novo.
- Homologação: o PDF traz a tarja "NFS-e SEM VALIDADE JURÍDICA".
- Nota cancelada ou substituída: o script consulta os eventos da nota antes de gerar
  e põe a marca d'água "CANCELADA" ou "SUBSTITUÍDA". Se essa consulta falhar, o PDF
  não é gerado, para não sair sem a marca. Um PDF gerado antes do cancelamento não
  é atualizado sozinho: apague-o e rode com `--chave <chave> --pdf`.

## Saída e código de retorno

No fim aparece um resumo (`XML: N baixado(s)`, `DANFSe: N gerado(s)`). O script sai
com código 1 se algum download ou PDF falhar; as mensagens `FALHOU` dizem o motivo
(ex.: `E2401 Chave de acesso não encontrada`).

Chave com letras na produção (`E2406 A chave de acesso consultada deve conter 50
números`): o portal da produção já gera chaves que terminam com letras, mas a API
ainda não as aceita (12/2026). A nota existe; só o XML não sai pela API. Baixe o XML
pelo portal (`open_portal.py`, "Baixar XML"), copie-o para `notas-emitidas/xml/producao/`
e rode `download_xml.py --pdf` para gerar o DANFSe. Quando a API for atualizada, o
`download_xml.py` volta a baixá-las sozinho.

## `rename_danfse.py`: renomear PDFs antigos

Renomeia os DANFSe de `notas-emitidas/` para o padrão
`NFSe <número> - <prestador> x <tomador>.pdf`, lendo o texto do PDF. Serve para os
PDFs baixados do portal com o nome da chave. Nunca sobrescreve.

```powershell
.venv\Scripts\python.exe rename_danfse.py
```
