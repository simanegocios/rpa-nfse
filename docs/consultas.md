# Consultas e relatórios

## `check_emissions.py`: quem emitiu nos últimos 30 dias

Para cada certificado do mapa, faz o login no portal, lê o painel "Últimas NFS-e
emitidas nos últimos 30 dias" da página inicial e gera a planilha
`notas-emitidas/verificacao-nfse-ultimos-30-dias.xlsx`. Só lê: nunca emite nada e
não passa por captcha.

Roda só com `AMBIENTE=producao`: na homologação o painel não mostra as notas reais
e o relatório sairia todo como "não emitiu".

```powershell
# Todos os certificados, com o navegador escondido
.venv\Scripts\python.exe check_emissions.py

# Só os 3 primeiros, para testar
.venv\Scripts\python.exe check_emissions.py --limit 3

# Com o navegador visível
.venv\Scripts\python.exe check_emissions.py --headful
```

## `analyze_xml.py`: mapear os serviços a partir das notas já emitidas

Lê uma pasta com os XMLs baixados do portal, com uma subpasta por empresa
(`<RAZÃO SOCIAL>/<ano>/<mês>/Emitidas/*.xml` e `.../Eventos/*.xml`), e gera a
planilha `analise-servicos.xlsx` dentro dessa pasta. Só lê arquivos locais: não
usa rede, certificado nem navegador, e não depende do `AMBIENTE`.

```powershell
# Todas as empresas da pasta
.venv\Scripts\python.exe analyze_xml.py "C:\caminho\xmls"

# Uma empresa só, com outro nome de saída
.venv\Scripts\python.exe analyze_xml.py "C:\caminho\xmls\LIKA SERVICOS ODONTOLOGICOS LTDA" --saida lika.xlsx

# Só as notas com competência a partir de julho/2026
.venv\Scripts\python.exe analyze_xml.py "C:\caminho\xmls" --desde 2026-07
```

Abas da planilha:

| Aba | O que tem |
|---|---|
| `Servicos_candidatos` | As notas **emitidas e ativas** agrupadas pelos campos fiscais do serviço (código, código municipal, NBS, retenção, local e comércio exterior). As primeiras colunas são as da aba Serviços de `empresas.xlsx`, já no formato aceito: a linha aprovada é copiada direto. A coluna `servico` (apelido) fica em branco para ser decidida na análise. Depois vêm as métricas: quantidade de notas, período, valores, tomadores, as descrições mais usadas e quantas obras diferentes. |
| `Empresas` | Por pasta de empresa (inclusive as que só têm notas recebidas): o regime tributário (`Simples Nacional`, `MEI` ou `Lucro Presumido ou Real`), se o RPA atende a empresa hoje (`atendida_pelo_rpa`: só Simples Nacional), o regime de apuração, o regime especial, as mudanças de regime no período, a `aliquota_simples` da nota mais recente (e as mudanças no período), a última alíquota do ISS retido e quantas notas estão ativas, canceladas e substituídas. |
| `Tomadores` | A recorrência de cada tomador por emissor (meses, valor total, se é sempre o mesmo serviço). |
| `Notas` | Uma linha por XML, com a direção (`emitida`, `recebida` ou `outra`, quando a empresa é intermediária, por exemplo), a situação (`ativa`, `cancelada`, `substituída`, pelos XMLs de evento) e todos os campos. |
| `Problemas` | XML que não abre, evento de nota fora da pasta, chave repetida, CNPJ diferente do resto da pasta, `cStat` diferente de 100. |

O regime vem do `<regTrib>` do prestador nas notas emitidas: `opSimpNac` (1 não
optante, 2 MEI, 3 ME/EPP), `regApTribSN` (a coluna `regime_simples` da planilha do
RPA) e `regEspTrib`. O XML não separa Lucro Presumido de Lucro Real: os dois são
"não optante". Empresas sem notas emitidas ficam sem regime.

O acervo traz em cada empresa as notas emitidas (`Emitidas`), as recebidas
(`Recebidas`) e outras (`Outros`). Só as emitidas viram serviço.

Descrição, obra, valor e tomador não separam serviços, porque mudam a cada nota. A
alíquota do ISS retido também não, porque é da empresa e muda com o RBT12. As
descrições são comparadas sem acento e com números, datas e meses trocados por `#`,
e a mais usada vira a sugestão. Notas antigas sem NBS ficam num grupo separado do
mesmo código com NBS: junte-os na análise.

Notas canceladas ficam só na aba Notas: as de teste (ex.: R$ 1,00 canceladas)
não viram serviço.

## Conferir uma nota específica

Para ver o XML e o DANFSe de uma nota já emitida, sem abrir o portal:

```powershell
.venv\Scripts\python.exe download_xml.py --chave <chave de acesso> --pdf
```

Ver [xml-e-danfse.md](xml-e-danfse.md).
