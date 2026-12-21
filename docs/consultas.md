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

Para comparar com outra planilha de empresas ou outro mapa de certificados (o
padrão é o `COMPANIES_PATH` e o `CERTS_MAP_PATH` do `.env`):

```powershell
.venv\Scripts\python.exe analyze_xml.py "C:\caminho\xmls" --empresas solicitacoes\empresas.xlsx --certificados certificados\certificados.json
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

### Colunas que ajudam a preencher o `empresas.xlsx`

Em `Servicos_candidatos`, logo depois das colunas da aba Serviços:

| Coluna | O que diz |
|---|---|
| `validacao` | `ok` ou o erro que a linha daria colada na aba Serviços (mesmas regras do `invoices.py`). |
| `mapeamento` | `empresa nova`, `serviço novo`, `cadastrado` ou `diverge`, comparando com a planilha de empresas atual pelo código municipal (ou nacional) e pelo país. |
| `servico_cadastrado` / `diferencas` | O apelido do serviço cadastrado com o mesmo código e cada campo diferente (`cadastro X ≠ notas Y`). O cadastro é lido com a herança da aba Empresas. NBS vazio nas notas antigas não conta como diferença. |
| `sugestao_juntar` | Candidatos com o mesmo código: as notas sem NBS e o candidato com NBS a juntar, ou o que muda entre eles. |
| `descricao_onde` | Se a descrição pode ficar no serviço (texto fixo) ou deve ir na nota (o texto muda). |
| `tomador_fixo` | Quando todas as notas do serviço têm o mesmo tomador: candidato a ir para o serviço. |

Em `Empresas`, as primeiras colunas são as da aba Empresas do modelo (`cnpj_emissor`,
`razao_social`, `contato`, `regime_tributario`, `regime_simples`, `info_ibs_cbs`,
`aliquota_simples`, `aliquota_iss_retido`). Depois vêm:
- `certificado` e `certificado_validade`: `ok`, `vence em N dias` (menos de 30), `vencido`, `não cadastrado` ou o erro do mapa;
- `mapeamento` (`nova`, `cadastrada`, `diverge`) e `diferencas` (regime, alíquota do Simples, IBS/CBS);
- `servicos_cadastrados_sem_notas`: serviços do cadastro sem nota no período analisado;
- `aviso_aliquota`: a última nota é de antes do mês passado, e a alíquota do Simples (RBT12) provavelmente mudou.

A planilha de empresas é lida pelo nome das abas e das colunas: mudar linhas,
a ordem das colunas ou acrescentar colunas não exige mudar o script. Sem a aba
`Empresas` ou sem as colunas `cnpj_emissor`/`servico`, o script para com o erro.
Faltando uma coluna comparada (código, NBS, município, ISS, alíquota, regime) ou
com uma coluna que o RPA não lê (nome trocado, por exemplo), ele avisa no terminal
e na aba `Problemas`.

O `contato` vem do telefone e do e-mail do emitente nas notas do leiaute 1.01 e às
vezes é o da contabilidade: confira antes de copiar.

Notas canceladas ficam só na aba Notas: as de teste (ex.: R$ 1,00 canceladas)
não viram serviço.

## `build_cards.py`: fichas de serviço por cliente

Gera uma ficha `.md` por empresa, que diz **qual serviço usar** num pedido. Ela serve
ao analista novo e ao agente de IA que vai ler os pedidos por e-mail. A ficha sai do
mesmo acervo de XMLs do `analyze_xml.py` e da planilha de empresas (`COMPANIES_PATH`
ou `--empresas`). Só lê arquivos locais.

```powershell
# Primeira leva, em solicitacoes\fichas, para revisão
.venv\Scripts\python.exe build_cards.py "C:\caminho\xmls" --desde 2026-07

# Direto na pasta das fichas no Drive: só as empresas novas ganham ficha
.venv\Scripts\python.exe build_cards.py "C:\caminho\xmls" --saida "G:\...\biblioteca-nfse\_fichas"

# Refazer o retrato do histórico (de todas, ou só dos CNPJs informados)
.venv\Scripts\python.exe build_cards.py "C:\caminho\xmls" --saida "G:\...\_fichas" --atualizar-historico 11401180000130
```

- O nome do arquivo é `<cnpj> - <apelido>.md`. O apelido pode ser trocado à mão: a
  ficha é achada pelo CNPJ. Duas fichas do mesmo CNPJ: nenhuma é alterada, e o script
  avisa.
- **Ficha que já existe nunca é reescrita.** Depois de criada, quem a mantém é um
  analista, ou o agente a pedido de um analista, e cada mudança vai para "Histórico de
  alterações".
- Com `--atualizar-historico`, só o trecho entre `<!-- historico:inicio` e
  `<!-- historico:fim -->` é refeito: serviços da planilha, tomadores PJ → serviço
  usado, descrições que se repetem e pendências. O resto do arquivo fica igual,
  inclusive o BOM e as quebras de linha do Bloco de Notas, e entra uma linha datada
  no histórico. Ficha sem os marcadores não é alterada.
- A cada execução, os nomes em negrito de "Qual serviço usar" são conferidos com a
  coluna `servico` da planilha. Nome que não existe vira aviso.

### Aprovação pela equipe fiscal

Toda ficha nova nasce como rascunho. No topo do arquivo:

```yaml
status: rascunho
aprovada_por: ""
aprovada_em: ""
```

Depois da revisão, quem aprova troca para `status: aprovada`, preenche `aprovada_por`
(o nome) e `aprovada_em` (data `AAAA-MM-DD`) e anota a aprovação em "Histórico de
alterações". O script nunca muda o status, nem ao refazer o retrato do histórico.
Ficha sem o campo `status` vale rascunho.

Para ver o que falta, sem ler o acervo e sem gravar nada:

```powershell
.venv\Scripts\python.exe build_cards.py --pendentes --saida "G:\...\biblioteca-nfse\_fichas"
```

A lista mostra as fichas em rascunho, com status desconhecido, aprovadas sem nome ou
data, com seções ainda "(a preencher)" ou com um nome de serviço que não existe na
planilha. Uma ficha aprovada e sem pendência não aparece.
- Dados pessoais: só o tomador com CNPJ aparece pelo nome. Pessoa física, tomador não
  informado e tomador no exterior aparecem só como contagem (o exterior, por país). As
  descrições vêm só das notas para CNPJ, só quando o texto se repete e com os números
  trocados por `#`. Revise as fichas antes de publicá-las: a razão social de MEI traz o
  CPF do titular.
- Ficha salva fora de UTF-8 (ANSI, por exemplo) vira aviso e não é lida nem alterada:
  salve-a de novo como UTF-8.

## `build_errors.py`: base de erros da NFS-e

Gera um arquivo `.md` por código de erro (`E0372.md`), com a mensagem e a regra oficiais
do Anexo I e espaço para o analista escrever **o que significa** e **como corrigir**.
Ela serve ao analista e ao agente de IA que vai explicar as rejeições. Só lê arquivos
locais: o Anexo é o mais novo de `docs/gov-docs/`.

```powershell
# Todos os códigos, em solicitacoes\erros, para revisão
.venv\Scripts\python.exe build_errors.py

# Só alguns códigos
.venv\Scripts\python.exe build_errors.py E0312 E0372

# Direto na pasta do Drive: só os códigos novos ganham arquivo
.venv\Scripts\python.exe build_errors.py --saida "G:\...\biblioteca-nfse\_erros"

# O que falta revisar ou aprovar
.venv\Scripts\python.exe build_errors.py --pendentes --saida "G:\...\biblioteca-nfse\_erros"
```

- **Arquivo que já existe nunca é reescrito.** Edite fora do trecho "Regra oficial" e
  registre a mudança em "Histórico de alterações". O arquivo pode ser renomeado, desde
  que continue começando pelo código (`E0372 - obra.md`).
- Saiu um Anexo novo: rode `check_gov_docs.py --baixar` e depois o `build_errors.py`. Ele
  cria os códigos novos e lista os que mudaram, com a mensagem ou a regra nova, e os que
  saíram do Anexo. Quem atualiza o arquivo é o analista: o aviso some quando o trecho
  "Regra oficial" fica igual ao do Anexo.
- A aprovação é a mesma das fichas: `status: aprovada`, `aprovada_por` e `aprovada_em`. O
  `--pendentes` só conta os ainda não preenchidos, porque são centenas, e detalha os que
  estão em revisão.
- `conferida_na_emissao: não` no topo: a regra não é conferida na nota enviada pelo
  prestador. Deixe esses por último.
- Um erro que não está no Anexo I (ex.: `E2401`, da consulta pela API) pode ter um
  arquivo escrito à mão na mesma pasta.
- Em "Casos já vistos", nunca coloque nome, CPF ou CNPJ de cliente.

## `check_gov_docs.py`: documentação oficial da NFS-e

Confere se o gov.br publicou versão nova dos anexos, das notas técnicas e dos esquemas
XSD, nas páginas "Documentação atual" e "RTC". Não usa certificado nem depende do
`AMBIENTE`: os arquivos são públicos. Rode antes de usar um anexo (por exemplo, para a
base de erros) e quando sair uma nota técnica.

```powershell
# Só conferir, sem gravar nada
.venv\Scripts\python.exe check_gov_docs.py

# Baixar os documentos acompanhados que faltam
.venv\Scripts\python.exe check_gov_docs.py --baixar
```

- Acompanhados: Anexo I (regras e códigos de erro), Anexo A (municípios e países),
  Anexo B (NBS e lista de serviços), NT 008 (DANFSe) e esquemas XSD a partir da 1.02. Os
  outros aparecem na lista quando são novos, mas não são baixados.
- Os arquivos ficam em [`gov-docs/`](gov-docs/LEIAME.md), com a URL e a data de download
  de cada um. Versão nova entra ao lado da anterior, e nenhum documento é sobrescrito.
- Sai com código 1 se faltar baixar um documento acompanhado ou se houver problema: sem
  rede, página com outro formato ou arquivo da pasta alterado.
- A conferência compara os links, não o conteúdo: se o gov.br trocar um arquivo sem mudar
  o nome, isso só aparece quando ele for baixado de novo.
- "Só na listagem": o arquivo está na pasta do portal, mas o texto da página não aponta
  mais para ele. Em geral é uma versão substituída.
- Depois do `--baixar`, revise e versione a pasta inteira. Para conferir os arquivos, no
  Git Bash: `cd docs/gov-docs && sha256sum -c SHA256SUMS`.

## Conferir uma nota específica

Para ver o XML e o DANFSe de uma nota já emitida, sem abrir o portal:

```powershell
.venv\Scripts\python.exe download_xml.py --chave <chave de acesso> --pdf
```

Ver [xml-e-danfse.md](xml-e-danfse.md).
