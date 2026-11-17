# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Visão geral

RPA em Python + Playwright (síncrono) que emite NFS-e no **Emissor Nacional** (nfse.gov.br). Ele faz login com certificado A1 (`.pfx`), lê as notas de uma planilha `.xlsx` e preenche o formulário da DPS etapa por etapa. Ao final pode emitir a nota e baixar o DANFSe (PDF).

## Comandos

```powershell
# Executar (Windows, venv local com Python 3.11)
.venv\Scripts\python.exe main.py

# Dependências: playwright, python-dotenv, cryptography, pypdf e openpyxl
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe -m playwright install chromium

# Recriar os modelos solicitacoes/notas.exemplo.xlsx e solicitacoes/empresas.exemplo.xlsx
.venv\Scripts\python.exe build_templates.py

# Renomear os DANFSe já baixados em DANFSE_DIR
.venv\Scripts\python.exe rename_danfse.py

# Gravar um fluxo novo no portal para mapear campos: loga com o certificado
# escolhido (menu ou CNPJ no argumento) e abre o Inspector com page.pause()
.venv\Scripts\python.exe record_session.py [cnpj]

# Gravar em uma página que não exige login
.venv\Scripts\python.exe -m playwright codegen <url>
```

O projeto não tem testes automatizados, lint nem build. A validação é feita rodando contra a **homologação** com `EMIT_NFSE=false`.

## Arquitetura

- `invoices.py`: lê e valida a planilha `.xlsx`, o único formato de entrada, na aba `Notas` (`SHEET_NAME`). Cada linha vira um `Invoice`. Os erros de formato aparecem **na leitura**, antes de abrir o navegador, como `InvoiceReadError` com a linha e a coluna da célula. Cada `parse_*` só levanta `ValueError` com a explicação, e `read_field` acrescenta a posição.
  As colunas da planilha ficam em português (`COLUMNS`), e `parse_row` as traduz para os atributos em inglês do `Invoice`. O `cnpj_emissor` é normalizado por `parse_cnpj`, que aceita pontuação e o CNPJ alfanumérico (vigente desde 07/2026) e confere os dígitos verificadores.
  - O arquivo é aberto duas vezes: `data_only=True` traz os valores e `data_only=False` distingue fórmula sem valor salvo de célula vazia.
  - `read_cell` aplica as regras comuns: recusa erro do Excel, fórmula sem valor, booleano e célula vazia (só `codigo_nbs` é opcional, porque nem toda nota o informa). A coluna precisa existir no cabeçalho mesmo quando a célula fica vazia. Linhas ocultas ou filtradas com dados são recusadas, para não emitir uma nota que a pessoa não está vendo.
  - Os parsers recebem o tipo real da célula. Documentos, códigos e Sim/Não só aceitam texto. **CNPJ/CPF numérico é recusado e nunca completado com zeros**, porque 11 dígitos podem ser um CPF ou um CNPJ cortado. `parse_taker_document` confere tamanho e dígitos verificadores.
  - Números viram `Decimal` por `number_from_float`, que remove só o ruído de ponto flutuante (`259.70999999` vira `259.71`; `1234.565` continua recusado). Texto em pt-BR (`1.234,56`, `R$`, espaço não separável) continua aceito, e `parse_amount` recusa `259.71`, que viraria `25971`.
  - A alíquota usa o formato da célula: com `%`, o Excel guarda a fração e `0.0839` vira `8,39`. Abaixo de 1 é recusada em qualquer forma.
  - `-` numa coluna opcional (`OPTIONAL_COLUMNS`: hoje só `codigo_nbs`) significa "vazio de propósito"; numa coluna obrigatória é erro.
  - Obra (`WORK_SITE_COLUMNS`: `obra_cep`, `obra_numero`, `obra_complemento`, `obra_bairro`, `obra_logradouro`, `obra_inscricao_imobiliaria`): opcionais **também no cabeçalho** (nas duas planilhas). `parse_work_site` devolve `None` com tudo vazio; com algo preenchido exige CEP e número, e bairro e logradouro juntos ou nenhum. CEP numérico é recusado (zeros à esquerda), como os documentos.
    - Só `obra_cep` e `obra_numero` (`COMPANY_WORK_SITE_COLUMNS`) podem vir de Empresas, para emissores que repetem a mesma obra. São herdados **em par**, só quando os dois estão vazios na nota, para não misturar CEP de um endereço com número de outro. Complemento, bairro, logradouro e inscrição continuam só na nota. `-` em `obra_cep` (ou `obra_numero`) na nota desliga a obra herdada, para notas da empresa com código que não é de obra.
- Planilha de empresas (`Companies`, opcional, em `COMPANIES_PATH`, aba `Empresas`): uma linha por `cnpj_emissor` com as colunas herdáveis (`INHERITABLE_COLUMNS`, todas exceto `PER_INVOICE_COLUMNS`: competência, documento do tomador e valor).
  - A mesclagem é **por célula** em `parse_row`: a célula de Notas vence; vazia (sem fórmula e sem `-`), usa-se a célula da empresa. Assim os mesmos `parse_*`, a alíquota com `%` e as mensagens com linha e coluna valem para as duas planilhas (erros em Empresas trazem o caminho do arquivo na frente).
  - Com `COMPANIES_PATH`, as colunas herdáveis podem faltar no cabeçalho de Notas. Vazio nas duas num campo obrigatório é erro que diz se o CNPJ não está cadastrado ou se a célula da empresa também está vazia. CNPJ sem linha em Empresas só dá erro se faltar campo.
  - A coluna de CNPJ de Empresas é validada em todas as linhas (é a chave; repetição é erro). O resto da linha, inclusive linha oculta, só é conferido nas empresas que aparecem nas notas, e a linha inteira, mesmo nos campos que a nota sobrescreve.
  - `Invoice.from_companies` marca as notas que herdaram algum campo, só para o resumo do `main.py`.
- `build_templates.py`: `write_workbook` gera a planilha (aba Notas ou Empresas) com colunas de texto e listas suspensas. O modelo de Empresas traz `razao_social` logo depois de `cnpj_emissor`, só para a pessoa identificar a empresa; o script não lê essa coluna (coluna com cabeçalho e fora de `COMPANY_COLUMNS` é ignorada). O script grava os modelos `solicitacoes/notas.exemplo.xlsx` e `solicitacoes/empresas.exemplo.xlsx`, versionados no Git.
- `certificates.py`: mapa CNPJ → certificado e conferência na inicialização.
  - `prepare_certificates` abre só os `.pfx` dos emissores da planilha, **antes de abrir o navegador**. Ele confere se o CNPJ de dentro do certificado bate com o mapa e se o certificado está na validade (com aviso a menos de 30 dias do vencimento). Todos os problemas aparecem juntos num `CertificateError`.
  - O CNPJ é lido do SubjectAltName (otherName OID `2.16.76.1.3.3`, padrão ICP-Brasil), com o CN `RAZAO SOCIAL:CNPJ` como segunda fonte.
  - A `cryptography` abre os `.pfx` legados (RC2/3DES) e os recriptografa em AES **só na memória**. O Playwright recebe bytes (`pfx`), não o caminho.
- `emission_log.py`: registro das notas emitidas, para evitar duplicatas quando uma execução é interrompida ou a planilha roda de novo.
  - Fica em `DANFSE_DIR/registro-de-nfse-emitidas-<ambiente>.xlsx` (aba `Registro`), um arquivo por ambiente: o que saiu em homologação não bloqueia produção.
  - O `.xlsx` é reescrito a cada nota, em arquivo temporário seguido de troca atômica. O Excel trava o arquivo aberto: `ensure_writable` confere antes de abrir o navegador, e `record` espera a pessoa fechar o arquivo, porque a nota já saiu e não pode ficar sem registro.
  - Identidade da nota: emissor + competência + documento do tomador (sem pontuação) + código municipal + valor + obra (`CEP, número`; vazio sem obra), calculada com a nota já completada pela planilha de empresas. A descrição fica de fora de propósito, para que corrigir o texto depois não emita a nota de novo. Notas iguais repetidas na planilha consomem uma linha do registro cada.
  - Possível duplicata: `split_pending` também devolve as notas pendentes que batem com uma linha **não usada** do registro em tudo menos o código municipal (caso típico: o código mudou em Empresas e uma planilha antiga rodou de novo). O `main.py` para antes de abrir o navegador. Só as linhas que sobraram contam, para duas notas legítimas que só diferem no serviço não serem bloqueadas.
  - Cada nota é gravada **logo após** o `emit_step`, antes do captcha. Se o `emit_step` falha, a nota é gravada como `a confirmar`, porque o clique pode ter emitido mesmo sem a mensagem de sucesso. As duas situações são puladas nas próximas execuções; para emitir de novo, apague a linha do registro.
  - Com `EMIT_NFSE=false` as notas registradas também são puladas, mas nada é gravado.
  - A coluna `obra` veio depois (`LATER_COLUMNS`): registro antigo sem ela é lido como obra vazia e ganha o cabeçalho na próxima gravação.
- `danfse.py`: lê o texto do PDF com a `pypdf` e renomeia o DANFSe para `NFSe <número> - <prestador> x <tomador>.pdf`.
  - `download_danfse` renomeia logo depois de salvar. Se a leitura falhar ou o nome já existir, o PDF fica com o nome da chave de acesso e o script só avisa. Nunca sobrescreve.
  - `rename_danfse.py` aplica o mesmo a todos os PDFs de `DANFSE_DIR`, para os baixados antes.
- `main.py`: todo o fluxo no navegador.
  - As notas são agrupadas por `issuer_cnpj` na ordem da primeira aparição. Cada emissor ganha um contexto novo (`open_context`) e um login próprio, porque o Playwright só aceita um certificado por origem em cada contexto. O `origin` precisa ser **só esquema + host** (`CERT_ORIGIN_*`), sem caminho.
  - Para cada nota: `fill_people_step` → `fill_service_step` (com `fill_work_site` no fim) → `fill_values_step` → (`emit_step` + `download_danfse`).
  - Helpers por tipo de componente do portal:
    - `select_chosen` / `select_chosen_by_text` para Chosen.js: setam o `<select>` escondido via jQuery e disparam `change`.
    - `search_select2` / `select_select2` / `select_city` para select2 com busca no servidor: esperam a resposta `_type=query`.
    - `check_radio`: os radios repetem o id, então o clique é no `<label>`.

### Configuração (`.env`, ver `.env.example`)

- `AMBIENTE=homologacao|producao` escolhe o sufixo das variáveis (`CERT_ORIGIN_HOMOLOGACAO`, `DPS_PEOPLE_URL_PRODUCAO` etc.). Um valor inválido aborta o script.
- `CERTS_MAP_PATH` (padrão `./certificados/certificados.json`): o mapa `{"<cnpj>": {"pfx": "...", "passphrase": "..."}}`, com o `pfx` relativo à pasta do JSON. O formato está em `certificados/certificados.exemplo.json`, o único arquivo dessa pasta que vai para o Git.
- `INVOICES_PATH`: a planilha `.xlsx` de entrada (em `solicitacoes/`; só `*.exemplo.xlsx` vai para o Git). Outra extensão aborta na leitura.
- `COMPANIES_PATH` (opcional): a planilha de empresas, normalmente `solicitacoes/empresas.xlsx`. Sem ela, o comportamento é o de antes. A alíquota do Simples pode ficar em Empresas, mas muda todo mês (RBT12): o resumo por emissor mostra a alíquota usada para ser conferida.
- `EMIT_NFSE`:
  - `false` (padrão), modo de conferência: preenche tudo, para na tela de revisão e chama `page.pause()`. Clique em "Resume" no Inspector para seguir para a próxima nota.
  - `true`: **emite de verdade** (definitivo) e baixa o DANFSe em `DANFSE_DIR` (`notas-emitidas/`).

## Particularidades do portal (não óbvias pelo código)

- **A ordem dos campos difere entre os ambientes.** Na produção, a pergunta "Preencher informações IBS/CBS?" vem antes da data de competência; na homologação, depois. `fill_people_step` detecta qual aparece primeiro. Não simplifique essa lógica.
- **O download do DANFSe exige hCaptcha resolvido por uma pessoa.** O script espera até 5 min (`CAPTCHA_TIMEOUT_MS`). Os cliques no captcha nunca devem ser automatizados. O PDF precisa de `download.save_as()`, porque a pasta temporária do Playwright é apagada quando o navegador fecha.
- **Os campos numéricos têm máscara de 2 casas.** Com mais casas os dígitos se deslocam (`0,879` vira `8,79`), por isso `parse_two_decimals` recusa esses valores.
- **A busca de município não aceita "/".** Digita-se só a cidade, e o resultado é comparado com `Cidade/UF` normalizado (sem acento nem caixa, hífen e apóstrofo tratados como espaço).
- O nome do tomador é somente leitura: o portal o preenche após a busca do CPF/CNPJ. Por isso a planilha não tem coluna de nome (uma coluna `nome_tomador` em planilha antiga é ignorada), e as mensagens identificam a nota pelo documento do tomador.
- O código complementar municipal só carrega depois do código de tributação nacional.
- **Informações para Obra** (`#pnlObraInformada`) só aparece com códigos de tributação de obra (item 07 e alguns de 14 e 99). Obra na planilha com um código que não libera a seção é erro antes de avançar (o Ambiente Nacional rejeitaria, E0372). Sem obra na planilha a seção não é tocada. O script marca "Endereço no Brasil", digita o CEP e sai do campo: o portal preenche município, bairro e logradouro. `obra_bairro`/`obra_logradouro` sobrescrevem o CEP ou completam um CEP genérico de cidade (sem eles, CEP genérico é erro).
- O código NBS é buscado no portal sem os pontos (`1.2301.22.00` vira `123012200`). `parse_nbs_code` aceita as duas formas na planilha e devolve só os dígitos. Quando a célula está vazia, o campo não é preenchido. O NBS fica fora da identidade da nota no registro, como a descrição.

### Ainda não suportado (o script levanta `NotImplementedError` de propósito)

- `info_ibs_cbs = Sim`: o portal abre campos extras não mapeados.
- `iss_retido = Sim`: o portal pede quem retém, e esses campos não estão mapeados.
- Obra por Código de obra (CNO), CIB ou Endereço no exterior: só "Endereço no Brasil" tem colunas.
- Imunidade/exportação está fixa em "Não", e PIS/COFINS em "00 - Nenhum" / "Não retidos".

Para suportar um caso novo, o usuário grava o preenchimento com o Playwright Inspector/codegen e cola a gravação. A tarefa é traduzir para os helpers existentes, descartando cliques que só conferem texto na tela e qualquer interação com o hCaptcha.

## Certificados A1

Muitos `.pfx` brasileiros usam criptografia legada que o OpenSSL 3/Playwright recusa ("Unsupported TLS certificate"). **Não é mais preciso converter**: `certificates.py` recriptografa em AES na memória, e o mapa pode apontar direto para o `.pfx` original. As cópias `-aes` antigas continuam funcionando.

Para conferir um certificado na mão, use o `openssl`. Ele não está no PATH do PowerShell: vem com o Git para Windows em `C:\Program Files\Git\ucrt64\bin\openssl.exe` (OpenSSL 3.5) e só está no PATH dentro do Git Bash, que é o shell da ferramenta Bash do Claude Code.

```powershell
$openssl = "C:\Program Files\Git\ucrt64\bin\openssl.exe"
& $openssl pkcs12 -legacy -in X.pfx -nokeys -passin pass:SENHA | & $openssl x509 -noout -subject -enddate
```

Os arquivos em `certificados/` seguem o padrão `<CNPJ>-<Razao-Social>.pfx`.

`certificados/` (exceto `certificados.exemplo.json`), `.env`, `solicitacoes/*` (exceto exemplos) e `notas-emitidas/` estão no `.gitignore` e nunca devem ser commitados.

## Convenções

- Identificadores (variáveis, funções, constantes) em **inglês**; comentários e mensagens ao usuário em **português**.
- Comentários explicam o *porquê* de cada contorno do portal. Mantenha esse padrão ao adicionar etapas.
- Mensagens de commit seguem Conventional Commits em inglês (`feat: ...`, `refactor: ...`).

## Pendências / ideias

- Pesquisar se a API oficial da NFS-e Nacional fornece o DANFSe/XML pela chave de acesso com o mesmo certificado A1, o que eliminaria o captcha. Ainda não verificado.
