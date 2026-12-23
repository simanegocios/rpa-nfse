# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Visão geral

RPA em Python + Playwright (síncrono) que emite NFS-e no **Emissor Nacional** (nfse.gov.br). Ele faz login com certificado A1 (`.pfx`), lê as notas de uma planilha `.xlsx` e preenche o formulário da DPS etapa por etapa. Ao final pode emitir a nota e baixar o DANFSe (PDF).

## Comandos

O guia de uso para pessoas, separado por finalidade, fica em [`docs/`](docs/README.md). Ao criar ou mudar um script, atualize o arquivo correspondente lá.

```powershell
# Executar (Windows, venv local com Python 3.11)
.venv\Scripts\python.exe main.py

# Dependências: playwright, python-dotenv, cryptography, pypdf, openpyxl, certifi e reportlab
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe -m playwright install chromium

# Recriar os modelos solicitacoes/notas.exemplo.xlsx e solicitacoes/empresas.exemplo.xlsx
.venv\Scripts\python.exe build_templates.py

# Conferir todos os certificados do mapa, sem navegador: arquivo, senha,
# CNPJ e validade (sai com código 1 se algum tiver problema)
.venv\Scripts\python.exe check_certificates.py

# Conferir um .pfx avulso, fora do mapa: senha, CNPJ (e se bate com o do nome
# do arquivo) e validade. Sem a senha no argumento, ela é pedida no terminal
.venv\Scripts\python.exe check_certificate.py <caminho.pfx> [senha]

# Verificar, para cada certificado do mapa, se houve NFS-e nos últimos 30 dias:
# loga com cada um, lê o painel da home e gera DANFSE_DIR/verificacao-nfse-ultimos-30-dias.xlsx.
# Só leitura (não emite nada). --limit N processa só os N primeiros; --headful mostra o navegador
.venv\Scripts\python.exe check_emissions.py [--limit N] [--headful]

# Planilha de análise dos XMLs já emitidos (pasta com uma subpasta por empresa), para mapear
# a aba Serviços: grava <pasta>/analise-servicos.xlsx. Só lê arquivos locais
# Compara com a planilha de empresas (COMPANIES_PATH ou --empresas) e confere os certificados do mapa
.venv\Scripts\python.exe analyze_xml.py <pasta> [--saida arquivo.xlsx] [--desde AAAA-MM] [--empresas X.xlsx] [--certificados X.json]

# Fichas de serviço por cliente (.md) a partir do mesmo acervo e da planilha de empresas:
# só cria as que faltam em --saida (padrão solicitacoes/fichas); --atualizar-historico [CNPJ ...]
# refaz só o trecho gerado. Só lê arquivos locais
.venv\Scripts\python.exe build_cards.py <pasta> [--saida PASTA] [--desde AAAA-MM] [--empresas X.xlsx] [--atualizar-historico [CNPJ ...]]
# Fichas ainda não aprovadas pela equipe fiscal ou com "(a preencher)", sem ler o acervo nem gravar
.venv\Scripts\python.exe build_cards.py --pendentes [--saida PASTA] [--empresas X.xlsx]

# Base de erros da NFS-e: um .md por código, com a regra oficial do Anexo I mais novo de docs/gov-docs/.
# Só cria os que faltam em --saida (padrão solicitacoes/erros) e avisa quando o Anexo mudou. Só lê arquivos locais
.venv\Scripts\python.exe build_errors.py [CODIGO ...] [--saida PASTA] [--anexo arquivo.xlsx]
# O que falta revisar ou aprovar, sem ler o Anexo nem gravar
.venv\Scripts\python.exe build_errors.py --pendentes [--saida PASTA]

# Renomear os DANFSe já baixados em DANFSE_DIR
.venv\Scripts\python.exe rename_danfse.py

# Baixar pela API (sem captcha) o XML das notas do registro do ambiente atual que
# ainda não estão em DANFSE_DIR/xml/<ambiente>/. Só leitura; pode rodar de novo à vontade.
# --cnpj só um emissor; --limit N no máximo N notas; --pdf gera também o DANFSe de cada
# XML salvo sem PDF de mesmo nome em DANFSE_DIR. Sai com código 1 se algo falhar
.venv\Scripts\python.exe download_xml.py [--cnpj CNPJ] [--limit N] [--pdf]
# --chave: só estas chaves (de qualquer emissor do mapa), sem ler o registro
.venv\Scripts\python.exe download_xml.py --chave CHAVE [CHAVE ...] [--pdf]

# Conferir se o gov.br publicou versão nova da documentação oficial (anexos, NT 008, XSD).
# Sem argumento só lê; --baixar grava em docs/gov-docs/ os documentos acompanhados que faltam.
# Sai com código 1 se faltar algum. Rodar antes de usar um anexo e quando sair uma NT
.venv\Scripts\python.exe check_gov_docs.py [--baixar]

# Gravar um fluxo novo no portal para mapear campos: loga com o certificado
# escolhido (menu ou CNPJ no argumento) e abre o Inspector com page.pause()
.venv\Scripts\python.exe record_session.py [cnpj]

# Abrir o portal já logado (menu ou CNPJ no argumento) para navegar à mão, sem
# Inspector; tudo o que for baixado vai para DANFSE_DIR/downloads/<ambiente>/<cnpj>/.
# Termina quando a janela do navegador é fechada
.venv\Scripts\python.exe open_portal.py [cnpj]

# Gravar em uma página que não exige login
.venv\Scripts\python.exe -m playwright codegen <url>

# Testes automatizados e lint (dependências de desenvolvimento em requirements-dev.txt)
.venv\Scripts\python.exe -m pip install -r requirements-dev.txt
.venv\Scripts\python.exe -m pytest
.venv\Scripts\python.exe -m ruff check .
```

Os testes (`tests/`, ver "Testes e CI") cobrem o que não depende do portal. O projeto não tem build. O fluxo no navegador é validado rodando contra a **homologação** (Produção Restrita, sem valor fiscal). Lá o Claude Code está autorizado a abrir o portal com o `open_portal.py` (CNPJ do emissor da nota de teste ou outro do mapa de certificados), rodar o `main.py` e **emitir notas de teste** para investigar problemas; o XML vem pela API e o DANFSe é gerado localmente, sem captcha, e o `download_xml.py` pode rodar à vontade na homologação. Só com `DANFSE_PORTAL=true` o DANFSe vem do portal e depende de uma pessoa, por causa do hCaptcha. Na **produção**, o Claude Code pode conferir, ler e checar os campos: rodar o `download_xml.py` (inclusive `--chave` e `--pdf`), os `check_*.py`, abrir o portal com o `open_portal.py` só para olhar e rodar o `main.py` com `EMIT_NFSE=false` (para na revisão). **Nenhuma emissão, cancelamento ou substituição de nota na produção sem autorização direta do usuário na conversa.** Antes de rodar qualquer script, confira o `AMBIENTE` do `.env`: o usuário o troca para `producao` nas próprias execuções.

## Arquitetura

- `invoices.py`: lê e valida a planilha `.xlsx`, o único formato de entrada, na aba `Notas` (`SHEET_NAME`). Cada linha vira um `Invoice`. Os erros de formato aparecem **na leitura**, antes de abrir o navegador, como `InvoiceReadError` com a linha e a coluna da célula. Cada `parse_*` só levanta `ValueError` com a explicação, e `read_field` acrescenta a posição.
  As colunas da planilha ficam em português (`COLUMNS`), e `parse_row` as traduz para os atributos em inglês do `Invoice`. O `cnpj_emissor` é normalizado por `parse_cnpj`, que aceita pontuação e o CNPJ alfanumérico (vigente desde 07/2026) e confere os dígitos verificadores.
  - O arquivo é aberto duas vezes: `data_only=True` traz os valores e `data_only=False` distingue fórmula sem valor salvo de célula vazia.
  - `read_cell` aplica as regras comuns: recusa erro do Excel, fórmula sem valor, booleano e célula vazia (só `codigo_nbs` é opcional, porque nem toda nota o informa). A coluna precisa existir no cabeçalho mesmo quando a célula fica vazia. Linhas ocultas ou filtradas com dados são recusadas, para não emitir uma nota que a pessoa não está vendo.
  - Os parsers recebem o tipo real da célula. Documentos, códigos e Sim/Não só aceitam texto. **CNPJ/CPF numérico é recusado e nunca completado com zeros**, porque 11 dígitos podem ser um CPF ou um CNPJ cortado. `parse_taker_document` confere tamanho e dígitos verificadores.
  - Números viram `Decimal` por `number_from_float`, que remove só o ruído de ponto flutuante (`259.70999999` vira `259.71`; `1234.565` continua recusado). Texto em pt-BR (`1.234,56`, `R$`, espaço não separável) continua aceito, e `parse_amount` recusa `259.71`, que viraria `25971`.
  - A alíquota usa o formato da célula: com `%`, o Excel guarda a fração e `0.0839` vira `8,39`. Abaixo de 1 é recusada em qualquer forma.
  - `parse_municipal_code` remove os espaços do `codigo_complementar_municipal` (inclusive o não separável, comum ao colar de página ou PDF) e exige o formato `NN.NN.NN.NNN`. O portal procura a opção pelo texto, e um espaço no meio fazia a busca esperar até o tempo limite.
  - `codigo_complementar_municipal` aceita `-` (`REQUIRED_DASH_COLUMNS`) para municípios sem código complementar (ex.: Nova Lima/MG, onde o portal nem mostra o campo): a nota segue sem preencher o campo. A célula vazia continua sendo erro, para um código esquecido não passar.
  - `parse_service_code` aceita o `codigo_tributacao_nacional` com ou sem pontos (`170601`) e devolve com pontos, porque o script escolhe a opção do portal (`17.06.01 - ...`) pelo texto.
  - `-` numa coluna opcional ou de bloco (`DASH_COLUMNS`) significa "vazio de propósito" e desliga o valor do serviço e da empresa; numa coluna obrigatória é erro.
  - Obra (`WORK_SITE_COLUMNS`: `obra_cep`, `obra_numero`, `obra_complemento`, `obra_bairro`, `obra_logradouro`, `obra_inscricao_imobiliaria`): opcionais **também no cabeçalho** (nas duas planilhas). `parse_work_site` devolve `None` com tudo vazio; com algo preenchido exige CEP e número, e bairro e logradouro juntos ou nenhum. CEP numérico é recusado (zeros à esquerda), como os documentos.
    - A obra pode vir do serviço ou da empresa, para emissores que repetem a mesma obra. Ela vem **em bloco** do primeiro nível (Notas → Serviço → Empresa) com alguma coluna da obra preenchida, para não misturar o CEP de um endereço com o número de outro. `-` em qualquer coluna da obra desliga a obra dos níveis de baixo, para notas com código que não é de obra.
  - Tomador e local da prestação: colunas opcionais no cabeçalho (planilhas antigas continuam valendo).
    - `localizacao_tomador` (`Brasil` / `Exterior` / `Não informado`; vazio = Brasil). Com Brasil, `documento_tomador` é obrigatório como antes e as colunas do exterior precisam estar vazias. A exceção é `nome_tomador`, que planilhas antigas têm e continua ignorado.
    - Com Exterior (sem NIF), `documento_tomador` precisa ficar vazio: NIF não é suportado. São obrigatórias as colunas de `FOREIGN_TAKER_COLUMNS`: `nome_tomador`, `logradouro_tomador`, `numero_tomador`, `bairro_tomador`, `cidade_tomador`, `codigo_postal`, `regiao_tomador`, `pais_tomador` e `motivo_nao_nif`. Só `complemento_tomador` é opcional. Viram um `ForeignTaker`.
    - `pais_prestacao`: vazio ou Brasil mantém `municipio_prestacao` e `codigo_complementar_municipal`. Com país estrangeiro, os dois ficam vazios (ver País × município abaixo).
    - Comércio exterior (`FOREIGN_TRADE_COLUMNS`: `modo_prestacao`, `vinculo_partes`, `moeda`, `valor_moeda_estrangeira`, `mecanismo_apoio_prestador`, `mecanismo_apoio_tomador`, `movimentacao_temp_bens`, `compartilhar_mdic`): obrigatórias quando o tomador ou a prestação está no exterior (regra do portal), menos `valor_moeda_estrangeira` (`OPTIONAL_FOREIGN_TRADE_COLUMNS`): vazio ou `-` deixa o "Valor Total da Fatura de Serviços" em branco (ex.: tomador no exterior pagando em reais, `moeda` = `BRL`). Fora disso, as da nota são recusadas e as de Serviço e Empresa ignoradas (o mesmo serviço pode ter clientes no Brasil e no exterior). Viram um `ForeignTrade`.
    - Herança (ver "Planilha de empresas"):
      - O tomador (`TAKER_COLUMNS`: `localizacao_tomador`, `documento_tomador` e as colunas do exterior) vem **em bloco** da nota ou do serviço, **nunca da empresa** (célula de tomador preenchida em Empresas é erro). Vem do serviço só quando todas essas células estão vazias na nota, para nunca misturar o nome de um cliente com o endereço ou o documento de outro. Com qualquer uma preenchida, o tomador inteiro vem da nota, e o erro de campo vazio diz isso.
      - País × município: o primeiro nível com `pais_prestacao` ou `municipio_prestacao` preenchido decide o país (com o município e sem país, Brasil; `-` no país também força o Brasil). No Brasil, município e código complementar vêm célula a célula. Com país estrangeiro, município e código dos níveis acima do que decidiu e os da nota são recusados; os do serviço ou da empresa que decidiu e os de baixo, ignorados (compatível com o país estrangeiro em Empresas de antes).
      - O comércio exterior vem célula a célula: o serviço (ou a empresa) fixa modo, vínculo, moeda e mecanismos, e a nota traz só `valor_moeda_estrangeira`, quando há.
    - As listas fechadas (`TAKER_LOCATIONS`, `NIF_REASONS`, `SERVICE_MODES`, `PARTY_LINKS`, `PROVIDER_SUPPORT`, `TAKER_SUPPORT`, `TEMPORARY_GOODS`) mapeiam o texto exibido no portal para o `value` da opção. `choice_parser` compara sem acento nem caixa (`normalize_text`) e devolve o `value`, que o navegador usa.
    - País: `countries.py` (copiado do portal) e `country_parser`, que aceita o nome ("Estados Unidos") ou o código ISO alfa-2 ("US") e devolve o código. Moeda: `currencies.py` (siglas e nomes copiados da lista do portal, com o número da tabela oficial ISO 4217) e `parse_currency_code`, que aceita a sigla (`USD`, sem diferenciar maiúsculas) ou o número ISO 4217 (`840`; `32` vira `032`, porque o código sempre tem 3 dígitos) e devolve a sigla. O modelo usa a sigla, com lista suspensa.
    - `Invoice.taker_label` identifica o tomador nas mensagens: o documento ou "NOME (País)".
  - Retenção do ISSQN (`ISS_WITHHOLDING_COLUMNS`: `iss_retido_por`, `aliquota_iss_retido`): opcionais no cabeçalho (nas duas planilhas), lidas só com `iss_retido = Sim` e transformadas num `IssWithholding` (`Invoice.iss_withholding`; `None` sem retenção).
    - `iss_retido_por`: `Tomador` / `Intermediário` (`ISS_WITHHELD_BY`, com o `value` do radio, igual ao `tpRetISSQN` do XML: 2 e 3). Vazio vale Tomador. Intermediário é lido, mas o preenchimento levanta `NotImplementedError`.
    - `aliquota_iss_retido` é obrigatória com Sim. `parse_iss_rate` usa as regras de % da `aliquota_simples` (`parse_percent`: formato da célula, texto pt-BR, 2 casas), mas com a faixa de 1,8% a 5% (`ISS_RATE_RANGE`) no lugar de 1 a 100. O máximo é o da LC 116/2003. O mínimo fica abaixo dos 2% da lei para aceitar alíquotas menores. Isso pega a alíquota do Simples na coluna errada e a fração sem formato de %.
    - Com `iss_retido = Não`, as duas colunas são recusadas na nota e ignoradas em Serviço e Empresa, como o comércio exterior.
    - Herança célula a célula (`CELL_INHERITED_OPTIONAL_COLUMNS`): o serviço fixa `iss_retido`/`iss_retido_por` e a empresa a alíquota. A alíquota do ISS retido do Simples segue a faixa do RBT12 e muda como a do Simples: o resumo por emissor do `main.py` também a mostra.
  - Célula opcional vazia (ou `-`) não passa pelo parser em `read_field`: continua `""`.
- Planilha de empresas (`Companies`, opcional, em `COMPANIES_PATH`): aba `Empresas` (`CompanySheet`, uma linha por `cnpj_emissor`) e, opcional, aba `Serviços` (`ServiceSheet`, uma linha por `cnpj_emissor` + `servico`, apelido livre comparado sem acento nem caixa). As duas são `KeyedSheet`. Só competência e valor (`PER_INVOICE_COLUMNS`) ficam sempre na nota.
  - Precedência **Notas → Serviço → Empresa**, célula a célula em `parse_row` (exceto tomador e obra, em bloco; ver acima): o primeiro nível com a célula preenchida vence (`Level`, `first_filled`). Assim os mesmos `parse_*`, a alíquota com `%` e as mensagens com linha e coluna valem para as três abas (erros fora de Notas trazem `<arquivo> (aba X): ` na frente).
  - `-` desliga o valor dos níveis de baixo, mas só vale nas colunas opcionais e dos blocos (`DASH_COLUMNS`). Em coluna obrigatória deixaria o campo vazio e continua erro, em qualquer aba.
  - Serviço da nota (coluna opcional `servico` em Notas, `choose_service`): informado e inexistente para o CNPJ é erro (lista os cadastrados); vazio com 1 serviço usa esse; vazio com 2 ou mais é erro; vazio sem serviços segue sem serviço; `-` = não usar serviço. Informado sem `COMPANIES_PATH` ou sem a aba Serviços é erro. Serviço de CNPJ sem linha em Empresas é aceito.
  - Qualquer coluna herdável (`LEVEL_COLUMNS`) pode ficar em Serviço ou Empresa, mesmo fora da divisão sugerida pelo modelo (ex.: `aliquota_simples` por serviço, porque no Simples ela depende do Anexo). Colunas fora disso (`razao_social`, `contato`…) são ignoradas.
  - Cabeçalho: sem a aba Serviços, Empresas exige `COMPANY_COLUMNS` como antes; com ela, só `cnpj_emissor`. Serviços exige `cnpj_emissor` e `servico`. As planilhas sem a aba Serviços se comportam como antes (exceto o tomador, que não vem mais de Empresas).
  - Com `COMPANIES_PATH`, as colunas herdáveis podem faltar no cabeçalho de Notas. Vazio em todos os níveis num campo obrigatório é erro que diz, por nível, se a coluna falta, se a célula também está vazia ou se o CNPJ não está em Empresas.
  - As chaves (CNPJ; CNPJ + serviço) são validadas em todas as linhas (repetição é erro). O resto da linha, inclusive linha oculta, só é conferido nas linhas usadas pelas notas, e a linha inteira, mesmo nos campos que a nota sobrescreve.
  - `Invoice.from_companies` marca as notas que herdaram algum campo e `Invoice.service_name` guarda o serviço usado, só para o resumo do `main.py` (que lista o serviço de cada nota por emissor).
- `build_templates.py`: `write_workbook` gera a planilha (uma ou mais abas: Notas; Empresas e Serviços) com colunas de texto e listas suspensas. As listas longas ou com vírgula (países, opções do comércio exterior) ficam numa aba oculta `Listas`, porque a lista escrita na validação tem limite de 255 caracteres. O modelo de notas traz uma linha de tomador no Brasil, uma de tomador no exterior e uma com ISS retido pelo tomador. As colunas de retenção ficam logo depois de `iss_retido` nas duas planilhas. O modelo de notas tem a coluna `servico` vazia (vale sozinho, sem a planilha de empresas). O modelo de empresas traz na aba Empresas `razao_social`, `contato` e `regime_tributario` (informativos, não lidos), o regime e as alíquotas; na aba Serviços, um serviço para cada nota de exemplo, com `razao_social` (informativa, repetida da aba Empresas, logo depois do `cnpj_emissor`), código, NBS, descrição, município, retenção, país, comércio exterior (menos o valor em moeda estrangeira), obra e tomador (vazio). Os dois modelos juntos dão erro de propósito: a empresa de exemplo tem 3 serviços e a coluna `servico` das notas está vazia. O script grava os modelos `solicitacoes/notas.exemplo.xlsx` e `solicitacoes/empresas.exemplo.xlsx`, versionados no Git.
- `certificates.py`: mapa CNPJ → certificado e conferência na inicialização.
  - `prepare_certificates` abre só os `.pfx` dos emissores da planilha, **antes de abrir o navegador**. Ele confere se o CNPJ de dentro do certificado bate com o mapa e se o certificado está na validade (com aviso a menos de 30 dias do vencimento). Todos os problemas aparecem juntos num `CertificateError`.
  - O CNPJ é lido do SubjectAltName (otherName OID `2.16.76.1.3.3`, padrão ICP-Brasil), com o CN `RAZAO SOCIAL:CNPJ` como segunda fonte.
  - A `cryptography` abre os `.pfx` legados (RC2/3DES) e os recriptografa em AES **só na memória**. O Playwright recebe bytes (`pfx`), não o caminho.
  - `read_certificate_map` devolve as entradas boas e os erros sem abortar. É o que o `check_certificates.py` usa para listar a situação de todos.
- `portal_session.py`: sessão interativa compartilhada pelo `record_session.py` e pelo `open_portal.py`. Fica fora do `main.py` (fluxo de emissão) e do `certificates.py` (sem Playwright). Importa `open_context` e `login` do `portal.py`, e `CERTS_MAP_PATH` do `config.py`.
  - `logged_in_session(cnpj)`: escolhe o certificado (`choose_cnpj`, menu pelo nome do `.pfx`) e confere com `prepare_certificates` antes de abrir o navegador. Depois abre o contexto, faz o login e entrega `(certificate, context, page)`.
  - `save_downloads(context, dest_dir)`: salva com `save_as` todo download da página e das abas novas do contexto, com o nome sugerido pelo portal. Nunca sobrescreve: acrescenta ` (2)`, ` (3)`… Feito para ser reaproveitado no download de XML em lote.
  - `wait_until_closed(context)`: espera, sem tempo limite, a pessoa fechar todas as abas.
- `emission_log.py`: registro das notas emitidas, para evitar duplicatas quando uma execução é interrompida ou a planilha roda de novo.
  - Fica em `DANFSE_DIR/registro-de-nfse-emitidas-<ambiente>.xlsx` (aba `Registro`), um arquivo por ambiente: o que saiu em homologação não bloqueia produção.
  - O `.xlsx` é reescrito a cada nota, em arquivo temporário seguido de troca atômica. O Excel trava o arquivo aberto: `ensure_writable` confere antes de abrir o navegador, e `record` espera a pessoa fechar o arquivo, porque a nota já saiu e não pode ficar sem registro.
  - Identidade da nota: emissor + competência + documento do tomador (sem pontuação) + código municipal + valor + obra (`CEP, número`; vazio sem obra) + tomador no exterior (`país | nome`, coluna `tomador_exterior`; vazio no Brasil), calculada com a nota já completada pela planilha de empresas. A descrição fica de fora de propósito, para que corrigir o texto depois não emita a nota de novo. Pelo mesmo motivo, a retenção do ISS (`iss_retido`, quem retém e alíquota) também fica de fora. Notas iguais repetidas na planilha consomem uma linha do registro cada.
  - Possível duplicata: `split_pending` também devolve as notas pendentes que batem com uma linha **não usada** do registro em tudo menos o código municipal (caso típico: o código mudou em Empresas e uma planilha antiga rodou de novo). O `main.py` para antes de abrir o navegador. Só as linhas que sobraram contam, para duas notas legítimas que só diferem no serviço não serem bloqueadas.
  - Cada nota é gravada **logo após** o `emit_step`, antes do captcha. Se o `emit_step` falha, a nota é gravada como `a confirmar`, porque o clique pode ter emitido mesmo sem a mensagem de sucesso. As duas situações são puladas nas próximas execuções; para emitir de novo, apague a linha do registro.
  - Com `EMIT_NFSE=false` as notas registradas também são puladas, mas nada é gravado.
  - As colunas `obra`, `tomador_exterior` e `chave_acesso` vieram depois (`LATER_COLUMNS`): registro antigo sem elas é lido com elas vazias e ganha o cabeçalho na próxima gravação.
  - `chave_acesso`: a chave da NFS-e, lida da tela de sucesso por `read_access_key` (no `main.py`) logo depois do `emit_step`. Fica fora da identidade da nota e pode ficar vazia (notas `a confirmar` e as registradas antes da coluna). Se a chave não é encontrada, a nota é registrada sem ela e o `main.py` para, antes do download, para alguém olhar a tela.
  - `documento_tomador` e `codigo_complementar_municipal` podem ficar vazios (tomador ou prestação no exterior), mas uma linha sem documento e sem `tomador_exterior` é erro.
- `danfse_pdf.py`: gera o DANFSe v2.0 a partir do XML da NFS-e, no leiaute da NT 008 v1.02 (a API de DANFSe foi suspensa), com o `reportlab`. Sem rede e sem Playwright.
  - `NfseData` lê o XML e devolve os campos já formatados, bloco a bloco (máscaras de CNPJ/CPF/CEP/telefone/NBS, datas, R$, `-` no campo vazio, descrições dos códigos do leiaute no lugar dos números). `Danfse` só desenha, nas posições do item 2.4.5 da NT (cm a partir do canto superior esquerdo), com Arial nos rótulos e Microsoft Sans Serif no conteúdo (de `C:\Windows\Fonts`; sem elas, Helvetica).
  - Regras da NT aplicadas: tarja "NFS-e SEM VALIDADE JURÍDICA" com `tpAmb` = 2; QR Code para `https://www.nfse.gov.br/ConsultaPublica/?tpc=1&chave=<chave>`, 10% maior que o mínimo da NT (1,67 cm, centrado na posição da NT), para ler melhor na tela e impresso; tomador, destinatário e intermediário ausentes viram uma frase só (o destinatário vira "O DESTINATÁRIO É O PRÓPRIO TOMADOR..." com `indDest` = 0); ISSQN sem `tribISSQN` vira "OPERAÇÃO NÃO SUJEITA AO ISSQN"; linhas opcionais da tributação municipal só com algum campo preenchido (`regEspTrib` = 0 conta como vazio, como no DANFSe oficial); linha de PIS/COFINS só com competência até 2026; informações complementares na ordem da NT, separadas por `|`, e a linha fixa dos Totais Aproximados (Lei 12.741). Página única: a descrição do serviço usa o espaço que sobra e é cortada com reticências.
  - Diferenças de propósito em relação ao DANFSe do portal: o código IBGE sai como na NT (`3144805`, não `31.44805`) e o NIF ausente do tomador no exterior sai `-` (o portal imprime o código do motivo).
  - `render_danfse(xml, watermark)` e `save_danfse(xml, pasta, nome, watermark)`: `watermark` é "CANCELADA" ou "SUBSTITUÍDA" (NT 008, item 2.5), desenhada antes do conteúdo, só com o contorno, em cinza, na diagonal, como no DANFSe do portal. Quem decide é quem chama, pela consulta de eventos (`nfse_api.fetch_watermark`), porque o XML da NFS-e não muda com o cancelamento. `save_danfse` nunca sobrescreve: se o PDF já existe (ex.: baixado do portal), devolve `None`.
  - `municipalities.py`: código IBGE → (nome, UF), gerado do Anexo A do Sistema Nacional NFS-e (TAB.MUN_IBGE). A UF vem dos 2 primeiros dígitos do código, porque a coluna do anexo está vazia em parte das linhas. `assets/nfse-logo.png`: o logo da NFS-e, extraído do DANFSe oficial.
- `danfse.py`: lê o texto do PDF com a `pypdf` e renomeia o DANFSe para `NFSe <número> - <prestador> x <tomador>.pdf`. Lê também o PDF gerado pelo `danfse_pdf.py`, que usa os mesmos rótulos.
  - `download_danfse` renomeia logo depois de salvar. Se a leitura falhar ou o nome já existir, o PDF fica com o nome da chave de acesso e o script só avisa. Nunca sobrescreve.
  - `rename_danfse.py` aplica o mesmo a todos os PDFs de `DANFSE_DIR`, para os baixados antes.
- `config.py`: carrega o `.env` e expõe o que não depende do ambiente: `DANFSE_DIR`, `CERTS_MAP_PATH`, `COMPANIES_PATH` e `EMIT_NFSE`. Não exige `AMBIENTE` na importação, por isso os scripts sem navegador (`check_certificates.py`, `rename_danfse.py`) importam só dele. `environment()` valida `AMBIENTE` só quando chamada e devolve `(ambiente, sufixo)`: é o que o `portal.py` e o `nfse_api.py` usam.
- `nfse_api.py`: XML da NFS-e pela API da SEFIN Nacional (`GET {NFSE_API_URL_*}/nfse/{chave}`), com mTLS e o mesmo certificado A1 do login. Sem Playwright, para o `download_xml.py` não abrir navegador. Só leitura.
  - `ssl_context(certificate)`: reaproveita o `Certificate` do `certificates.py` (`pfx` + `passphrase`). O `ssl` só lê a chave de arquivo, então ela vai para um PEM temporário cifrado com uma senha aleatória e apagado logo depois do `load_cert_chain`. As CAs vêm do `certifi` (ver Particularidades).
  - `fetch_nfse_xml(context, certificate, chave)`: recusa, antes do pedido, chave fora de `[0-9A-Z]{50}` ou de outro emissor (o CNPJ fica nas posições 10 a 23 da chave). Decodifica `nfseXmlGZipB64` (Base64 + gzip; campos do JSON lidos sem caixa) e confere se o Id do XML (`NFS<chave>`) é a chave pedida. Erros viram `NfseApiError` com o código e a descrição da API (ex.: `E2401 Chave de acesso não encontrada`). No `E2406` de chave com letras, `letter_key_hint` manda conferir a URL da API no `.env` (ver Particularidades).
  - `fetch_watermark(context, certificate, chave)`: consulta `GET /nfse/{chave}/eventos/{tipo}/1` para 101101 (cancelamento → "CANCELADA") e 105102 (cancelamento por substituição, registrado na nota substituída → "SUBSTITUÍDA"). 200 = a nota tem o evento; 404 = não tem; outro status é `NfseApiError`. Verificado na produção em 12/2026: uma nota cancelada (101101 → 200, com `xMotivo`) e uma substituída (105102 → 200, com `chSubstituta`, a chave da nota que a substituiu; 101101 → 404). Nas duas, o DANFSe gerado bateu com o do portal.
  - `save_nfse_xml`: grava em `DANFSE_DIR/xml/<ambiente>/NFSe <número> - <prestador> x <tomador>.xml` (do próprio XML, com o `clean_filename` do `danfse.py`). Nunca sobrescreve: mesmo conteúdo é aceito como já salvo; nome ocupado por outro conteúdo vira `NFSe <chave>.xml`. `saved_access_keys` lê as chaves dos XMLs já salvos pelo conteúdo, não pelo nome.
- `download_xml.py`: lê o registro do ambiente (`EmissionLog.rows()`), escolhe o certificado pelo CNPJ da chave, confere-os com `prepare_certificates` e baixa só as chaves sem XML salvo. As linhas sem chave (`a confirmar` ou anteriores à coluna) são listadas para conferência no portal, sem contar como falha. Com `--pdf`, gera o DANFSe de cada XML de `DANFSE_DIR/xml/<ambiente>/` que ainda não tem PDF de mesmo nome em `DANFSE_DIR`. Com `--chave` (não combina com `--cnpj`/`--limit`), ignora o registro: confere o formato antes de qualquer pedido, baixa só as chaves informadas e, com `--pdf`, gera só o DANFSe delas (avisando quando o PDF já existe). Antes de gerar cada PDF, consulta os eventos da nota (`fetch_watermark`) para a marca d'água; se a consulta falha, não gera, porque um PDF sem "CANCELADA" de uma nota cancelada é pior que nenhum. O PDF já existente não é refeito: para refazer, apague-o.
- `analyze_xml.py`: planilha de análise dos XMLs baixados do portal (uma pasta por empresa), para mapear a aba Serviços. Sem rede e sem certificado. Só o `build_cards.py` o importa (`scan`, `build_services`, `compare_service`, `Registry`): mudanças nessas funções valem para os dois. `build_services` guarda as notas de cada grupo em `_notas`, que o `write_sheet` não escreve.
  - O tipo de cada arquivo vem da raiz do XML (`NFSe` ou `evento`), não da pasta. Os campos são lidos por nome de tag com o `Node` do `danfse_pdf.py`, porque a ordem muda entre os leiautes 1.01 e 1.02. O leiaute é o `versao` da raiz `<NFSe>`.
  - O acervo traz, por empresa, as subpastas `Emitidas`, `Recebidas` e `Outros`. O CNPJ da empresa da pasta é o prestador mais comum de `Emitidas` (`company_cnpjs`), e cada nota vira `emitida` (prestador = empresa), `recebida` (tomador = empresa) ou `outra` (ex.: intermediária) na coluna `direcao`. Só as emitidas entram em serviços, tomadores e empresas. Nota numa subpasta que não bate com a direção vai para Problemas.
  - A situação vem dos eventos (101101 → `cancelada`, 105102 → `substituída`), ligados pela `chNFSe`. Só as notas ativas viram serviço e tomador. Os cStat 100, 101 (substituição), 102 (decisão judicial), 103 (avulsa) e 107 (MEI) são válidos (`NFSE_STATUSES`).
  - `Servicos_candidatos` agrupa por `SERVICE_KEY_FIELDS`: só os campos fiscais da aba Serviços (código, código municipal, NBS, município, retenção, país e comércio exterior). Descrição e obra ficam fora, porque no acervo real (12/2026) mudam a cada nota e separavam o mesmo código em dezenas de grupos. A descrição sugerida é a mais frequente (comparada por `normalize_description`: sem acento, números, datas e meses viram `#`), com as 3 mais frequentes em `descricoes_frequentes`; a obra só vai para o serviço quando é a mesma em todas as notas (`qtd_obras`). Notas antigas sem NBS formam um grupo à parte do mesmo código com NBS: a junção fica para a análise. Os textos saem no formato que os parsers do `invoices.py` aceitam.
  - Comércio exterior: o código do XML é convertido para o texto das listas do `invoices.py` (`option_text`, sem zeros à esquerda); sem correspondência, sai o código com `(?)`. Conferido no acervo real. A moeda é número ISO 4217 ou código do Banco Central (`CENTRAL_BANK_CURRENCIES`, ex.: `220` = USD, visto também no leiaute 1.01); código BC desconhecido sai com `(código BC?)`.
  - Regime tributário (aba Empresas e Notas): do `prest/regTrib` das notas emitidas. `opSimpNac` vira `regime_tributario` (`TAX_REGIMES`: 1 `Lucro Presumido ou Real`, porque o XML não separa os dois; 2 `MEI`; 3 `Simples Nacional`), `regApTribSN` fica como código em `regime_simples` (o da planilha do RPA) e por extenso em `regime_apuracao_sn`, e `regEspTrib` em `regime_especial` (0 = `Nenhum`). `atendida_pelo_rpa` é Sim só para `RPA_TAX_REGIMES` (hoje só o Simples Nacional). `regimes_no_periodo` mostra as mudanças na ordem das competências (ex.: saiu do Simples).
  - Ajuda para preencher o `empresas.xlsx`:
    - `validate_service` passa cada candidato pelos `PARSERS` do `invoices.py` (coluna `validacao`).
    - Cabeçalho da planilha de empresas: sem a aba Empresas ou sem as colunas-chave (`REGISTRY_KEY_COLUMNS`: `cnpj_emissor`; e `servico` em Serviços) o script para, porque tudo sairia "empresa nova". Sem as colunas comparadas (`REGISTRY_EXPECTED_COLUMNS`) ou com colunas que o RPA não lê (fora de `LEVEL_COLUMNS` e das informativas), avisa no terminal e na aba Problemas (`check_header`).
    - `Registry` lê a planilha de empresas atual **sem** a validação do `invoices.py` (uma linha com erro não pode impedir a comparação) e completa cada serviço com a empresa, célula a célula. Planilha sem a aba Serviços vira um serviço `(aba Empresas)`. `comparable` normaliza os dois lados com os mesmos parsers (`170601` = `17.06.01`, Brasil = vazio no país). O serviço cadastrado é achado pelo código municipal (ou nacional) e pelo país: o mesmo código prestado em outro país é `serviço novo`. NBS vazio no candidato não é diferença (notas antigas). `iss_retido_por` vazio no cadastro vale Tomador, como no `invoices.py`.
    - `certificate_status` abre os `.pfx` do mapa (como o `check_certificates.py`) para CNPJ e validade.
    - `advise_services` preenche `sugestao_juntar` e `descricao_onde`; `tomador_fixo` vem do `build_services`. `rate_warning` avisa quando a última nota é de antes do mês passado.
    - Em `Empresas`, as primeiras colunas são `COMPANY_TEMPLATE_COLUMNS`, na ordem do modelo, para copiar direto.
  - A planilha (`analise-servicos*.xlsx`) tem dados de clientes e está no `.gitignore`.
- `build_cards.py`: fichas de serviço por cliente (`<cnpj> - <apelido>.md`), para o analista e o futuro agente de e-mail. Sem rede e sem certificado. O agente identifica o CNPJ do remetente fora da ficha (MCP do Acessórias).
  - Ciclo de vida: a ficha é criada **uma vez** a partir do acervo; depois é mantida por pessoas (ou pelo agente, a pedido delas). O script **nunca reescreve uma ficha existente**. A ficha é achada pelo CNPJ no começo do nome, e duas do mesmo CNPJ bloqueiam as duas.
  - `--atualizar-historico` troca só o trecho entre `<!-- historico:inicio` e `<!-- historico:fim -->` e acrescenta uma linha em "Histórico de alterações"; `CardText` preserva o BOM e o CRLF do Bloco de Notas. Sem os marcadores, só avisa.
  - O serviço de cada nota vem do `compare_service` (`servico_cadastrado`) sobre os grupos do `build_services`. O `Registry` traz também a `descricao_do_servico` do cadastro, para a tabela de serviços.
  - Dados pessoais (`has_cnpj`): só o tomador com CNPJ aparece pelo nome; pessoa física, não informado e exterior (pode ser pessoa física) só como contagem, o exterior por país. Descrições só de notas para CNPJ, só repetidas (`normalize_description`) e com os números mascarados (`NUMBER_PATTERN`), porque o agrupamento ignora números e o original da última nota podia mostrar um CPF ou prontuário.
  - Robustez: `find_cards` aceita CNPJ (14) ou CPF (11) do emissor no começo do nome; a criação nunca grava sobre um arquivo existente; ficha fora de UTF-8 vira aviso (`read_card`) e não é lida nem alterada.
  - `check_manual_names` confere os nomes em negrito de "Qual serviço usar" com a coluna `servico` (`normalize_text`) e só avisa.
  - Aprovação (#16): `status: rascunho | aprovada`, `aprovada_por` e `aprovada_em` (AAAA-MM-DD) no frontmatter. A ficha nova nasce `rascunho`; sem `status` (criada antes do campo), vale `rascunho`. Quem aprova é uma pessoa, editando o topo da ficha: o script nunca muda o status, nem no `--atualizar-historico`. `review_card` aponta status desconhecido, aprovada sem `aprovada_por`/`aprovada_em` válida, seções com "(a preencher)" fora do retrato do histórico e nomes de serviço que não existem; `--pendentes` (`list_pending`) lista o que não está aprovado sem pendência. O frontmatter é lido por `frontmatter`, só `chave: valor`, sem biblioteca de YAML.
- `build_errors.py`: base de erros (`E0372.md`), para o analista e o futuro agente. Sem rede e sem certificado. Mesmo ciclo de vida das fichas, e reaproveita do `build_cards.py` o `CardText`, o `review_card` e os status.
  - **Nunca reescreve um arquivo existente.** O arquivo é achado pelo código no começo do nome, e dois do mesmo código bloqueiam os dois. O trecho entre `<!-- anexo:inicio` e `<!-- anexo:fim -->` é a cópia da regra: a comparação com um Anexo novo só avisa (mensagem ou regra nova, código retirado), sem contar quebras de linha. A versão do Anexo fica no frontmatter, fora do trecho, para uma versão que não muda a regra não virar aviso.
  - O Anexo é o mais novo do `fontes.json` (`latest_annex`), conferido pelo SHA-256. As abas são achadas pelo começo do nome e as colunas pelo cabeçalho, porque os dois mudam entre as versões; o que não é achado para o script.
  - O Anexo é aberto duas vezes: `read_only=True` traz o valor escondido embaixo de uma célula mesclada, que o modo comum descarta (na v1.02, o `E0954` está embaixo do `E0949`); o modo comum traz as mesclas (caminho e campo do XML valem para as linhas de baixo) e as colunas ocultas (na v1.02, K a M são as antigas).
  - `conferida_na_emissao`: a coluna V/X das regras conferidas na DPS do emitente prestador, o caso do RPA. `não informado` quando o Anexo não diz (como na aba de recepção).
  - Um código pode ter mais de uma regra (`E0653`). Código fora do Anexo I (ex.: `E2401`, da consulta pela API) pode ter um arquivo escrito à mão, que o script não confere.
- `check_gov_docs.py`: confere a documentação oficial no gov.br. Só `urllib` + `certifi`: sem certificado, sem `.env` e sem `AMBIENTE`.
  - `docs/gov-docs/`: os documentos oficiais sem alteração (CC BY-ND 3.0), com `fontes.json` (manifesto: URL, página, data em que foi visto e baixado, SHA-256), `SHA256SUMS` e `LEIAME.md`. Os três índices são **gerados** pelo `--baixar`: não edite à mão. O `.gitattributes` desliga a conversão de fim de linha na pasta, porque com CRLF o `sha256sum -c` falha.
  - Acompanhados (`TRACKED`): Anexo I, Anexo A, Anexo B, NT 008 e esquemas XSD a partir da 1.02. Só eles são baixados e contam para o código 1; os outros só são listados. Para acompanhar mais um, acrescente em `TRACKED`.
  - Versão nova entra como arquivo novo, sem apagar a anterior, porque a produção aceita os leiautes 1.01 e 1.02 ao mesmo tempo. Documento nunca é sobrescrito: mesmo nome com outro conteúdo (na pasta ou no gov.br) é problema, com código 1. A troca no gov.br sem mudar o nome só é vista quando o arquivo é baixado de novo: a conferência compara links, não conteúdo.
  - O conteúdo da página vem num JSON com `/` e aspas escapados. O texto traz os links em `href`; a listagem da pasta, em `"@id"`, inclusive arquivos já substituídos. `no_texto` separa os dois, e só o que está no texto é baixado.
  - O link da página abre um visualizador em HTML com status 200: o arquivo vem de `<link>/@@download/file`. Por isso `download` confere os primeiros bytes (`SIGNATURES`).
  - Página sem nenhum documento, ou sem um dos acompanhados, é erro e não "nada novo": o portal muda o padrão dos nomes.
- `currencies.py`: sigla ISO 4217 → (número ISO 4217, nome no portal). Ver "Comércio exterior" em Particularidades do portal.
- `portal.py`: o que depende do ambiente. Valida `AMBIENTE` na importação com `config.environment()` (valor inválido aborta), lê `CERT_ORIGIN_*` e tem `open_context` e `login`. É importado pelo `main.py`, pelo `portal_session.py` e pelo `check_emissions.py`. Os helpers de preenchimento continuam no `main.py`, que é quem os usa. Nenhum script importa o `main.py`.
- `main.py`: todo o fluxo no navegador.
  - As notas são agrupadas por `issuer_cnpj` na ordem da primeira aparição. Cada emissor ganha um contexto novo (`open_context`) e um login próprio, porque o Playwright só aceita um certificado por origem em cada contexto. O `origin` precisa ser **só esquema + host** (`CERT_ORIGIN_*`), sem caminho.
  - Para cada nota, `fill_invoice`: `fill_people_step` (com `fill_foreign_taker` no exterior) → `fill_service_step` (com `fill_foreign_trade` e `fill_work_site` no fim) → `fill_values_step` (com `fill_iss_withholding` na retenção). Depois, `emit_invoice`.
  - `main()` é o roteiro: carrega as planilhas → `skip_registered` (pula as notas do registro e para nas possíveis duplicatas) → `prepare_certificates` → `print_issuer_summary` → laço por emissor e por nota.
  - `emit_invoice` concentra a ordem que impede nota duplicada ou sem registro: `emit_step` (na falha, grava `a confirmar` e para) → `read_access_key` → `record` como `emitida` (sem a chave, para) → `download_xml` (XML pela API; uma falha só avisa, porque a nota já está no registro e o `download_xml.py` repõe) → `generate_danfse` (PDF gerado do XML; também só avisa; sem marca d'água, porque a nota acabou de sair). Com `DANFSE_PORTAL=true`, o último passo volta a ser o `download_danfse` pelo portal, com captcha. Mantenha essa ordem ao acrescentar passos depois da emissão. A conexão com a API (`open_api`) é aberta uma vez por emissor, só com `EMIT_NFSE=true`; se falhar, a emissão segue sem o XML.
  - `fill_invoice` para na tela de revisão, sem pausa e sem emitir. É o ponto de entrada para testes de integração; a espera do modo de conferência fica no `main()`.
  - Helpers por tipo de componente do portal:
    - `select_chosen` / `select_chosen_by_text` para Chosen.js: setam o `<select>` escondido via jQuery e disparam `change`.
    - `select_chosen_option`: como `select_chosen`, mas espera a opção existir e falha listando as opções. O jQuery aceita um `value` inexistente sem erro. A espera também cobre a troca de etapa, porque o "Avançar" não espera a página nova.
    - `search_select2` / `select_select2` / `select_city` para select2 com busca no servidor: esperam a resposta `_type=query`.
    - `check_radio`: os radios repetem o id, então o clique é no `<label>`.

### Configuração (`.env`, ver `.env.example`)

O `.env` é carregado pelo `config.py`. `AMBIENTE` é validado pelo `config.environment()`; `CERT_ORIGIN_*` é lido pelo `portal.py`; `NFSE_API_URL_*`, pelo `nfse_api.py`; `DPS_PEOPLE_URL_*` e `INVOICES_PATH`, pelo `main.py`; `PORTAL_*`, pelo `check_emissions.py`.

- `AMBIENTE=homologacao|producao` escolhe o sufixo das variáveis (`CERT_ORIGIN_HOMOLOGACAO`, `DPS_PEOPLE_URL_PRODUCAO` etc.). Um valor inválido aborta o script.
- `NFSE_API_URL_HOMOLOGACAO` / `NFSE_API_URL_PRODUCAO`: URL base da API da SEFIN Nacional (`https://sefin.producaorestrita.nfse.gov.br/SefinNacional` e `https://sefin.nfse.gov.br/v2`). Os caminhos diferem de propósito: a homologação não tem `/v2` (ver Particularidades). Sem ela, o `main.py` emite sem baixar o XML e o `download_xml.py` para com erro.
- `CERTS_MAP_PATH` (padrão `./certificados/certificados.json`): o mapa `{"<cnpj>": {"pfx": "...", "passphrase": "..."}}`, com o `pfx` relativo à pasta do JSON. O formato está em `certificados/certificados.exemplo.json`, o único arquivo dessa pasta que vai para o Git.
- `INVOICES_PATH`: a planilha `.xlsx` de entrada (em `solicitacoes/`; só `*.exemplo.xlsx` vai para o Git). Outra extensão aborta na leitura.
- `COMPANIES_PATH` (opcional): a planilha de empresas (abas Empresas e, opcional, Serviços), normalmente `solicitacoes/empresas.xlsx`. Sem ela, o comportamento é o de antes. A alíquota do Simples pode ficar em Empresas, mas muda todo mês (RBT12): o resumo por emissor mostra a alíquota usada para ser conferida.
- `EMIT_NFSE`:
  - `false` (padrão), modo de conferência: preenche tudo, para na tela de revisão e espera um Enter no terminal para seguir para a próxima nota. O Inspector não abre: gravar fluxos é papel do `record_session.py`.
  - `true`: **emite de verdade** (definitivo), baixa o XML e gera o DANFSe em `DANFSE_DIR` (`notas-emitidas/`).
- `DANFSE_PORTAL` (opcional, padrão `false`): com `true`, o DANFSe é baixado do portal, com o hCaptcha resolvido por uma pessoa, em vez de gerado do XML. Serve de alternativa até o PDF local ser aprovado na produção.

## Particularidades do portal (não óbvias pelo código)

- **Versão 1.8.0.0 do portal (homologação desde 12/2026; na produção, ao menos a seção de comércio exterior desde 09/12/2026).** O script detecta cada diferença pela tela, não pelo `AMBIENTE`, para continuar funcionando quando a produção for atualizada:
  - "Você irá emitir esta NFS-e como?" (`TipoEmitente`) vem sem resposta, e o resto da etapa Pessoas fica desabilitado até a resposta. `fill_people_step` marca "Prestador" (1) quando nada está marcado.
  - Os dados do emitente (`RecuperarInfoEstabelecimento`) só carregam depois dessa resposta. Avançar antes devolve "Não foi possível recuperar informações do contribuinte", por isso o script espera `#Prestador_Inscricao` ficar preenchido (nos dois ambientes). `wait_for_load_state("networkidle")` não serve: retorna na hora, porque a página já passou por esse estado ao carregar.
  - Com o tomador no Brasil, o radio "Brasil" é marcado se não vier marcado.
  - A Moeda do comércio exterior virou lista Chosen cujo `value` é o **código do Banco Central** (dólar = `220`; `840` é a rupia de Maurício). `fill_currency` escolhe a opção pela sigla no começo do texto (`USD - DOLAR DOS EUA`); com o campo de texto da versão anterior, digita o número ISO.
  - O campo do valor em moeda estrangeira (`#ComercioExterior_ValorServicoMoedaEstrangeira`) saiu; o script preenche "Valor Total da Fatura de Serviços" (`#ComercioExterior_ValorTotalFatura`) quando o antigo não existe. Confirmado no XML (12/2026): no layout 1.02 da 1.8.0.0, `<vFatura>` ocupa o lugar de `<vServMoeda>` (layout 1.01), com o mesmo valor, e `<tpMoeda>` traz o código do Banco Central (`220`) no lugar do ISO (`840`). A seção também ganhou número da fatura, DU-E/DUIMP e número do contrato, não preenchidos.
  - A etapa Pessoas ganhou "Compras governamentais" e "Destinatário do serviço" (IBS/CBS), desabilitadas com IBS/CBS = Não; a etapa Serviço ganhou situação/classificação tributária e indicador da operação (IBS/CBS), também desabilitados.
- **A ordem dos campos difere entre os ambientes.** Na produção, a pergunta "Preencher informações IBS/CBS?" vem antes da data de competência; na homologação, depois. `fill_people_step` detecta qual aparece primeiro. Não simplifique essa lógica.
- **XML pela API (verificado na homologação em 12/2026).** `GET /nfse/{chave}` com o certificado do emissor devolve 200 com `{tipoAmbiente, versaoAplicativo, dataHoraProcessamento, chaveAcesso, nfseXmlGZipB64}`. Aceita a chave com letras da versão 1.8.0.0. Chave inexistente: 404 com `E2401`. **Na produção, use a API v2** (`https://sefin.nfse.gov.br/v2`, `SefinNacional_1.8.0`, no ar desde 08/12/2026 com a NT 009): ela aceita a chave com letras e também a só de dígitos, e devolve as notas do leiaute 1.01 idênticas byte a byte às da v1, com os mesmos eventos (verificado em 16/12/2026). A v1 (`/SefinNacional`, `SefinNacional_1.6.0`) recusa a chave com letras (400, `E2406 A chave de acesso consultada deve conter 50 números`) e, na consulta de eventos dela, responde 404, que o script lê como "sem cancelamento". Na homologação é o contrário: `/SefinNacional` já é a 1.8.0 e `/v2` não existe (404 em HTML). Os swaggers estão em `docs/swagger/`; o da v2 ainda diz "50 números", mas não é o que ela faz. A v2 também acha o cancelamento de nota com letras na chave (verificado na produção: o DANFSe saiu com "CANCELADA"). Na POC `nfse-poc`, o XML da API foi idêntico byte a byte ao baixado no portal.
- **O Python no Windows não confia no servidor da SEFIN** (`CERTIFICATE_VERIFY_FAILED`): a cadeia termina na GlobalSign Root R46, que não está no repositório do Windows lido pelo `ssl`. Por isso o `nfse_api.py` usa o pacote de CAs do `certifi`. Não troque por `verify=False`.
- **O XML da NFS-e não diz se a nota foi cancelada ou substituída.** Essas situações são eventos à parte (101101, 105102), consultados por `GET /nfse/{chave}/eventos/{tipo}/{sequência}`. O `GET /nfse/{chave}/eventos`, sem tipo, responde 405.
- **A API de DANFSe (PDF) foi suspensa em 03/08/2026** (NT 008 v1.02): o DANFSe passa a ser gerado pelo software do emitente a partir do XML. Pela API só sai o XML.
- **O download do DANFSe pelo portal (só com `DANFSE_PORTAL=true`) exige hCaptcha resolvido por uma pessoa.** O script espera até 5 min (`CAPTCHA_TIMEOUT_MS`). Os cliques no captcha nunca devem ser automatizados. O PDF precisa de `download.save_as()`, porque a pasta temporária do Playwright é apagada quando o navegador fecha.
- **Os campos numéricos têm máscara de 2 casas.** Com mais casas os dígitos se deslocam (`0,879` vira `8,79`), por isso `parse_two_decimals` recusa esses valores.
- **A busca de município não aceita "/".** Digita-se só a cidade, e o resultado é comparado com `Cidade/UF` normalizado (sem acento nem caixa, hífen e apóstrofo tratados como espaço).
- Com tomador no Brasil, o nome é somente leitura: o portal o preenche após a busca do CPF/CNPJ. Por isso `nome_tomador` só é lida com tomador no exterior (em planilha antiga, com Brasil, é ignorada).
- **Tomador no exterior**: radio `Tomador.LocalDomicilio` (1 Brasil, 2 Exterior, 0 Não informado). O radio `Tomador.NIFInformado` e o motivo só são habilitados depois da resposta anterior. O endereço fica em `#Tomador_EnderecoExterior_*`, e o país é Chosen com o código ISO alfa-2 como `value`.
- **Local da prestação no exterior**: `LocalPrestacao_CodigoPaisPrestacao` (Chosen, vem em Brasil). Outro país desativa o município, e o código complementar municipal não carrega (a nota sai com o sufixo `.000`).
- **Comércio exterior** (`#pnlComercioExterior`): o portal exige a seção quando o tomador, o intermediário ou o local da prestação está no exterior. Ela **só aparece depois da resposta à pergunta de imunidade/exportação**, por isso `fill_foreign_trade` vem depois dela. Desde a 1.8.0.0 o valor ("Valor Total da Fatura de Serviços") não tem `*`: a nota passa até a revisão sem ele (verificado na produção em 12/2026, com moeda `BRL - REAL BRASIL`). A moeda é preenchida por `fill_currency`, conforme o formato do campo (ver a versão 1.8.0.0 abaixo).
- O código complementar municipal só carrega depois do código de tributação nacional.
- **Informações para Obra** (`#pnlObraInformada`) só aparece com códigos de tributação de obra (item 07 e alguns de 14 e 99). Obra na planilha com um código que não libera a seção é erro antes de avançar (o Ambiente Nacional rejeitaria, E0372). Sem obra na planilha a seção não é tocada. O script marca "Endereço no Brasil", digita o CEP e sai do campo: o portal preenche município, bairro e logradouro. `obra_bairro`/`obra_logradouro` sobrescrevem o CEP ou completam um CEP genérico de cidade (sem eles, CEP genérico é erro).
- **Retenção do ISSQN** (etapa Valores), nesta ordem:
  1. `ISSQN.HaRetencao` = `1`;
  2. o radio `ISSQN.TipoRetencao` (2 Tomador, 3 Intermediário), que só aparece depois do Sim;
  3. `#ISSQN_AliquotaInformada` (máscara de 2 casas) e Tab.

  Na revisão aparecem "Tipo de Retenção", "Alíquota aplicada" e "ISSQN (Retido)". No XML ficam `tpRetISSQN` e `pAliq`.
- O radio "Informar alíquota do Simples Nacional" (`ValorTributos.TipoValorTributos` = 4) fica em `#pnlOpcaoParaEPP`, painel exibido só a optante do Simples (ME/EPP), com e sem retenção. O `#ValorTributos_AliquotaSN` vira o `pTotTribSN` do XML.
- **Chave de acesso**: a tela de sucesso da emissão ("A NFS-e foi gerada com sucesso") mostra a chave de 50 caracteres antes do download do DANFSe, depois do rótulo "Chave de Acesso:" e nos links "Baixar XML"/"Baixar DANFSe" (`/Notas/Download/DANFSe/<chave>`). Antes da versão 1.8.0.0 ela tinha só dígitos; com ela (homologação e, desde 12/2026, produção) termina com letras maiúsculas (ex.: `...0000CGBU7`). `read_access_key` aceita a chave com letras só depois do rótulo ou num desses links e, por último, 50 dígitos em qualquer lugar da página, sem depender do id do elemento. Sem a chave, salva a tela (PNG e HTML) em `DANFSE_DIR` como `tela-sucesso-sem-chave-<data>` para diagnóstico. O download continua igual na 1.8.0.0: o link abre a janela "Validação de usuário" com o hCaptcha e o botão "Confirmar".
- O código NBS é buscado no portal sem os pontos (`1.2301.22.00` vira `123012200`). `parse_nbs_code` aceita as duas formas na planilha e devolve só os dígitos. Quando a célula está vazia, o campo não é preenchido. O NBS fica fora da identidade da nota no registro, como a descrição.

### Ainda não suportado (o script levanta `NotImplementedError` de propósito)

- `info_ibs_cbs = Sim`: o portal abre campos extras não mapeados.
- ISS retido pelo intermediário (`iss_retido_por = Intermediário`): exige o intermediário na etapa Pessoas, que não está mapeado.
- Obra por Código de obra (CNO), CIB ou Endereço no exterior: só "Endereço no Brasil" tem colunas.
- Tomador no exterior **com NIF** e "Tomador/Adquirente não informado" (`localizacao_tomador = Não informado` é lido, mas o preenchimento levanta `NotImplementedError`).
- Imunidade/exportação está fixa em "Não", e PIS/COFINS em "00 - Nenhum" / "Não retidos".
- Dedução/redução da base do ISSQN está fixa em "Não". Com Simples Nacional a pergunta costuma vir travada e já respondida, mas para alguns serviços (ex.: 17.06.01 na produção) ela vem habilitada e sem resposta, e o "Avançar" não sai da etapa. Por isso `fill_values_step` responde quando o radio está habilitado e sem resposta. Na homologação (11/2026), a pergunta se chama `ISSQN.HaAjusteValorBC` (painel `#AjusteBC`), e não `ISSQN.HaDeducaoReducao`, e vem habilitada e sem resposta. O script trata os dois nomes.

Para suportar um caso novo, o usuário grava o preenchimento com o Playwright Inspector/codegen e cola a gravação. A tarefa é traduzir para os helpers existentes, descartando cliques que só conferem texto na tela e qualquer interação com o hCaptcha.

## Como adicionar uma coluna da planilha

Cada lugar abaixo é uma decisão sobre a coluna. Confira todos:

1. `invoices.py`:
   - o grupo: `COLUMNS` (obrigatória no cabeçalho) ou uma tupla de bloco (`WORK_SITE_COLUMNS`, `FOREIGN_TAKER_COLUMNS`, `FOREIGN_TRADE_COLUMNS`, `ISS_WITHHOLDING_COLUMNS`…), opcional no cabeçalho;
   - opcional no cabeçalho de Empresas/Serviços: `COMPANY_OPTIONAL_COLUMNS`;
   - herança célula a célula (`CELL_INHERITED_OPTIONAL_COLUMNS`) ou em bloco (lida com `block_origins` no `parse_row`);
   - se `-` vale: `DASH_COLUMNS` (opcional ou de bloco) ou `REQUIRED_DASH_COLUMNS` (obrigatória);
   - o parser em `PARSERS` (texto livre não precisa) ou em `column_parser`, quando depende do formato da célula (%);
   - a leitura no `parse_row` e o campo no `Invoice` (ou no dataclass do bloco).
2. `build_templates.py`: a posição (`FIRST_COLUMNS`, `with_iss_columns`, `COMPANY_TEMPLATE_COLUMNS`, `SERVICE_TEMPLATE_COLUMNS`), `NUMBER_FORMATS` (o padrão é Texto), `COLUMN_WIDTHS`, `DROPDOWNS` ou `LONG_DROPDOWNS` e as linhas de exemplo. Depois, rode `build_templates.py` e versione os dois modelos.
3. `main.py`: o preenchimento na etapa (`fill_*`), com o helper do tipo de componente.
4. `analyze_xml.py` (análise dos XMLs para mapear a aba Serviços): colunas dentro de um bloco já existente (`FOREIGN_TRADE_COLUMNS`, `WORK_SITE_COLUMNS`, `ISS_WITHHOLDING_COLUMNS`) entram sozinhas em `SERVICE_COLUMNS`, mas o valor precisa ser lido do XML no `read_note`. Coluna nova fora deles: acrescente em `SERVICE_COLUMNS` ou `COMPANY_TEMPLATE_COLUMNS` (cópias das listas do `build_templates.py`, na mesma ordem), no `read_note` e, se identifica o serviço, em `COMPARED_FIELDS`. Coluna renomeada: confira `REGISTRY_KEY_COLUMNS` e `REGISTRY_EXPECTED_COLUMNS`.
5. `emission_log.py`: só se a coluna fizer parte da identidade da nota. Coluna nova no registro vai em `COLUMNS`, `LATER_COLUMNS` e, se puder ficar vazia, `OPTIONAL_COLUMNS`.
6. `tests/`: o parser novo em `test_invoices_parsers.py`; a herança, se for diferente das outras colunas, em `test_invoices_empresas.py`; se a coluna entrou na identidade da nota, `test_emission_log.py`. Se o `read_note` do `analyze_xml.py` passou a ler a coluna, um caso em `test_analyze_xml.py` (o gerador `archive_note` do `tests/helpers.py` pode precisar do campo novo no XML). Se o modelo de notas mudou, confira `test_example_spreadsheet_has_the_three_cases` e `test_build_templates.py`.
7. Este arquivo: a regra da coluna em `invoices.py` e, se houver, a particularidade do portal.

## Certificados A1

Muitos `.pfx` brasileiros usam criptografia legada que o OpenSSL 3/Playwright recusa ("Unsupported TLS certificate"). **Não é mais preciso converter**: `certificates.py` recriptografa em AES na memória, e o mapa pode apontar direto para o `.pfx` original. As cópias `-aes` antigas continuam funcionando.

Para conferir um certificado na mão, use o `openssl`. Ele não está no PATH do PowerShell: vem com o Git para Windows em `C:\Program Files\Git\ucrt64\bin\openssl.exe` (OpenSSL 3.5) e só está no PATH dentro do Git Bash, que é o shell da ferramenta Bash do Claude Code.

```powershell
$openssl = "C:\Program Files\Git\ucrt64\bin\openssl.exe"
& $openssl pkcs12 -legacy -in X.pfx -nokeys -passin pass:SENHA | & $openssl x509 -noout -subject -enddate
```

Os arquivos em `certificados/` seguem o padrão `<CNPJ>-<Razao-Social>.pfx`.

`certificados/` (exceto `certificados.exemplo.json`), `.env`, `solicitacoes/*` (exceto exemplos) e `notas-emitidas/` estão no `.gitignore` e nunca devem ser commitados.

## Testes e CI

- `tests/` (pytest; guia em [`docs/testes.md`](docs/testes.md)): parsers, leitura da planilha e herança da planilha de empresas (`invoices.py`), modelos versionados em dia com o `build_templates.py`, registro de emitidas (`emission_log.py`), certificados (`certificates.py`), API da SEFIN (`nfse_api.py`), DANFSe (`danfse_pdf.py` e `danfse.py`), `config.environment()`, análise do acervo (`analyze_xml.py`), fichas (`build_cards.py`), base de erros (`build_errors.py`), documentação oficial (`check_gov_docs.py`) e a ordem de emissão e registro (`emit_invoice`, no `main.py`). Nenhum teste abre navegador: do `main.py` só o `emit_invoice` é testado, com as etapas do portal e da API simuladas; o preenchimento, o `portal.py` e o `check_emissions.py` ficam de fora.
- Sem rede, sem certificado real e sem o `.env` da máquina: o `conftest.py` fixa `AMBIENTE=homologacao`, `EMIT_NFSE=false`, uma `DANFSE_DIR` temporária e endereços fictícios do portal (`CERT_ORIGIN_*` e `DPS_PEOPLE_URL_*`, lidos na importação do `portal.py` e do `main.py`; domínio `.invalid`) **antes** de importar o projeto (o `load_dotenv` não sobrescreve o que já está no ambiente). Quem grava arquivo usa o `tmp_path` do pytest. Dados e funções de apoio que os testes importam ficam em `tests/helpers.py`, não no `conftest.py`, que fica só com o ambiente e as fixtures.
- Dados só fictícios: o CNPJ 11.222.333/0001-81, o tomador e a nota dos modelos versionados, o XML de `nfse_xml()` e o acervo de `archive_note()`/`archive_event()` (`tests/helpers.py`; CPF `123.456.789-00`, com dígitos inválidos de propósito) e certificados autoassinados gerados no teste (`make_pfx`, com o otherName ICP-Brasil e a opção 3DES dos `.pfx` antigos). Nunca coloque dado de cliente em `tests/`.
- A API é testada trocando `nfse_api.get` (o pedido HTTP) por respostas fixas com `monkeypatch`; o mTLS de verdade só é exercido no `download_xml.py`.
- `test_emit_invoice.py` troca as etapas do `main.py` por simuladas (`Flow`) e usa o `EmissionLog` de verdade no `tmp_path`: cada etapa anota o que já estava no disco quando começou, então o teste falha se o registro for para depois do XML ou do DANFSe. Passo novo no `emit_invoice` precisa entrar no `Flow`; `page` é um `object()`, para quebrar o teste se algo usar o navegador fora das etapas simuladas.
- `test_invoices_planilha.py` parte do `notas.exemplo.xlsx` e troca células com o openpyxl (a letra da coluna vem do cabeçalho). Para apagar uma célula, atribua `cell.value = None`: `sheet.cell(..., value=None)` não apaga. `test_invoices_empresas.py` monta as planilhas do zero com `write_xlsx` (`tests/helpers.py`), só com as colunas do caso.
- `test_analyze_xml.py` e `test_build_cards.py` montam o acervo no `tmp_path` (`write_files`) e rodam o `main()` com `sys.argv` trocado pelo `monkeypatch`, sempre com `--saida` e `--empresas` no `tmp_path`. As fichas são conferidas byte a byte: o que não pode mudar é comparado com `read_bytes()`.
- `test_build_errors.py` monta um Anexo I no `tmp_path` e, no fim, lê o versionado em `docs/gov-docs/`. A contagem de códigos (494 + 13) é fixa de propósito: Anexo novo pede conferência antes de atualizar o número.
- `test_check_gov_docs.py` troca `check_gov_docs.fetch` por um portal simulado (`Portal`) e `DOCS_DIR` pelo `tmp_path`. O último teste confere os documentos versionados com o `SHA256SUMS` e o `fontes.json`; na CI do Windows, ele também valida o `.gitattributes`.
- `test_build_templates.py` roda o `build_templates.py` numa pasta temporária e compara os valores com os modelos versionados: mudou o script, gere e versione os modelos. Também confere que as notas do modelo, escritas só com o que muda a cada nota (e a alíquota do Simples, que difere entre elas), dão o mesmo resultado com o `empresas.exemplo.xlsx`.
- Lint: ruff só com `E4`, `E7`, `E9` e `F` (`pyproject.toml`), erros de verdade sem regras de estilo.
- CI: `.github/workflows/ci.yml` roda `ruff check .` e `pytest` no Ubuntu e no Windows, ao mesmo tempo (matriz `os`, com `fail-fast: false`), com Python 3.11, a cada push no `main` e em todo PR. Sem segredos. O Windows pega o que só falha lá, como caminho com `\` (use `Path(...).name`, não `split("/")`).

## Convenções

- Identificadores (variáveis, funções, constantes) em **inglês**; comentários e mensagens ao usuário em **português**.
- Comentários explicam o *porquê* de cada contorno do portal. Mantenha esse padrão ao adicionar etapas.
- Mensagens de commit seguem Conventional Commits em inglês (`feat: ...`, `refactor: ...`).

## Pendências / ideias

- Depois de o DANFSe gerado ser aprovado na produção, avaliar tirar o `download_danfse` e o `DANFSE_PORTAL` do `main.py`.
