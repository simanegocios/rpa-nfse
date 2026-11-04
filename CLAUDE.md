# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Visão geral

RPA em Python + Playwright (síncrono) que emite NFS-e no **Emissor Nacional** (nfse.gov.br). Ele faz login com certificado A1 (`.pfx`), lê as notas de um CSV e preenche o formulário da DPS etapa por etapa. Ao final pode emitir a nota e baixar o DANFSe (PDF).

## Comandos

```powershell
# Executar (Windows, venv local com Python 3.11)
.venv\Scripts\python.exe main.py

# Dependências (não há requirements.txt): playwright e python-dotenv
.venv\Scripts\python.exe -m pip install playwright python-dotenv
.venv\Scripts\python.exe -m playwright install chromium

# Gravar um fluxo novo no portal para mapear campos
.venv\Scripts\python.exe -m playwright codegen <url>
```

O projeto não tem testes automatizados, lint nem build. A validação é feita rodando contra a **homologação** com `EMIT_NFSE=false`.

## Arquitetura

- `invoices.py`: lê e valida o CSV (`;` como separador, `utf-8-sig` por causa do BOM do Excel, números em pt-BR `1.234,56`). Cada linha vira um `Invoice`. Os erros de formato aparecem **na leitura**, antes de abrir o navegador, como `InvoiceReadError` com a linha e a coluna da célula. Cada `parse_*` só levanta `ValueError` com a explicação, e `read_field` acrescenta a posição. Os parsers aceitam as variações de formatação comuns ao colar do Google Sheets/Excel (`R$`, espaço não separável, `%`, linhas só com `;`).
- `main.py`: todo o fluxo no navegador.
  - `open_context` passa o certificado via `client_certificates`. O `origin` precisa ser **só esquema + host** (`CERT_ORIGIN_*`), sem caminho.
  - Para cada nota: `fill_people_step` → `fill_service_step` → `fill_values_step` → (`emit_step` + `download_danfse`).
  - Helpers por tipo de componente do portal:
    - `select_chosen` / `select_chosen_by_text` para Chosen.js: setam o `<select>` escondido via jQuery e disparam `change`.
    - `search_select2` / `select_select2` / `select_city` para select2 com busca no servidor: esperam a resposta `_type=query`.
    - `check_radio`: os radios repetem o id, então o clique é no `<label>`.

### Configuração (`.env`, ver `.env.example`)

- `AMBIENTE=homologacao|producao` escolhe o sufixo das variáveis (`CERT_ORIGIN_HOMOLOGACAO`, `DPS_PEOPLE_URL_PRODUCAO` etc.). Um valor inválido aborta o script.
- `CERT_PATH` / `CERT_PASSPHRASE`: **um certificado por execução**. A coluna `issuer_cnpj` do CSV é lida, mas não seleciona o certificado. Todas as linhas do CSV precisam ser do mesmo emissor.
- `INVOICES_PATH`: o CSV de entrada (em `solicitacoes/`; só `*.exemplo.csv` vai para o Git).
- `EMIT_NFSE`:
  - `false` (padrão), modo de conferência: preenche tudo, para na tela de revisão e chama `page.pause()`. Clique em "Resume" no Inspector para seguir para a próxima nota.
  - `true`: **emite de verdade** (definitivo) e baixa o DANFSe em `DANFSE_DIR` (`notas-emitidas/`).

## Particularidades do portal (não óbvias pelo código)

- **A ordem dos campos difere entre os ambientes.** Na produção, a pergunta "Preencher informações IBS/CBS?" vem antes da data de competência; na homologação, depois. `fill_people_step` detecta qual aparece primeiro. Não simplifique essa lógica.
- **O download do DANFSe exige hCaptcha resolvido por uma pessoa.** O script espera até 5 min (`CAPTCHA_TIMEOUT_MS`). Os cliques no captcha nunca devem ser automatizados. O PDF precisa de `download.save_as()`, porque a pasta temporária do Playwright é apagada quando o navegador fecha.
- **Os campos numéricos têm máscara de 2 casas.** Com mais casas os dígitos se deslocam (`0,879` vira `8,79`), por isso `parse_two_decimals` recusa esses valores.
- **A busca de município não aceita "/".** Digita-se só a cidade, e o resultado é comparado com `Cidade/UF` normalizado (sem acento nem caixa, hífen e apóstrofo tratados como espaço).
- O nome do tomador é somente leitura: o portal o preenche após a busca do CPF/CNPJ (`taker_name` do CSV não é digitado).
- O código complementar municipal só carrega depois do código de tributação nacional.

### Ainda não suportado (o script levanta `NotImplementedError` de propósito)

- `ibs_cbs_info = Sim`: o portal abre campos extras não mapeados.
- `iss_withheld = Sim`: o portal pede quem retém, e esses campos não estão mapeados.
- Imunidade/exportação está fixa em "Não", e PIS/COFINS em "00 - Nenhum" / "Não retidos".

Para suportar um caso novo, o usuário grava o preenchimento com o Playwright Inspector/codegen e cola a gravação. A tarefa é traduzir para os helpers existentes, descartando cliques que só conferem texto na tela e qualquer interação com o hCaptcha.

## Certificados A1

Muitos `.pfx` brasileiros usam criptografia legada que o OpenSSL 3/Playwright recusa ("Unsupported TLS certificate"). Nesse caso, gere uma cópia em AES com a mesma senha e aponte `CERT_PATH` para ela (ex.: `Lika-Odonto-aes.pfx`):

```sh
openssl pkcs12 -legacy -in X.pfx -nodes -out tmp.pem
openssl pkcs12 -export -in tmp.pem -out X-aes.pfx -keypbe AES-256-CBC -certpbe AES-256-CBC -macalg sha256
# apague o tmp.pem em seguida (contém a chave privada)
```

O `openssl` não está no PATH do PowerShell. Ele vem com o Git para Windows em `C:\Program Files\Git\ucrt64\bin\openssl.exe` (OpenSSL 3.5) e só está no PATH dentro do Git Bash, que é o shell da ferramenta Bash do Claude Code. No PowerShell, chame-o pelo caminho completo:

```powershell
$openssl = "C:\Program Files\Git\ucrt64\bin\openssl.exe"
& $openssl pkcs12 -legacy -in X.pfx -nodes -out tmp.pem
& $openssl pkcs12 -export -in tmp.pem -out X-aes.pfx -keypbe AES-256-CBC -certpbe AES-256-CBC -macalg sha256
Remove-Item tmp.pem
```

`certificados/`, `.env`, `solicitacoes/*` (exceto exemplos) e `notas-emitidas/` estão no `.gitignore` e nunca devem ser commitados.

## Convenções

- Identificadores (variáveis, funções, constantes) em **inglês**; comentários e mensagens ao usuário em **português**.
- Comentários explicam o *porquê* de cada contorno do portal. Mantenha esse padrão ao adicionar etapas.
- Mensagens de commit seguem Conventional Commits em inglês (`feat: ...`, `refactor: ...`).

## Pendências / ideias

- Pesquisar se a API oficial da NFS-e Nacional fornece o DANFSe/XML pela chave de acesso com o mesmo certificado A1, o que eliminaria o captcha. Ainda não verificado.
