# RPA de emissão de NFS-e

### Setup

Requisitos: Windows, [Python 3.11](https://www.python.org/downloads/) e [Git para Windows](https://git-scm.com/download/win).

1. Clone o repositório e crie o ambiente virtual (`.venv`):
```powershell
git clone <url-do-repositorio> rpa-nfse
cd rpa-nfse
python -m venv .venv
```

2. Instale as dependências do `requirements.txt` e o navegador do Playwright:
```powershell
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe -m playwright install chromium
```

3. Crie o `.env` a partir do exemplo e ajuste `AMBIENTE` (`homologacao` ou `producao`) e `INVOICES_PATH`. Deixe `EMIT_NFSE=false` até conferir as primeiras notas:
```powershell
Copy-Item .env.example .env
```

4. Cadastre os certificados: coloque os `.pfx` em `certificados/` e crie o `certificados/certificados.json` a partir de `certificados/certificados.exemplo.json`, com o CNPJ, o arquivo e a senha de cada empresa. Veja [Cadastrando Certificados](#cadastrando-certificados).

5. Coloque a planilha de notas em `solicitacoes/`, em `.xlsx`, feita a partir do modelo `solicitacoes/notas.exemplo.xlsx`. Veja [Preenchendo a planilha](#preenchendo-a-planilha).

6. Rode o RPA:
```powershell
.venv\Scripts\python.exe main.py
```

Use sempre o Python do `.venv`. Um `python main.py` sem o venv ativado usa o Python global e falha com `ModuleNotFoundError: No module named 'dotenv'`. Se preferir digitar só `python`, ative o venv antes, com `.venv\Scripts\Activate.ps1`.

A pasta `certificados/` (exceto o exemplo), o `.env`, as planilhas reais e `notas-emitidas/` ficam fora do Git. Quem clona o repositório precisa criar esses arquivos.

Para testar numa máquina nova, rode primeiro em **homologação com `EMIT_NFSE=false`**. Isso valida o Playwright, os certificados e a planilha sem emitir nada.

Para gravar um fluxo novo no portal, rode o script auxiliar. Ele pede o certificado (ou recebe o CNPJ como argumento), faz o login no ambiente do `AMBIENTE` e abre o Playwright Inspector:
```powershell
.venv\Scripts\python.exe record_session.py
```

Clique em "Record" no Inspector para gravar e em "Resume" para encerrar. O `EMIT_NFSE` não protege esse modo: o que você fizer na janela vale de verdade, então prefira a homologação.

Cada DANFSe baixado é renomeado para `NFSe <número> - <prestador> x <tomador>.pdf`, com os dados lidos do próprio PDF. Se não der para renomear, por exemplo quando já existe um arquivo com esse nome, o PDF fica com o nome da chave de acesso e o script mostra um aviso. Para renomear os PDFs que já estão em `DANFSE_DIR`:
```powershell
.venv\Scripts\python.exe rename_danfse.py
```

#### Cuidados ao preparar uma máquina nova (inclusive Windows 10)

O RPA funciona no Windows 10 e no 11, mas o Windows precisa ser **64 bits**, porque o Playwright não roda em 32 bits. Para conferir, use Configurações → Sistema → Sobre → "Tipo de sistema". O Windows 10 não recebe mais suporte da Microsoft desde outubro de 2025, e versões futuras do Playwright podem deixar de suportá-lo. Por isso as versões estão fixadas no `requirements.txt`.

- **Python:** no instalador, marque "Add python.exe to PATH". Se esquecer, crie o venv com `py -3.11 -m venv .venv`.
- **Política de execução do PowerShell:** numa máquina nova ela costuma vir como `Restricted`, e isso bloqueia o `.venv\Scripts\Activate.ps1`. Use `.venv\Scripts\python.exe main.py` direto, que não precisa de ativação, ou libere a ativação com `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned`.
- **Download do Chromium:** o `playwright install chromium` baixa o navegador da internet. Em rede corporativa, proxy ou antivírus podem bloquear o download. Se travar, configure a variável `HTTPS_PROXY` ou peça a liberação do acesso.
- **Certificados:** não precisam ser instalados no Windows. Basta copiar os `.pfx` e o `certificados.json` para `certificados/`. Leve esses arquivos por um meio seguro, porque o JSON tem as senhas.
- **Git para Windows:** só é necessário para clonar o repositório. O openssl que vem com ele não é mais usado pelo RPA.
- **Sessão aberta na área de trabalho:** o navegador abre visível e o captcha do DANFSe precisa de uma pessoa. Por isso o RPA tem que rodar com alguém logado no computador, e não como tarefa agendada em segundo plano.

### Preenchendo a planilha

O RPA só lê `.xlsx`, na aba `Notas`. Faça uma cópia de `solicitacoes/notas.exemplo.xlsx`, troque a linha de exemplo pelas notas e aponte o `INVOICES_PATH` do `.env` para a cópia. O modelo já traz as colunas de documento e de código formatadas como texto e listas suspensas para Sim/Não e para o regime. Para recriá-lo, rode `.venv\Scripts\python.exe build_templates.py`.

Antes de abrir o navegador, o script confere a planilha inteira e para no primeiro erro, informando a linha e a coluna.

- **Ao colar dados:** use "Colar especial → Valores". Colar normal apaga os formatos e as listas do modelo.
- **CNPJ e CPF:** precisam estar como texto, com os zeros à esquerda. Documento em célula numérica é recusado, porque pode ter perdido os zeros. Mudar o formato para Texto não converte o que já foi digitado: depois de formatar, entre em cada célula com F2 e Enter, ou selecione a coluna e use **Dados > Texto para Colunas > Avançar > Avançar > Texto > Concluir**. Confira se o documento ficou completo.
- **Códigos de serviço:** também como texto. Em célula Geral, o Excel pode transformar `04.12.01` em data, e o script recusa.
- **Valores:** até 2 casas decimais. Um valor calculado como `1234,565` é recusado, mesmo que o Excel mostre `1.234,57`.
- **Alíquota:** use `8,39` ou uma célula com formato de percentual mostrando `8,39%`. Abaixo de 1% é recusada, porque costuma ser erro de formatação.
- **Data de competência:** em um Excel com região diferente de português (Brasil), `03/11/2026` pode ser gravada como 11 de março, e o script não tem como detectar. Confira a competência na tela de revisão.
- **Fórmulas:** são aceitas, mas salve o arquivo no Excel antes de rodar, para o valor calculado ficar gravado. Feche a planilha ao rodar se aparecer erro de acesso.
- **Linhas ocultas ou filtradas:** são recusadas, para não emitir uma nota que não está à vista. Mostre a linha ou apague o conteúdo dela.
- **`-` em vez de vazio:** na coluna opcional `codigo_nbs`, `-` quer dizer "não preencher". Com a planilha de empresas, é o jeito de dizer que uma nota não tem NBS mesmo que a empresa tenha.

### Notas de obra

Os códigos de tributação de construção civil (item 07 e alguns dos itens 14 e 99) abrem no portal a seção "Informações para Obra". O RPA preenche essa seção pela opção **Endereço no Brasil**, com as colunas de obra da aba Notas:

| Coluna | Obrigatória | Observação |
| --- | --- | --- |
| `obra_cep` | sim | Como texto, com ou sem hífen (`20040-002`). CEP em célula numérica é recusado, porque pode ter perdido o zero à esquerda. |
| `obra_numero` | sim | Texto livre: aceita `S/N`. |
| `obra_complemento` | não | |
| `obra_bairro` e `obra_logradouro` | não | O portal os preenche pelo CEP. Use as duas colunas juntas para trocar o que veio do CEP ou quando o CEP é genérico, de cidade inteira, e não traz o endereço. |
| `obra_inscricao_imobiliaria` | não | Inscrição imobiliária fiscal (IPTU). |

- Deixe todas as colunas de obra vazias nas notas que não são de obra. As colunas podem até ser apagadas: planilhas sem elas continuam funcionando.
- Com qualquer coluna de obra preenchida, CEP e número passam a ser obrigatórios.
- O município, o bairro e o logradouro vêm do CEP. Confira o endereço na tela de revisão.
- Se a nota tem obra mas o código de tributação não abre a seção, o script para antes de avançar. O portal rejeitaria a nota (erro E0372).
- Ainda não são suportadas as outras opções da seção: Código de obra (CNO), CIB e Endereço no exterior.

### Planilha de empresas (opcional)

Para não repetir em toda nota os dados que quase não mudam, cadastre-os em `solicitacoes/empresas.xlsx`, a partir do modelo `solicitacoes/empresas.exemplo.xlsx`, e aponte o `COMPANIES_PATH` do `.env` para ela. A aba `Empresas` tem uma linha por `cnpj_emissor`, com as mesmas colunas da aba Notas, exceto `data_competencia`, `documento_tomador` e `valor`.

- Na leitura, cada célula vazia da aba Notas é completada com o valor da empresa. Uma célula preenchida em Notas vence: é assim que se emite, de vez em quando, uma nota com outro código.
- As colunas que vêm da empresa podem ser apagadas da aba Notas.
- A planilha de empresas segue as mesmas regras da de notas (texto, alíquota, fórmulas, linhas ocultas). Só as empresas que aparecem nas notas são conferidas, mas a coluna `cnpj_emissor` precisa estar certa em todas as linhas, e cada CNPJ só pode aparecer uma vez.
- **Atualize a alíquota do Simples todo mês.** Ela depende da receita dos últimos 12 meses. O script mostra a alíquota de cada emissor antes de abrir o navegador: confira.
- **Obra:** só `obra_cep` e `obra_numero` podem ficar na planilha de empresas, para quem emite sempre para a mesma obra. Os dois vêm juntos da empresa, e só quando os dois estão vazios na nota. Se a nota traz só o CEP, o número não é completado com o da empresa, para não misturar dois endereços. Numa nota sem obra de uma empresa que tem obra, escreva `-` em `obra_cep`. Complemento, bairro, logradouro e inscrição ficam só na aba Notas.
- Se o código complementar municipal mudar na planilha de empresas, não rode de novo uma planilha de notas antiga sem conferir. O script para quando uma nota bate com uma já registrada em tudo menos nesse código.

### Registro das notas emitidas

Cada nota emitida é gravada em `notas-emitidas/registro-de-nfse-emitidas-producao.xlsx` (ou `registro-de-nfse-emitidas-homologacao.xlsx`) logo depois da emissão. Ao rodar uma planilha de novo, as notas que já estão no registro são puladas, então uma execução interrompida pode ser retomada com a mesma planilha sem gerar duplicatas.

- A nota é reconhecida por emissor, competência, tomador, código municipal, valor e obra (CEP e número). Duas notas iguais em obras diferentes são notas diferentes. Corrigir a descrição não faz a nota ser emitida de novo, nem mover um valor da aba Notas para a planilha de empresas.
- Se uma nota bate com o registro em tudo menos no código municipal, o script para antes de abrir o navegador e lista as notas. Confira no portal: se a nota já saiu, corrija o código; se é outra nota, apague ou ajuste a linha do registro.
- A coluna `chave_acesso` guarda a chave de acesso de cada nota, lida da tela de sucesso logo depois da emissão. Se o script não encontrar a chave, ele registra a nota sem ela e para: copie a chave do portal para o registro, baixe o DANFSe pelo portal e rode de novo para as próximas notas.
- Uma nota com situação `a confirmar` teve o clique em emitir, mas o portal não confirmou o sucesso. Confira no portal: se ela não foi emitida, apague a linha do registro e rode de novo.
- Para emitir de propósito uma nota que já está no registro, apague a linha correspondente.
- Feche o registro no Excel antes de rodar. Se ele for aberto durante a execução, o script espera o arquivo ser fechado para gravar a nota.

### Cadastrando Certificados

O script escolhe o certificado de cada nota pela coluna `cnpj_emissor` da planilha, usando o mapa `certificados/certificados.json`, que fica fora do Git. Para cadastrar uma empresa:

1. Coloque o `.pfx` em `certificados/`, com o nome no padrão `<CNPJ>-<Razao-Social>.pfx`.
2. Adicione uma entrada no `certificados.json` (veja o formato em `certificados/certificados.exemplo.json`):
```json
{
  "24796022000178": { "pfx": "24796022000178-Helder-Galvao-....pfx", "passphrase": "senha" }
}
```

Uma planilha pode ter notas de várias empresas. Antes de abrir o navegador, o script abre cada certificado usado e confere se o CNPJ de dentro dele bate com o mapa e se ele ainda está na validade. Se algo estiver errado, ele para sem emitir nada e lista todos os problemas. Depois, faz um login por empresa e emite as notas dela.

Os `.pfx` com criptografia antiga não precisam mais ser convertidos com openssl: o script faz a conversão na memória. As notas abaixo ficam como histórico.

#### Histórico: conversão manual com openssl
1. Certificado com criptografia antiga: o Playwright recusou o LIKA-2026.pfx ("Unsupported TLS certificate") porque ele usa algoritmos antigos que o OpenSSL 3 não aceita mais. Isso é comum em certificados A1 brasileiros. Gerei com o openssl uma cópia com criptografia AES, certificados/LIKA-2026-aes.pfx, com a mesma senha, e o CERT_PATH agora aponta para ela. O original ficou intacto e o arquivo temporário com a chave foi apagado. Os próximos certificados provavelmente vão precisar da mesma conversão:

```sh
openssl pkcs12 -legacy -in X.pfx -nodes -out tmp.pem
openssl pkcs12 -export -in tmp.pem -out X-aes.pfx -keypbe AES-256-CBC -certpbe AES-256-CBC -macalg sha256
```
Depois, apague o tmp.pem.

No PowerShell o comando `openssl` não é reconhecido, porque ele vem com o Git para Windows e só está no PATH dentro do Git Bash. Chame-o pelo caminho completo:
```powershell
$openssl = "C:\Program Files\Git\ucrt64\bin\openssl.exe"
& $openssl pkcs12 -legacy -in X.pfx -nodes -out tmp.pem
& $openssl pkcs12 -export -in tmp.pem -out X-aes.pfx -keypbe AES-256-CBC -certpbe AES-256-CBC -macalg sha256
Remove-Item tmp.pem
```
Outra opção é usar o Git Bash, ou adicionar `C:\Program Files\Git\ucrt64\bin` ao PATH do usuário.


### Problemas que encontrei no caminho: