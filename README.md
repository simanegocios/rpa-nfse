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

5. Coloque a planilha de notas em `solicitacoes/`, em CSV separado por `;`, com as colunas de `solicitacoes/nfse-a-emitir.exemplo.csv`.

6. Rode o RPA:
```powershell
.venv\Scripts\python.exe main.py
```

Use sempre o Python do `.venv`. Um `python main.py` sem o venv ativado usa o Python global e falha com `ModuleNotFoundError: No module named 'dotenv'`. Se preferir digitar só `python`, ative o venv antes, com `.venv\Scripts\Activate.ps1`.

A pasta `certificados/` (exceto o exemplo), o `.env`, as planilhas reais e `notas-emitidas/` ficam fora do Git. Quem clona o repositório precisa criar esses arquivos.

### Registro das notas emitidas

Cada nota emitida é gravada em `notas-emitidas/registro-producao.csv` (ou `registro-homologacao.csv`) logo depois da emissão. Ao rodar uma planilha de novo, as notas que já estão no registro são puladas, então uma execução interrompida pode ser retomada com a mesma planilha sem gerar duplicatas.

- A nota é reconhecida por emissor, competência, tomador, código municipal e valor. Corrigir a descrição não faz a nota ser emitida de novo.
- Uma nota com status `a confirmar` teve o clique em emitir, mas o portal não confirmou o sucesso. Confira no portal: se ela não foi emitida, apague a linha do registro e rode de novo.
- Para emitir de propósito uma nota que já está no registro, apague a linha correspondente.

### Cadastrando Certificados

O script escolhe o certificado de cada nota pelo `issuer_cnpj` da planilha, usando o mapa `certificados/certificados.json`, que fica fora do Git. Para cadastrar uma empresa:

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