# Preparar o ambiente

## Dependências

Python 3.11 num venv local (`.venv`).

```powershell
# Criar o venv (só na primeira vez)
py -3.11 -m venv .venv

# Instalar as bibliotecas (playwright, python-dotenv, cryptography, pypdf,
# openpyxl, certifi, reportlab)
.venv\Scripts\python.exe -m pip install -r requirements.txt

# Instalar o navegador que o Playwright usa
.venv\Scripts\python.exe -m playwright install chromium
```

Depois de atualizar o projeto (`git pull`), rode o `pip install -r requirements.txt`
de novo se o `requirements.txt` tiver mudado.

Quem desenvolve instala também o `requirements-dev.txt` (pytest e ruff), para rodar
os testes: ver [testes.md](testes.md).

## Configuração (`.env`)

Copie o `.env.example` para `.env` e ajuste. As variáveis principais:

| Variável | Para que serve |
|---|---|
| `AMBIENTE` | `homologacao` (testes, sem valor fiscal) ou `producao` |
| `INVOICES_PATH` | planilha de notas a emitir (`solicitacoes/...xlsx`) |
| `COMPANIES_PATH` | planilha de empresas e serviços (opcional) |
| `EMIT_NFSE` | `false` para na revisão; `true` emite de verdade |
| `DANFSE_PORTAL` | `false` gera o DANFSe do XML; `true` baixa do portal, com captcha |
| `DANFSE_DIR` | pasta de saída (padrão `./notas-emitidas`) |
| `CERTS_MAP_PATH` | mapa CNPJ → certificado (padrão `./certificados/certificados.json`) |
| `NFSE_API_URL_*` | URL da API da SEFIN Nacional, por ambiente (já vem no exemplo). Na produção é a v2, `https://sefin.nfse.gov.br/v2`: um `.env` antigo, com `/SefinNacional`, não baixa notas com letras na chave |

O mapa de certificados segue o modelo `certificados/certificados.exemplo.json`.
Os `.pfx`, o `.env` e as planilhas reais nunca vão para o Git.

Para conferir se ficou tudo certo, sem abrir o navegador:

```powershell
.venv\Scripts\python.exe check_certificates.py
```
