# Comandos do RPA NFS-e

Todos os comandos rodam no PowerShell, na pasta do projeto, com o Python do venv
(`.venv\Scripts\python.exe`). As regras de cada script e da planilha estão no
[`CLAUDE.md`](../CLAUDE.md); aqui fica só o "como usar".

| Finalidade | Arquivo | Scripts |
|---|---|---|
| Preparar o ambiente | [instalacao.md](instalacao.md) | `pip`, `playwright install`, `.env` |
| Emitir notas | [emissao.md](emissao.md) | `main.py` |
| XML e DANFSe (PDF) | [xml-e-danfse.md](xml-e-danfse.md) | `download_xml.py`, `rename_danfse.py` |
| Certificados A1 | [certificados.md](certificados.md) | `check_certificates.py`, `check_certificate.py` |
| Usar o portal à mão e gravar fluxos | [portal.md](portal.md) | `open_portal.py`, `record_session.py`, `playwright codegen` |
| Consultas e relatórios | [consultas.md](consultas.md) | `check_emissions.py`, `analyze_xml.py`, `build_cards.py`, `build_errors.py`, `check_gov_docs.py` |
| Modelos de planilha | [planilhas.md](planilhas.md) | `build_templates.py` |
| Testes automatizados e CI | [testes.md](testes.md) | `pytest`, `ruff` |

## Ambiente: homologação ou produção

O `AMBIENTE` do `.env` (`homologacao` ou `producao`) decide onde cada script
trabalha. Para rodar um comando só uma vez em outro ambiente, sem mexer no `.env`:

```powershell
$env:AMBIENTE = "producao"     # vale só para esta janela do PowerShell
.venv\Scripts\python.exe download_xml.py --pdf
Remove-Item Env:AMBIENTE       # volta a usar o .env
```

O que cada script faz com o ambiente:

| Script | Só lê | Grava arquivos locais | Emite nota |
|---|---|---|---|
| `main.py` com `EMIT_NFSE=false` | sim (para na revisão) | não | não |
| `main.py` com `EMIT_NFSE=true` | não | registro, XML, DANFSe | **sim** |
| `download_xml.py` | sim (API) | XML, DANFSe | não |
| `check_emissions.py` | sim (portal) | relatório `.xlsx` | não |
| `open_portal.py` / `record_session.py` | depende do que a pessoa faz na janela | downloads | só se a pessoa emitir |
| `check_certificates.py` / `check_certificate.py` | sim | não | não |
| `rename_danfse.py` / `build_templates.py` | sim | renomeia PDFs / grava modelos | não |
| `analyze_xml.py` | sim (arquivos locais) | planilha de análise `.xlsx` | não |
| `build_cards.py` | sim (arquivos locais) | fichas `.md` (só cria as que faltam) | não |
| `build_errors.py` | sim (arquivos locais) | base de erros `.md` (só cria os que faltam) | não |
| `check_gov_docs.py` | sim (páginas públicas do gov.br) | com `--baixar`, documentos oficiais em `docs/gov-docs/` | não |

Na produção, emissão, cancelamento e substituição de nota são sempre decisão de
uma pessoa.

## Pastas de saída

Tudo vai para `DANFSE_DIR` (padrão `notas-emitidas/`):

| Pasta | Conteúdo |
|---|---|
| `notas-emitidas/` | DANFSe em PDF (`NFSe <número> - <prestador> x <tomador>.pdf`) e o registro de emissões de cada ambiente |
| `notas-emitidas/xml/<ambiente>/` | XML das NFS-e baixados pela API |
| `notas-emitidas/downloads/<ambiente>/<cnpj>/` | o que foi baixado à mão no `open_portal.py` |
