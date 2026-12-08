# Modelos de planilha

## `build_templates.py`: recriar os modelos

Gera os dois modelos versionados no Git, com colunas de texto, listas suspensas e
linhas de exemplo:

- `solicitacoes/notas.exemplo.xlsx`: aba `Notas`, uma linha por nota a emitir;
- `solicitacoes/empresas.exemplo.xlsx`: abas `Empresas` (dados fixos de cada
  emissor) e `Serviços` (um serviço por emissor + apelido).

```powershell
.venv\Scripts\python.exe build_templates.py
```

Rode depois de acrescentar ou mudar uma coluna da planilha (`invoices.py`) e
versione os dois arquivos gerados.

Os dois modelos juntos dão erro de propósito ao rodar o `main.py`: a empresa de
exemplo tem 3 serviços e a coluna `servico` das notas está vazia. Use-os como ponto
de partida para as planilhas reais, que ficam em `solicitacoes/` e não vão para o
Git.

## Planilhas reais

| Planilha | Variável do `.env` | Conteúdo |
|---|---|---|
| Notas | `INVOICES_PATH` | as notas a emitir (competência, valor, tomador...) |
| Empresas e serviços | `COMPANIES_PATH` | o que se repete: código de serviço, alíquota, município... |

Os erros de preenchimento aparecem antes de abrir o navegador, com a linha e a
coluna da célula. As regras de cada coluna estão no [`CLAUDE.md`](../CLAUDE.md).
