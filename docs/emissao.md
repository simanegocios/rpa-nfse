# Emitir notas

## `main.py`

Lê a planilha de notas (`INVOICES_PATH`), completa com a planilha de empresas
(`COMPANIES_PATH`), confere os certificados e preenche a DPS no Emissor Nacional,
nota por nota.

```powershell
.venv\Scripts\python.exe main.py
```

O comportamento depende do `.env`:

| `EMIT_NFSE` | O que acontece |
|---|---|
| `false` (padrão) | Modo de conferência: preenche tudo, para na tela de revisão e espera um Enter no terminal para seguir para a próxima nota. Nada é emitido. |
| `true` | **Emite de verdade** (definitivo). Para cada nota: emite → grava no registro → baixa o XML pela API → gera o DANFSe (PDF), sem captcha. |

Com `EMIT_NFSE=true` e `DANFSE_PORTAL=true`, o último passo volta a ser o download
do DANFSe pelo portal, que espera até 5 minutos alguém resolver o hCaptcha na
janela do navegador.

### Antes de emitir

1. Confira o `AMBIENTE` no `.env`.
2. Rode primeiro com `EMIT_NFSE=false` e confira as revisões.
3. Feche o registro (`notas-emitidas/registro-de-nfse-emitidas-<ambiente>.xlsx`)
   no Excel: o script precisa gravar nele.

### Para trocar a planilha só numa execução

```powershell
$env:INVOICES_PATH = "./solicitacoes/notas.08-12.xlsx"
.venv\Scripts\python.exe main.py
Remove-Item Env:INVOICES_PATH
```

### Registro de emissões e notas repetidas

Cada nota emitida vai para `notas-emitidas/registro-de-nfse-emitidas-<ambiente>.xlsx`,
com a chave de acesso. Nas próximas execuções, as notas que já estão no registro
são puladas, para nada sair duas vezes:

- **`emitida`**: a nota saiu e não será emitida de novo.
- **`a confirmar`**: o clique em emitir aconteceu, mas o portal não confirmou. Confira
  no portal; se a nota não saiu, apague a linha do registro e rode de novo.
- **Possível duplicata**: o script para antes de abrir o navegador e mostra a linha
  do registro que parece a mesma nota. Confira e, se for mesmo outra nota, ajuste
  a planilha ou o registro.

### Se o XML ou o DANFSe não saírem

A nota já está no registro, então a emissão continua. Depois, rode:

```powershell
.venv\Scripts\python.exe download_xml.py --pdf
```

Ver [xml-e-danfse.md](xml-e-danfse.md).
