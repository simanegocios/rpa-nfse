# Usar o portal à mão e gravar fluxos

Estes scripts abrem o Emissor Nacional (do `AMBIENTE` do `.env`) já logado com o
certificado do emissor. **O que for feito na janela vale de verdade**: emitir ou
cancelar ali é uma ação real, como no navegador comum.

## `open_portal.py`: navegar já logado

Abre o portal logado, sem o Inspector, para a pessoa navegar. Tudo o que for
baixado (XML, PDF etc.) é salvo em `notas-emitidas/downloads/<ambiente>/<cnpj>/`,
sem sobrescrever. O script termina quando a janela do navegador é fechada.

```powershell
# Escolhe o certificado num menu
.venv\Scripts\python.exe open_portal.py

# Direto pelo CNPJ
.venv\Scripts\python.exe open_portal.py 53336529000147
```

O hCaptcha (por exemplo, no download do DANFSe pelo portal) é sempre resolvido pela
pessoa.

## `record_session.py`: gravar um fluxo novo

Abre o portal logado com o Playwright Inspector, para gravar o preenchimento de um
caso que o RPA ainda não suporta. A gravação é colada depois para ser traduzida
para o `main.py`.

```powershell
.venv\Scripts\python.exe record_session.py
.venv\Scripts\python.exe record_session.py 53336529000147
```

## `playwright codegen`: gravar numa página sem login

Para páginas que não pedem certificado:

```powershell
.venv\Scripts\python.exe -m playwright codegen <url>
```
