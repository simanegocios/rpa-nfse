# Consultas e relatórios

## `check_emissions.py`: quem emitiu nos últimos 30 dias

Para cada certificado do mapa, faz o login no portal, lê o painel "Últimas NFS-e
emitidas nos últimos 30 dias" da página inicial e gera a planilha
`notas-emitidas/verificacao-nfse-ultimos-30-dias.xlsx`. Só lê: nunca emite nada e
não passa por captcha.

Roda só com `AMBIENTE=producao`: na homologação o painel não mostra as notas reais
e o relatório sairia todo como "não emitiu".

```powershell
# Todos os certificados, com o navegador escondido
.venv\Scripts\python.exe check_emissions.py

# Só os 3 primeiros, para testar
.venv\Scripts\python.exe check_emissions.py --limit 3

# Com o navegador visível
.venv\Scripts\python.exe check_emissions.py --headful
```

## Conferir uma nota específica

Para ver o XML e o DANFSe de uma nota já emitida, sem abrir o portal:

```powershell
.venv\Scripts\python.exe download_xml.py --chave <chave de acesso> --pdf
```

Ver [xml-e-danfse.md](xml-e-danfse.md).
