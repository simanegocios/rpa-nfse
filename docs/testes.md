# Testes automatizados e CI

Os testes conferem as regras que **não dependem do portal**: a validação da planilha,
o registro que impede nota duplicada e a ordem em que ele é gravado, a conferência dos certificados, a leitura da
API da SEFIN, o DANFSe gerado do XML, a análise do acervo de XMLs, as fichas de
serviço e a conferência da documentação oficial. Eles não usam rede, certificado real nem o
`.env` da máquina, e nada neles emite nota.

O preenchimento no navegador (`main.py`) continua sendo validado à mão na
**homologação**, como descrito no [`CLAUDE.md`](../CLAUDE.md). Do `main.py`, os testes
cobrem só a ordem de emissão e registro (`emit_invoice`), com as etapas simuladas.

## Rodar na máquina

```powershell
# Só na primeira vez (ou quando o requirements-dev.txt mudar): pytest e ruff
.venv\Scripts\python.exe -m pip install -r requirements-dev.txt

# Todos os testes
.venv\Scripts\python.exe -m pytest

# Um arquivo, ou só os testes com uma palavra no nome
.venv\Scripts\python.exe -m pytest tests\test_emission_log.py
.venv\Scripts\python.exe -m pytest -k cnpj

# Lint (erros de verdade: sintaxe, nome indefinido, import não usado)
.venv\Scripts\python.exe -m ruff check .
```

## O que cada arquivo testa

| Arquivo | O que confere |
|---|---|
| `tests/test_invoices_parsers.py` | Cada regra de célula: CNPJ/CPF (inclusive alfanumérico e documento numérico recusado), valores, alíquotas, datas, códigos, país e moeda |
| `tests/test_invoices_planilha.py` | A planilha inteira, a partir do modelo versionado: erro com linha e coluna, linha oculta, fórmula sem valor salvo, `-`, arquivo que não é `.xlsx` |
| `tests/test_invoices_empresas.py` | A planilha de empresas: herança Notas → Serviço → Empresa, `-` desligando a herança, tomador nunca da aba Empresas, qual serviço a nota usa, obra em bloco |
| `tests/test_build_templates.py` | Os modelos versionados estão em dia com o `build_templates.py`, e os dois modelos juntos dão as mesmas notas do modelo completo |
| `tests/test_emission_log.py` | O registro de emitidas: o que já saiu é pulado, o que entra na identidade da nota, `a confirmar`, possível duplicata e registro antigo |
| `tests/test_emit_invoice.py` | A ordem do `emit_invoice`: a nota está no registro antes do XML e do DANFSe, falha ou Ctrl+C na emissão vira `a confirmar`, sem a chave o script para, falha no XML ou no DANFSe gerado só avisa |
| `tests/test_certificates.py` | Certificados gerados no próprio teste: CNPJ do SubjectAltName e do CN, `.pfx` antigo (3DES), senha errada, vencido, de outra empresa |
| `tests/test_nfse_api.py` | A chave de acesso, as mensagens de erro da API, a resposta simulada (sem rede), a marca d'água e a gravação do XML sem sobrescrever |
| `tests/test_danfse.py` | O PDF gerado de um XML fictício, lido de volta: nome do arquivo, tarja de homologação, "CANCELADA" e nada sobrescrito |
| `tests/test_config.py` | `AMBIENTE` inválido para o script |
| `tests/test_analyze_xml.py` | A análise do acervo: tipo do XML pela raiz, notas canceladas e substituídas, emitida × recebida, serviços agrupados só pelos campos fiscais e a comparação com a planilha de empresas |
| `tests/test_build_cards.py` | As fichas: ficha existente nunca reescrita, `--atualizar-historico` só no trecho gerado (com BOM e CRLF), dados pessoais fora da ficha, aprovação e `--pendentes` |
| `tests/test_build_errors.py` | A base de erros: arquivo existente nunca reescrito, Anexo novo só avisa, nenhum código do Anexo perdido (células mescladas), `--pendentes`. Confere também o Anexo I versionado |
| `tests/test_check_gov_docs.py` | A documentação oficial, com um portal simulado: só lê sem `--baixar`, versão nova ao lado da anterior, nada sobrescrito, página mudada é erro. Confere também os arquivos versionados com o `SHA256SUMS` |

Os dados fictícios e as funções de apoio (XML, chave de acesso, planilha montada do
zero, acervo de XMLs com eventos) ficam em `tests/helpers.py`, que os testes importam. O `tests/conftest.py` é do
pytest: isola o ambiente do `.env` da máquina e guarda as fixtures.

## CI (GitHub Actions)

O arquivo `.github/workflows/ci.yml` roda o lint e os testes a cada push no `main` e
em todo pull request, com o Python 3.11, no Linux e no Windows ao mesmo tempo. No PR
aparecem dois checks, "Lint e testes (ubuntu-latest)" e "Lint e testes
(windows-latest)", e cada um fica verde ou vermelho por conta própria. O Windows é o
sistema em que o RPA roda e pega o que só falha lá, como um caminho com `\`. A CI
não usa segredos nem certificados.

## Ao mudar o código

- Mudou uma regra da planilha (`invoices.py`)? Acrescente o caso em
  `test_invoices_parsers.py`, `test_invoices_planilha.py` ou, se for da planilha de
  empresas, `test_invoices_empresas.py`.
- Mudou o `build_templates.py`? Rode o script e versione os dois modelos: o
  `test_build_templates.py` falha enquanto os modelos estiverem desatualizados.
- Mudou a identidade da nota no registro (`emission_log.py`)? Atualize
  `test_emission_log.py`: é o teste que garante que nenhuma nota sai duas vezes.
- Mudou o `emit_invoice` (`main.py`)? Atualize `test_emit_invoice.py`. O registro vem
  logo depois da emissão e da leitura da chave, antes de qualquer download.
- Mudou o `analyze_xml.py` ou o `build_cards.py`? Rode `test_analyze_xml.py` e
  `test_build_cards.py` juntos: as fichas usam a mesma leitura do acervo. Uma regra
  nova de dados pessoais nas fichas precisa de um caso em `test_build_cards.py`.
- Os testes usam só dados fictícios. Nunca coloque CNPJ, CPF, certificado ou XML de
  cliente real na pasta `tests/`.
