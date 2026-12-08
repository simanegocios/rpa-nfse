# Certificados A1

Os certificados ficam em `certificados/` (fora do Git), com o nome
`<CNPJ>-<Razao-Social>.pfx`, e o mapa CNPJ → arquivo e senha em
`certificados/certificados.json`. Os scripts abrem os `.pfx` antigos (criptografia
legada) sem precisar converter.

## `check_certificates.py`: todos os certificados do mapa

Para cada entrada do mapa, confere se o arquivo existe, se abre com a senha, se o
CNPJ de dentro do certificado bate com o do mapa e se está na validade (com aviso a
menos de 30 dias do vencimento). Não abre o navegador e não mostra senhas.

```powershell
.venv\Scripts\python.exe check_certificates.py
```

Sai com código 1 se algum certificado tiver problema. Bom para rodar antes de um
lote de emissões e depois de acrescentar um certificado novo ao mapa.

## `check_certificate.py`: um `.pfx` avulso

Confere um arquivo que ainda não está no mapa: senha, CNPJ, titular e validade. Se
o nome segue o padrão `<CNPJ>-<Razao-Social>.pfx`, confere também se o CNPJ do nome
é o de dentro do certificado.

```powershell
# Sem a senha no comando, ela é pedida no terminal (não fica no histórico)
.venv\Scripts\python.exe check_certificate.py certificados\12345678000199-Empresa.pfx

# Com a senha no comando
.venv\Scripts\python.exe check_certificate.py certificados\12345678000199-Empresa.pfx minhasenha
```

## Conferir na mão com o `openssl`

O `openssl` vem com o Git para Windows:

```powershell
$openssl = "C:\Program Files\Git\ucrt64\bin\openssl.exe"
& $openssl pkcs12 -legacy -in X.pfx -nokeys -passin pass:SENHA | & $openssl x509 -noout -subject -enddate
```
