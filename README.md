







### Problemas que encontrei no caminho:
1. Certificado com criptografia antiga: o Playwright recusou o LIKA-2026.pfx ("Unsupported TLS certificate") porque ele usa algoritmos antigos que o OpenSSL 3 não aceita mais. Isso é comum em certificados A1 brasileiros. Gerei com o openssl uma cópia com criptografia AES, certificados/LIKA-2026-aes.pfx, com a mesma senha, e o CERT_PATH agora aponta para ela. O original ficou intacto e o arquivo temporário com a chave foi apagado. Os próximos certificados provavelmente vão precisar da mesma conversão:
```sh
openssl pkcs12 -legacy -in X.pfx -nodes -out tmp.pem
openssl pkcs12 -export -in tmp.pem -out X-aes.pfx -keypbe AES-256-CBC -certpbe AES-256-CBC -macalg sha256
```
Depois, apague o tmp.pem.


O que mudou:
- CSV: a coluna ibs_cbs_info fica entre competence_date e simples_regime, na mesma ordem da tela. Aceita Sim ou Não, com ou sem acento e em qualquer caixa (nao, NÃO, s, n). Qualquer outro valor dá erro já na leitura do arquivo, indicando a linha problemática.
- invoices.py: novo campo ibs_cbs_info e a função parse_yes_no(), que também pode ser usada em outras perguntas de Sim/Não no futuro.
- main.py: com Não, o script marca "Não" como antes. Com Sim, ele para com um erro claro (ibs_cbs_info = Sim ainda não é suportado). Quando a resposta é "Sim", o portal abre campos extras que ainda não mapeamos, e é melhor parar do que seguir com a nota incompleta.

A imunidade/exportação continua fixa em "Não", como você sugeriu.

Para suportar o "Sim", grave com o Inspector um preenchimento marcando "Sim" no IBS/CBS e cole aqui. Pode ser agora ou quando for necessário.