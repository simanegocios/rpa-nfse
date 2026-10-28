







### Problemas que encontrei no caminho:
1. Certificado com criptografia antiga: o Playwright recusou o LIKA-2026.pfx ("Unsupported TLS certificate") porque ele usa algoritmos antigos que o OpenSSL 3 não aceita mais. Isso é comum em certificados A1 brasileiros. Gerei com o openssl uma cópia com criptografia AES, certificados/LIKA-2026-aes.pfx, com a mesma senha, e o CERT_PATH agora aponta para ela. O original ficou intacto e o arquivo temporário com a chave foi apagado. Os próximos certificados provavelmente vão precisar da mesma conversão:
```sh
openssl pkcs12 -legacy -in X.pfx -nodes -out tmp.pem
openssl pkcs12 -export -in tmp.pem -out X-aes.pfx -keypbe AES-256-CBC -certpbe AES-256-CBC -macalg sha256
```
Depois, apague o tmp.pem.