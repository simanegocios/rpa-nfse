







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



29/10

Implementei a última etapa, "Emitir NFS-e". Testei o fluxo até a tela de revisão, sem emitir. A parte de emissão e download ainda não foi testada, porque ela emite uma nota e exige você resolvendo o captcha.

Na revisão, tudo confere com a planilha: tomador SUL AMERICA (CNPJ 01.685.053/0001-56), serviço 04.12.01.001 em Rio de Janeiro/RJ, valor R$ 259,71, retenções "Não", PIS/COFINS "00 - Nenhum" e valor líquido R$ 259,71. O botão #btnProsseguir é o "Emitir NFS-e", e o portal não mostrou erros.

Como a execução funciona:
- Com EMIT_NFSE=false (o padrão, já no .env): preenche as 3 etapas, avança até a revisão e pausa no Inspector, sem emitir. É o modo de conferência.
- Com EMIT_NFSE=true:
  a. Clica em "Emitir NFS-e" e espera até 60 s pela mensagem "A NFS-e foi gerada com sucesso".
  b. Clica em "Baixar DANFSe" e mostra no terminal: "Resolva o captcha na janela do navegador para baixar o DANFSe...".
  c. Você resolve o hCaptcha; o script espera até 5 minutos.
  d. Assim que o captcha é resolvido, ele clica em "Confirmar" e salva o PDF em notas-emitidas/, com o nome que o portal sugere.
  e. Segue para a próxima nota.

O que mudou:
- main.py
  - fill_values_step agora termina clicando em "Avançar".
  - Novas funções emit_step() e download_danfse().
  - Novas constantes EMIT_NFSE, DANFSE_DIR e CAPTCHA_TIMEOUT_MS.
- .env: EMIT_NFSE=false e DANFSE_DIR=./notas-emitidas.
- .gitignore: /notas-emitidas/, para os PDFs não irem para o Git.
- Da sua gravação, deixei de fora: os cliques no hCaptcha, porque o desafio precisa ser resolvido por uma pessoa, e os cliques em textos ("A NFS-e foi gerada...", "Validação de Usuário"), que só serviam para conferir a tela.

Sobre o caminho do PDF que você viu: a pasta playwright-artifacts-... é temporária e é apagada quando o navegador fecha. Por isso o script copia o arquivo com download.save_as().

Para testar a emissão em homologação: mude para EMIT_NFSE=true e rode .venv\Scripts\python.exe main.py. Vai ser gerada uma nota de teste e você vai precisar resolver o captcha. Volte para false depois, principalmente antes de apontar para produção.

Como o download sempre vai exigir uma pessoa, vale verificar se a API oficial da NFS-e Nacional fornece o DANFSe ou o XML pela chave de acesso usando o mesmo certificado A1. Não confirmei se essa API existe nem como ela funciona; é uma possibilidade a pesquisar.