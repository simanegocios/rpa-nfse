"""Abre o Emissor Nacional já logado com o certificado de um emissor.

Uso: open_portal.py [cnpj]. Sem o CNPJ, mostra o menu de certificados. A
pessoa navega à vontade, e todo arquivo baixado (XML, PDF etc.) é salvo em
DANFSE_DIR/downloads/<ambiente>/<cnpj>/, sem sobrescrever. Sem Inspector e sem tempo
limite: o script termina quando a janela do navegador é fechada.

O hCaptcha (ex.: no download do DANFSe) é sempre resolvido pela pessoa: o
script nunca interage com ele.

Script de linha de comando; usa portal_session.py, config.py e portal.py.
"""

import sys

from config import DANFSE_DIR
from portal import ENVIRONMENT
from portal_session import logged_in_session, save_downloads, wait_until_closed


def main():
    with logged_in_session(sys.argv[1] if len(sys.argv) > 1 else None) as (certificate, context, _):
        # Um diretório por ambiente, como o registro de notas: o que foi baixado
        # na homologação não se mistura com os arquivos de produção
        dest_dir = DANFSE_DIR / "downloads" / ENVIRONMENT / certificate.cnpj
        save_downloads(context, dest_dir)
        print(f"Downloads serão salvos em {dest_dir.resolve()}")
        print("Navegue à vontade e feche a janela do navegador para encerrar. "
              "Se aparecer o hCaptcha, resolva-o na janela.")
        wait_until_closed(context)
    print("Navegador fechado.")


if __name__ == "__main__":
    main()
