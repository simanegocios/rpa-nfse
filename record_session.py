"""Abre o portal já logado com o Playwright Inspector, para gravar um fluxo novo.

Uso: python record_session.py [cnpj]. Sem o CNPJ, mostra o menu de certificados.
A gravação serve para mapear campos novos do portal e traduzi-los para os
helpers do main.py. O que é feito na janela vale de verdade.

Script de linha de comando; usa portal_session.py.
"""

import sys

from portal_session import logged_in_session


def main():
    # O CNPJ pode vir na linha de comando; sem ele, o script pergunta
    with logged_in_session(sys.argv[1] if len(sys.argv) > 1 else None) as (_, _, page):
        # Abre o Inspector já logado: clique em "Record" para gravar os passos e
        # em "Resume" para encerrar. As ações feitas na janela valem de verdade
        print('Clique em "Record" no Inspector para gravar e em "Resume" para encerrar.')
        page.pause()


if __name__ == "__main__":
    main()
