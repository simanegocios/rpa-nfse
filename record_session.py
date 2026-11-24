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
