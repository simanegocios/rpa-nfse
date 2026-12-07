"""Renomeia os DANFSe já baixados em DANFSE_DIR, com a mesma regra do main.py.

Uso: python rename_danfse.py. Quem já está no padrão fica igual.

Script de linha de comando; usa danfse.py e config.py (não exige AMBIENTE).
"""

from danfse import rename_danfse
from config import DANFSE_DIR


def main():
    # Renomeia os DANFSe já baixados em DANFSE_DIR; quem já está no padrão fica igual
    for path in sorted(DANFSE_DIR.glob("*.pdf")):
        try:
            target = rename_danfse(path)
        except (ValueError, OSError) as error:
            print(f"Não renomeado: {path.name}: {error}")
            continue
        if target != path:
            print(f"{path.name} -> {target.name}")


if __name__ == "__main__":
    main()
