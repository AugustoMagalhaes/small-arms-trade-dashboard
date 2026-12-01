"""Roda tudo na ordem e gera docs/index.html.

Uso: python main.py

O script_antigo.py recebe --export para não abrir o navegador ao terminar.
"""

import runpy
import sys
from pathlib import Path

AQUI: Path = Path(__file__).resolve().parent
ETAPAS: list[tuple[str, list[str]]] = [
    ("script_antigo.py", ["--export"]),
    ("gera_detalhado.py", []),
    ("gera_tabela.py", []),
    ("gera_comparacao.py", []),
    ("build_index.py", []),
]


def main() -> None:
    """Executa cada etapa como se fosse chamada pela linha de comando."""
    for nome, args in ETAPAS:
        print(f"\n=== {nome} ===")
        sys.argv = [nome, *args]
        runpy.run_path(str(AQUI / nome), run_name="__main__")
    print("\nPronto: docs/index.html")


if __name__ == "__main__":
    main()
