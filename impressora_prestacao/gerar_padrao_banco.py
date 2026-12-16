"""Usado pelo `montar.ps1`: lê os dados do banco do .env da máquina que monta e grava o módulo
`impressora_padrao_banco.py` (fora do repositório), que o PyInstaller embute no .exe. Nunca imprime os valores.

Uso: python gerar_padrao_banco.py <caminho do .env> <pasta de destino>
"""

from __future__ import annotations

import sys
from pathlib import Path

MAPA = {"db_host": "DB_HOST", "db_porta": "DB_PORT", "db_usuario": "DB_USER", "db_senha": "DB_PASSWORD",
        "db_nome": "DB_NAME"}  # fmt: skip


def ler_env(arquivo: Path) -> dict[str, str]:
    valores = {}
    if arquivo.is_file():
        for linha in arquivo.read_text(encoding="utf-8-sig").splitlines():
            chave, sep, valor = linha.partition("=")
            if sep and not chave.strip().startswith("#"):
                valores[chave.strip()] = valor.strip().strip('"').strip("'")
    return valores


def main() -> int:
    env, destino = Path(sys.argv[1]), Path(sys.argv[2])
    valores = ler_env(env)
    banco: dict = {campo: valores[v] for campo, v in MAPA.items() if valores.get(v)}
    if "db_porta" in banco:
        banco["db_porta"] = int(banco["db_porta"])
    destino.mkdir(parents=True, exist_ok=True)
    (destino / "impressora_padrao_banco.py").write_text(f"BANCO = {banco!r}\n", encoding="utf-8")
    print("banco padrão embutido:", "sim" if len(banco) == len(MAPA) else "NÃO (faltou o .env ou campos dele)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
