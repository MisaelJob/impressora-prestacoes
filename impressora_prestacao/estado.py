"""Banco de controle local (SQLite): os anexos já vistos, as prestações (grupos) e o que aconteceu com cada uma.

- `anexos`: cada arquivo anexado no eGarra que a rotina pegou (baixou ou tentou baixar) e o veredito do conteúdo.
- `grupos`: uma prestação a imprimir. Equivale à linha do painel do projeto: uma por tarefa; o anexo de parcela vai
  para o grupo do mesmo caso. Guarda o PDF e o Word anexados e a decisão da impressão (`estado`).
- `cursores`: até onde cada fonte (encerramento, andamento, parcela, caso) já foi lida.
"""

from __future__ import annotations

import sqlite3
from contextlib import closing
from datetime import datetime

from impressora_prestacao import config

# estados do grupo (a "coluna 1" do projeto)
FEITA = "feita"  # impressa (ou a mesma prestação já tinha sido impressa)
SINALIZADA = "sinalizada"  # não imprimiu sozinha: imprimir à mão (motivo na tela)
NOVA_TENTATIVA = "nova_tentativa"  # o Word não converteu; tenta de novo na próxima rodada
CONFERIR = "conferir_impressora"  # o envio falhou no meio: pode ter saído papel; nunca repete sozinho
ENVIANDO = "enviando"  # gravado logo antes do envio: se a rotina cair no meio, vira CONFERIR (nunca reimprime)
REDECIDIR = (None, NOVA_TENTATIVA, SINALIZADA)  # um anexo novo (ex.: o PDF) reabre a decisão

# situação do anexo
BAIXANDO_ERRO = "erro_download"  # tenta de novo com espera crescente
DESISTIU = "desistiu"  # 7 dias sem baixar
NAO_E = "nao_e"
DUVIDA = "duvida"
PRESTACAO = "prestacao"

SCHEMA = """
CREATE TABLE IF NOT EXISTS anexos (
    arquivo TEXT PRIMARY KEY,         -- nome do arquivo no eGarra (único)
    fonte TEXT NOT NULL,              -- encerramento | andamento | parcela
    tabela TEXT NOT NULL,
    id_tarefa INTEGER,
    id_parcela INTEGER,
    id_caso INTEGER,
    contratante TEXT,
    nome_original TEXT,
    dt_cadastro TEXT,
    caminho TEXT,                     -- arquivo baixado
    situacao TEXT,
    motivo TEXT,
    grupo INTEGER,
    tentativas INTEGER NOT NULL DEFAULT 0,
    primeira_falha TEXT,
    proxima_em TEXT,
    visto_em TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS grupos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    id_tarefa INTEGER,
    id_caso INTEGER,
    contratante TEXT,
    pdf TEXT,
    word TEXT,
    estado TEXT,
    motivo TEXT,
    arquivo_impressao TEXT,
    paginas INTEGER,
    tentativas_word INTEGER NOT NULL DEFAULT 0,
    valor_processo REAL,
    criado_em TEXT NOT NULL,
    decidido_em TEXT,
    impresso_em TEXT
);
CREATE TABLE IF NOT EXISTS cursores (fonte TEXT PRIMARY KEY, valor TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS valores (chave TEXT PRIMARY KEY, valor TEXT);
CREATE INDEX IF NOT EXISTS grupos_caso ON grupos(id_caso);
CREATE INDEX IF NOT EXISTS grupos_tarefa ON grupos(id_tarefa);
"""


def agora() -> str:
    return datetime.now().replace(microsecond=0).isoformat(sep=" ")


def conectar(caminho=None) -> sqlite3.Connection:
    con = sqlite3.connect(str(caminho or config.pasta_dados() / "controle.sqlite3"), timeout=30)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA journal_mode=WAL")
    con.executescript(SCHEMA)
    return con


def cursor_ler(con, fonte: str, padrao: str) -> str:
    r = con.execute("SELECT valor FROM cursores WHERE fonte=?", (fonte,)).fetchone()
    return max(r["valor"], padrao) if r else padrao


def cursor_avancar(con, fonte: str, valor: str) -> None:
    con.execute(
        "INSERT INTO cursores(fonte, valor) VALUES(?, ?) "
        "ON CONFLICT(fonte) DO UPDATE SET valor=MAX(valor, excluded.valor)",
        (fonte, valor),
    )
    con.commit()


def zerar_cursores(con) -> None:
    con.execute("DELETE FROM cursores")
    con.commit()


def valor_ler(con, chave: str, padrao: str | None = None) -> str | None:
    r = con.execute("SELECT valor FROM valores WHERE chave=?", (chave,)).fetchone()
    return r["valor"] if r else padrao


def valor_gravar(con, chave: str, valor: str | None) -> None:
    con.execute(
        "INSERT INTO valores(chave, valor) VALUES(?, ?) ON CONFLICT(chave) DO UPDATE SET valor=excluded.valor",
        (chave, valor),
    )
    con.commit()


def ler_grupo(con, id_grupo: int) -> dict | None:
    r = con.execute("SELECT * FROM grupos WHERE id=?", (id_grupo,)).fetchone()
    return dict(r) if r else None


def lista_para_tela(limite: int = 300) -> list[dict]:
    """O que a tela mostra: prestações (grupos), anexos em dúvida e anexos que não baixaram, mais novos primeiro."""
    with closing(conectar()) as con:
        grupos = [
            {"tipo": "grupo", **dict(r)}
            for r in con.execute(
                "SELECT * FROM grupos ORDER BY COALESCE(decidido_em, criado_em) DESC LIMIT ?", (limite,)
            )
        ]
        anexos = [
            {"tipo": "anexo", **dict(r)}
            for r in con.execute(
                "SELECT * FROM anexos WHERE situacao IN (?, ?, ?) ORDER BY visto_em DESC LIMIT ?",
                (DUVIDA, BAIXANDO_ERRO, DESISTIU, limite),
            )
        ]
    return sorted(grupos + anexos, key=lambda x: x.get("decidido_em") or x.get("criado_em") or x.get("visto_em") or "",
                  reverse=True)  # fmt: skip
