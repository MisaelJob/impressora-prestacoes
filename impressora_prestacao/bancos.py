"""Acha sozinho a pasta BANCOS dos extratos Excel (18/12/2026), para o aviso das prestações a pagar não depender de a
pessoa colar o caminho.

Onde procura: nas pastas sincronizadas pelo OneDrive nesta máquina (as do registro do Windows, via `link_web`, mais
as variáveis `OneDrive*`), só listando pastas (nenhum arquivo é aberto nem baixado). Há várias pastas chamadas BANCOS
(antigas, cópias): vale a que tem a estrutura dos extratos de hoje, `BANCOS\\<BANCO>\\<ANO>`, com pasta de banco
conhecida (BANRISUL, BB, ITAU, CAIXA, BRADESCO) e subpasta de ano; entre elas, a de mais bancos e depois a de ano mais
recente. Não achando, devolve None e o aviso segue sem o extrato.
"""

from __future__ import annotations

import logging
import os
import time
from pathlib import Path

log = logging.getLogger("impressora")

NOME = "BANCOS"
BANCOS_CONHECIDOS = frozenset({"BANRISUL", "BB", "ITAU", "CAIXA", "BRADESCO"})
MINIMO_DE_BANCOS = 2  # uma pasta com um banco só pode ser outra coisa
PROFUNDIDADE = 8  # níveis abaixo de cada raiz (no caso conhecido, 5 a partir da raiz do OneDrive)
LIMITE_DE_PASTAS = 30000  # por busca: o OneDrive de um escritório tem milhares, não centenas de milhares
PRAZO_S = 20.0


def raizes_padrao() -> list[Path]:
    """Pastas sincronizadas do OneDrive desta máquina, sem repetir e sem pasta dentro de outra já incluída."""
    from impressora_prestacao import link_web

    achadas: list[Path] = []
    for pasta, _remoto in link_web.montagens():
        achadas.append(Path(str(pasta)))
    for variavel in ("OneDrive", "OneDriveCommercial", "OneDriveConsumer"):
        if os.environ.get(variavel):
            achadas.append(Path(os.environ[variavel]))
    unicas: list[Path] = []
    for p in sorted({p for p in achadas if p.is_dir()}, key=lambda p: len(p.parts)):
        if not any(p == u or u in p.parents for u in unicas):
            unicas.append(p)
    return unicas


def _subpastas(pasta: Path) -> list[os.DirEntry]:
    try:
        with os.scandir(pasta) as itens:
            return [e for e in itens if _e_pasta(e)]
    except OSError:
        return []


def _e_pasta(entrada: os.DirEntry) -> bool:
    try:
        return entrada.is_dir(follow_symlinks=False)
    except OSError:
        return False


def pontuar(pasta: Path) -> tuple[int, int] | None:
    """(quantos bancos conhecidos têm subpasta de ano, ano mais recente), ou None se não for a pasta dos extratos."""
    bancos = 0
    ano_maior = 0
    for banco in _subpastas(pasta):
        if banco.name.upper() not in BANCOS_CONHECIDOS:
            continue
        anos = [int(a.name) for a in _subpastas(Path(banco.path)) if a.name.isdigit() and len(a.name) == 4]
        if anos:
            bancos += 1
            ano_maior = max(ano_maior, *anos)
    return (bancos, ano_maior) if bancos >= MINIMO_DE_BANCOS else None


def achar(raizes: list[Path] | None = None, prazo_s: float = PRAZO_S, limite: int = LIMITE_DE_PASTAS) -> Path | None:
    """A pasta BANCOS dos extratos, ou None. `raizes`: onde procurar (padrão: as do OneDrive desta máquina)."""
    raizes = raizes_padrao() if raizes is None else [Path(r) for r in raizes]
    fim = time.monotonic() + prazo_s
    vistas = 0
    candidatas: list[tuple[tuple[int, int], Path]] = []
    for raiz in raizes:
        nivel = [raiz]
        for _ in range(PROFUNDIDADE):
            proximo: list[Path] = []
            for pasta in nivel:
                for entrada in _subpastas(pasta):
                    vistas += 1
                    if vistas > limite or time.monotonic() > fim:
                        log.info("busca da pasta BANCOS interrompida (%d pastas vistas)", vistas)
                        return _melhor(candidatas)
                    caminho = Path(entrada.path)
                    if entrada.name.upper() == NOME:  # não desce dentro: ali dentro são os bancos
                        pontos = pontuar(caminho)
                        if pontos:
                            candidatas.append((pontos, caminho))
                    else:
                        proximo.append(caminho)
            nivel = proximo
            if not nivel:
                break
    return _melhor(candidatas)


def _melhor(candidatas: list[tuple[tuple[int, int], Path]]) -> Path | None:
    if not candidatas:
        return None
    pontos, pasta = max(candidatas, key=lambda c: c[0])
    log.info("pasta BANCOS achada sozinha: %s (%d bancos, ano %d)", pasta, *pontos)
    return pasta
