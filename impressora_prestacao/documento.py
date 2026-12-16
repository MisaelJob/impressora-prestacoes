"""Leitura do arquivo da prestação: texto, número de páginas e o valor do processo.

Cópia das partes de `recebimentos/texto.py` e `recebimentos/ficha.py` (08/12/2026) que a impressão usa: o
texto vai para o classificador; o valor do processo serve para reconhecer a mesma prestação anexada em mais de uma
tarefa do caso (Word numa, PDF na outra) e não imprimi-la duas vezes.
"""

from __future__ import annotations

import html
import re
import zipfile
from pathlib import Path

from impressora_prestacao import tabela_prestacao


def _docx(caminho: Path) -> str:
    with zipfile.ZipFile(caminho) as z:
        xml = z.read("word/document.xml").decode("utf-8", errors="replace")
    xml = re.sub(r"</w:p>", "\n", xml)
    xml = re.sub(r"</w:tr>", "\n", xml)
    xml = re.sub(r"<w:tab/>", "\t", xml)
    return html.unescape(re.sub(r"<[^>]+>", "", xml))


def _pdf(caminho: Path) -> str:
    import pdfplumber

    with pdfplumber.open(caminho) as doc:
        return "\n".join(pagina.extract_text() or "" for pagina in doc.pages)


def extrair(caminho: Path) -> str:
    """Texto do arquivo, ou "" se a extensão não é suportada (imagem etc.) ou a leitura falhar."""
    sufixo = caminho.suffix.lower()
    try:
        if sufixo == ".pdf":
            return _pdf(caminho)
        if sufixo == ".docx":
            return _docx(caminho)
    except Exception:  # noqa: BLE001 - arquivo corrompido, PDF escaneado: trata como "sem texto"
        return ""
    return ""


def numero_de_paginas(caminho: Path) -> int | None:
    """Páginas do PDF; None para outro formato."""
    if caminho.suffix.lower() != ".pdf":
        return None
    import pdfplumber

    with pdfplumber.open(caminho) as doc:
        return len(doc.pages)


def normalizar(texto: str) -> str:
    trocas = str.maketrans("ÃÁÀÂÇÉÊÍÓÔÕÚ", "AAAACEEIOOOU")
    return texto.upper().translate(trocas)


# ------------------------------------------------------------------ valor do processo (texto corrido)
_ROTULO_ENTRADA = r"VALOR (?:LEVANTADO|RECEBIDO)|VALOR TOTAL DO DEPOSITO"
_REAIS = re.compile(r"(?<![\d,.])((?:\d{1,3}(?:\.\d{3})+|\d+),\d{2})(?!\d|\s*%)")
_SO_VALOR = re.compile(r"\s*(?:R\$\s*)?((?:\d{1,3}(?:\.\d{3})+|\d+),\d{2})\s*$")
_NAO_INCIDE = re.compile(r"NAO INCIDE")
_ALCANCE = 120


def _reais(texto: str) -> float:
    return float(texto.replace(".", "").replace(",", "."))


def _valor_da_linha(linha: str, rotulo: str, seguinte: str = "") -> float | None:
    for m in re.finditer(rotulo, linha):
        resto = linha[m.end() : m.end() + _ALCANCE]
        if _NAO_INCIDE.match(resto.lstrip(" :-")):
            return 0.0
        v = _REAIS.search(resto)
        if v:
            return _reais(v.group(1))
        if s := _SO_VALOR.match(seguinte):
            return _reais(s.group(1))
    return None


def _valor_no_texto(texto: str) -> float | None:
    linhas = normalizar(texto or "").splitlines()
    for i, linha in enumerate(linhas):
        v = _valor_da_linha(linha, _ROTULO_ENTRADA, linhas[i + 1] if i + 1 < len(linhas) else "")
        if v is not None:
            return v
    return None


def valor_do_processo(caminho: Path) -> float | None:
    """O valor de entrada escrito na prestação: a tabela de cálculo; sem ela, o texto corrido. None se não achar."""
    try:
        valor = tabela_prestacao.ler(caminho).get("valor_processo")
        if valor is None:
            valor = _valor_no_texto(extrair(caminho))
    except Exception:  # noqa: BLE001 - documento ilegível: sem valor
        return None
    return valor or None


def mesmo_valor(a: float | None, b: float | None) -> bool:
    """Diferença de até 1 centavo."""
    return a is not None and b is not None and abs(round(a * 100) - round(b * 100)) <= 1
