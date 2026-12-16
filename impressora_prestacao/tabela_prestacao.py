"""Lê a tabela de cálculo da prestação de contas (coluna "Discriminação") e devolve os valores de cada etapa.

Vocabulário (Misael, 18/11/2026; levantado nas 111 prestações de out e nov/2026): cada linha da tabela vira um item
das 4 etapas — valor do processo → (depositado, que vem do extrato) → proveito → honorários → repasse. Os nomes
variam muito ("Valor levantado no alvará", "Valor líquido recebido", "Valor do depósito"...); todo valor de
entrada escrito na prestação é o **valor do processo** — o valor depositado vem só do registro dos extratos.

Só sugere: o painel mostra e o financeiro corrige. Prestação com mais de uma tabela de cálculo com entradas
diferentes (uma por depósito) não é lida (devolve vazio), para não misturar.
"""

from __future__ import annotations

import re
import unicodedata
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# ordem importa: a primeira regra que casar decide (ex.: "honorários do contador" antes de "honorários")
REGRAS = (
    ("pago_direto", r"FGTS|INSS"),
    ("sucumbencia", r"SUCUMB|ART\.? ?523"),
    ("custas", r"CUSTAS"),
    ("terceirizados", r"CONTADOR|PERITO"),
    ("outros_descontos", r"CONTRATACAO ?#|OUTRA CONTRATACAO"),
    ("proveito", r"PROVEITO|BASE DO EXITO|BASE DE CALCULO|PERTENCENTE AO CLIENTE"),
    ("exito", r"EXITO|HONORARIOS CONTRATUAIS"),
    ("repasse", r"REPASS"),
    ("processo", r"RECEBID|LEVANTAD|DEPOSITO|ALVARA|TOTAL PAGO"),
)


def normalizar(texto: str) -> str:
    texto = (texto or "").replace("−", "-").replace("–", "-").replace("—", "-")
    texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode().upper()
    return re.sub(r"\s+", " ", texto).strip()


def classificar(rotulo: str) -> str | None:
    r = normalizar(rotulo)
    return next((nome for nome, padrao in REGRAS if re.search(padrao, r)), None)


def _valor(texto: str) -> float | None:
    # 25/11/2026: também sem o ponto do milhar ("1567,80"); antes achava "567,80" dentro dele (caso real do Laécio
    # Stênio Monção: repasse lido como R$ 567,80)
    m = re.search(r"(?<![\d.,])((?:\d{1,3}(?:\.\d{3})+|\d+),\d{2})(?!\d)", texto or "")
    return float(m.group(1).replace(".", "").replace(",", ".")) if m else None


def _pct(texto: str) -> float | None:
    m = re.search(r"(\d{1,2}(?:,\d+)?)\s*%", texto or "")
    return float(m.group(1).replace(",", ".")) if m else None


def _tabelas_docx(caminho: Path) -> list[list[list[str]]]:
    with zipfile.ZipFile(caminho) as z:
        raiz = ET.fromstring(z.read("word/document.xml"))
    tabelas = []
    for tbl in raiz.iter(f"{_W}tbl"):
        linhas = []
        for tr in tbl.findall(f"{_W}tr"):
            celulas = []
            for tc in tr.findall(f"{_W}tc"):  # só os parágrafos diretos: tabela aninhada é lida como tabela própria
                texto = " ".join("".join(t.text or "" for t in p.iter(f"{_W}t")) for p in tc.findall(f"{_W}p"))
                celulas.append(re.sub(r"\s+", " ", texto).strip())
            linhas.append(celulas)
        tabelas.append(linhas)
    return tabelas


def _tabelas_pdf(caminho: Path) -> list[list[list[str]]]:
    import pdfplumber

    tabelas = []
    with pdfplumber.open(caminho) as pdf:
        for pagina in pdf.pages:
            for t in pagina.extract_tables():
                tabelas.append([[re.sub(r"\s+", " ", c or "").strip() for c in linha] for linha in t])
    return tabelas


def tabelas(caminho: Path) -> list[list[list[str]]]:
    sufixo = Path(caminho).suffix.lower()
    if sufixo == ".docx":
        return _tabelas_docx(Path(caminho))
    if sufixo == ".pdf":
        return _tabelas_pdf(Path(caminho))
    return []


def linhas_de_calculo(tabs: list[list[list[str]]]) -> list[dict] | None:
    """As linhas da tabela de cálculo (a de "Discriminação" com mais linhas). None se não houver, ou se houver
    tabelas de cálculo com valores de entrada diferentes (uma por depósito)."""
    calculo = [t for t in tabs if any("DISCRIMIN" in normalizar(c) for linha in t for c in linha)]
    if not calculo:
        return None
    lidas = [_linhas(t) for t in calculo]
    entradas = {next((i["valor"] for i in ls if i["item"] == "processo" and i["valor"]), None) for ls in lidas}
    if len(entradas - {None}) > 1:
        return None
    return max(lidas, key=len)


def _linhas(tabela: list[list[str]]) -> list[dict]:
    saida = []
    for linha in tabela:
        celulas = [c for c in linha if c and not re.fullmatch(r"[A-Z]", c)]  # tira a coluna da letra (A, B, C)
        if len(celulas) < 2 or "DISCRIMIN" in normalizar(celulas[0]):
            continue
        rotulo, texto_valor = celulas[0], celulas[-1]
        valor = _valor(texto_valor)
        saida.append({
            "rotulo": rotulo, "item": classificar(rotulo), "valor": valor,
            "pct": _pct(texto_valor) if valor is None else _pct(rotulo),
        })  # fmt: skip
    return saida


def valores(linhas: list[dict]) -> dict:
    """Campos da ficha a partir das linhas. Item ausente fica fora (não vira zero)."""

    def com_valor(item):
        return [i for i in linhas if i["item"] == item and i["valor"] is not None]

    campos: dict = {}
    if processo := com_valor("processo"):
        campos["valor_processo"] = processo[0]["valor"]
    if suc := com_valor("sucumbencia"):
        campos["valor_hon_sucumbencia"] = suc[-1]["valor"]  # a última linha é o total (com compensação e art. 523)
    for item, campo in (("custas", "valor_custas"), ("pago_direto", "valor_pago_direto"),
                        ("outros_descontos", "valor_outros_descontos")):  # fmt: skip
        if achados := com_valor(item):
            campos[campo] = round(sum(i["valor"] for i in achados), 2)
    if terc := com_valor("terceirizados"):
        campos["valor_terceirizados"] = round(sum(i["valor"] for i in terc), 2)
        pcts = [i["pct"] for i in terc if i["pct"]]
        if pcts:
            campos["pct_terceirizados"] = round(sum(pcts), 4)
    if proveito := com_valor("proveito"):
        campos["valor_proveito"] = proveito[-1]["valor"]
    if exito := com_valor("exito"):
        campos["valor_hon_exito"] = exito[-1]["valor"]
    pct = next((i["pct"] for i in linhas if i["item"] == "exito" and i["pct"]), None)
    if pct:
        campos["pct_exito"] = pct
    if repasse := com_valor("repasse"):
        campos["valor_repasse"] = repasse[-1]["valor"]
    return campos


def ler(caminho) -> dict:
    """Campos da ficha lidos da tabela de cálculo do arquivo; {} se não houver tabela legível."""
    try:
        linhas = linhas_de_calculo(tabelas(Path(caminho)))
    except (OSError, zipfile.BadZipFile, ET.ParseError, ValueError):
        return {}
    return valores(linhas) if linhas else {}
