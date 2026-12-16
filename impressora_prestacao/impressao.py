"""Manda um PDF para a impressora pelo próprio Windows. Cópia de `recebimentos/impressao.py` (08/12/2026).

Não depende de nenhum programa de leitura de PDF: lê o PDF direto (pypdfium2), transforma cada página numa imagem e
manda pro driver da impressora pelo GDI do Windows, o mesmo caminho que qualquer programa usa por baixo. Só precisa
do driver da impressora instalado.

Não espera confirmação de que saiu papel. A regra de páginas (`regra_de_paginas`) é a rede de segurança antes do
envio: arquivo grande demais pode ser o arquivo errado.
"""

from __future__ import annotations

import contextlib
from pathlib import Path

DPI = 203


class ImpressoraIndisponivel(Exception):
    """Falhou ANTES de qualquer coisa chegar à impressora: dá para tentar outro arquivo sem risco de sair em dobro."""


class ImpressaoIncerta(Exception):
    """Falhou DEPOIS de o Windows aceitar o documento: pode ter saído (parte do) papel. Não tentar de novo sozinho."""


def regra_de_paginas(paginas: int | None, limite: int) -> tuple[bool, str | None]:
    if paginas is None:
        return False, "não deu para contar as páginas"
    if paginas > limite:
        return False, f"tem {paginas} páginas (limite {limite}): pode ser o arquivo errado"
    return True, None


def impressoras() -> list[str]:
    import win32print

    flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
    return sorted({p[2] for p in win32print.EnumPrinters(flags)}, key=str.lower)


def impressora_padrao() -> str | None:
    import win32print

    try:
        return win32print.GetDefaultPrinter()
    except Exception:  # noqa: BLE001
        return None


def _escolher(nome: str | None) -> str:
    """Erro do Windows ao listar as impressoras vira `ImpressoraIndisponivel` (nada foi enviado ainda)."""
    if nome:
        try:
            instaladas = impressoras()
        except Exception as e:  # noqa: BLE001 - pywintypes.error e afins
            raise ImpressoraIndisponivel(f"Não deu para listar as impressoras: {type(e).__name__}") from e
        if nome not in instaladas:
            raise ImpressoraIndisponivel(f"A impressora '{nome}' não está instalada nesta máquina.")
        return nome
    padrao = impressora_padrao()
    if not padrao:
        raise ImpressoraIndisponivel("Não há impressora padrão nesta máquina: escolha uma nas Configurações.")
    return padrao


def imprimir_imagens(imagens: list, nome_documento: str, impressora: str | None) -> None:
    import win32con
    import win32ui
    from PIL import ImageWin

    nome = _escolher(impressora)
    try:
        dc = win32ui.CreateDC()
        dc.CreatePrinterDC(nome)
    except Exception as e:
        raise ImpressoraIndisponivel(f"Não deu para preparar a impressora '{nome}': {e}") from e
    try:
        largura_pag = dc.GetDeviceCaps(win32con.HORZRES)
        altura_pag = dc.GetDeviceCaps(win32con.VERTRES)
        dc.StartDoc(nome_documento)
    except Exception as e:
        dc.DeleteDC()
        raise ImpressoraIndisponivel(f"A impressora recusou o documento: {e}") from e
    try:
        for imagem in imagens:
            proporcao = min(largura_pag / imagem.width, altura_pag / imagem.height)
            largura, altura = int(imagem.width * proporcao), int(imagem.height * proporcao)
            dc.StartPage()
            ImageWin.Dib(imagem).draw(dc.GetHandleOutput(), (0, 0, largura, altura))
            dc.EndPage()
        dc.EndDoc()
    except Exception as e:
        with contextlib.suppress(Exception):
            dc.AbortDoc()
        raise ImpressaoIncerta(
            f"O envio à impressora falhou no meio ({e}). Confira na impressora o que saiu antes de reimprimir."
        ) from e
    finally:
        with contextlib.suppress(Exception):  # 11/12/2026: falha ao liberar o DC depois do EndDoc não é erro de envio
            dc.DeleteDC()


def imprimir(caminho: Path, impressora: str | None = None) -> None:
    """Só PDF. Todas as páginas são renderizadas ANTES de abrir o documento na impressora: um PDF corrompido falha
    como `ImpressoraIndisponivel` (nada enviado); só um erro já no envio vira `ImpressaoIncerta`."""
    if caminho.suffix.lower() != ".pdf":
        raise ImpressoraIndisponivel(f"Só sei imprimir PDF; recebi {caminho.suffix}.")
    try:
        import pypdfium2 as pdfium

        pdf = pdfium.PdfDocument(str(caminho))
        try:
            imagens = [pagina.render(scale=DPI / 72).to_pil() for pagina in pdf]
        finally:
            pdf.close()  # 11/12/2026: sem fechar, o Windows mantém o PDF preso até o coletor de lixo
    except Exception as e:
        raise ImpressoraIndisponivel(f"Não deu para ler o PDF: {type(e).__name__}") from e
    imprimir_imagens(imagens, caminho.name, impressora)


def pagina_de_teste(impressora: str | None = None) -> str:
    from datetime import datetime

    from PIL import Image, ImageDraw, ImageFont

    from impressora_prestacao import config

    imagem = Image.new("RGB", (1700, 2200), "white")
    desenho = ImageDraw.Draw(imagem)
    try:
        fonte = ImageFont.truetype("arial.ttf", 60)
        pequena = ImageFont.truetype("arial.ttf", 36)
    except OSError:
        fonte = pequena = ImageFont.load_default()
    nome = _escolher(impressora)
    desenho.text((150, 200), config.NOME_PROGRAMA, fill="black", font=fonte)
    desenho.text((150, 320), "Página de teste", fill="black", font=fonte)
    desenho.text((150, 460), f"Impressora: {nome}", fill="black", font=pequena)
    desenho.text((150, 520), f"Data: {datetime.now():%d/%m/%Y %H:%M}", fill="black", font=pequena)
    desenho.rectangle((150, 620, 1550, 640), fill="black")
    imprimir_imagens([imagem], "Página de teste", nome)
    return f"Página de teste enviada para '{nome}'."
