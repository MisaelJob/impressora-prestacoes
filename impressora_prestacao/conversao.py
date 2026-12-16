"""Converte a prestação em Word (.docx) para PDF. Cópia de `recebimentos/conversao.py` (08/12/2026; duas camadas
desde 14/12/2026).

Duas camadas (decisão do Misael, 14/12/2026): primeiro o **dxpdf** (biblioteca que desenha o .docx sem o Word); se
ele falhar, o **Word** instalado na máquina. Só quando as duas falham a conversão conta como tentativa perdida. O
dxpdf não desenha controle de alterações: .docx com alterações vai direto para o Word. Motivo e testes:
`recebimentos/conversao.py`.

- Cada camada roda **num processo separado, com limite de tempo** (o próprio programa chamado com `ARGUMENTO_DXPDF`
  ou `ARGUMENTO`): uma chamada travada não dá para interromper de dentro do mesmo processo. No Word, passou do limite,
  encerra só o Word que ele abriu (pelo PID), nunca o Word da pessoa.
- Word: "Salvar como PDF" (`ExportAsFixedFormat`), que existe desde o Word 2010. Não pede a contagem de páginas ao
  Word (com o Word escondido ela trava): as páginas são contadas no PDF gerado. Instância própria, escondida, sem
  avisos, com macros desligadas e o arquivo aberto só para leitura.
"""

from __future__ import annotations

import contextlib
import logging
import os
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

log = logging.getLogger(__name__)

LIMITE_SEGUNDOS = 60
LIMITE_SEGUNDOS_DXPDF = 30
TENTATIVAS_WORD = 3
_FORMATO_PDF = 17  # wdExportFormatPDF
_SEM_JANELA = 0x08000000  # CREATE_NO_WINDOW
ARGUMENTO = "--converter-word"  # o programa chamado com isto só converte pelo Word (processo filho)
ARGUMENTO_DXPDF = "--converter-dxpdf"  # o programa chamado com isto só converte pelo dxpdf (processo filho)


class ConversaoFalhou(Exception):
    pass


def pdf_convertido_de(docx: Path) -> Path:
    return docx.with_name(f"{docx.stem}.convertido.pdf")


def _comando_filho(argumento: str, *resto: str) -> list[str]:
    if getattr(sys, "frozen", False):  # programa empacotado: o próprio .exe
        return [sys.executable, argumento, *resto]
    return [sys.executable, "-m", "impressora_prestacao", argumento, *resto]


def word_para_pdf(docx: Path, limite_segundos: int = LIMITE_SEGUNDOS) -> Path:
    """PDF do .docx (reaproveita um já convertido, se for mais novo que o .docx): dxpdf e, se falhar, Word.
    As duas falharam → `ConversaoFalhou` com o motivo de cada uma."""
    destino = pdf_convertido_de(docx)
    if destino.is_file() and destino.stat().st_mtime >= docx.stat().st_mtime:
        return destino
    parcial = destino.with_name(f"{docx.stem}.convertendo.pdf")
    falhas: list[str] = []
    for nome, camada in (("dxpdf", _pelo_dxpdf), ("Word", _pelo_word)):
        parcial.unlink(missing_ok=True)
        try:
            camada(docx, parcial, limite_segundos)
            os.replace(parcial, destino)
            log.info("convertido pelo %s: %s", nome, docx.name)
            return destino
        except ConversaoFalhou as e:
            falhas.append(f"{nome}: {e}")
            log.warning("%s não converteu %s: %s", nome, docx.name, e)
        finally:
            parcial.unlink(missing_ok=True)
    raise ConversaoFalhou("nem o dxpdf nem o Word converteram o arquivo. " + " | ".join(falhas))


def tem_controle_de_alteracoes(docx: Path) -> bool:
    """Inserção ou exclusão marcada (controle de alterações): o dxpdf não desenha, só o Word."""
    try:
        with zipfile.ZipFile(docx) as z:
            xml = z.read("word/document.xml")
    except (OSError, KeyError, zipfile.BadZipFile):
        return False  # não deu para ler: o próprio dxpdf diz o erro
    return b"<w:ins " in xml or b"<w:del " in xml


def _arquivo_temporario(sufixo: str) -> str:
    fd, caminho = tempfile.mkstemp(prefix="impressora-conversao-", suffix=sufixo)
    os.close(fd)
    return caminho


def _detalhe(r: subprocess.CompletedProcess, arquivo_erro: str) -> str:
    detalhe = Path(arquivo_erro).read_text(encoding="utf-8", errors="replace").strip()
    if not detalhe:
        detalhe = ((r.stderr or r.stdout or "").strip().splitlines() or [f"código {r.returncode}"])[-1]
    return detalhe


def _rodar_filho(comando: list[str], limite_segundos: int) -> subprocess.CompletedProcess:
    return subprocess.run(comando, capture_output=True, text=True, timeout=limite_segundos, creationflags=_SEM_JANELA)


def _pelo_dxpdf(docx: Path, pdf: Path, limite_segundos: int) -> None:
    if tem_controle_de_alteracoes(docx):
        raise ConversaoFalhou("o .docx tem controle de alterações, que o dxpdf não mostra")
    limite = min(limite_segundos, LIMITE_SEGUNDOS_DXPDF)
    arquivo_erro = _arquivo_temporario(".err")
    try:
        try:
            r = _rodar_filho(_comando_filho(ARGUMENTO_DXPDF, str(docx), str(pdf), arquivo_erro), limite)
        except subprocess.TimeoutExpired as e:
            raise ConversaoFalhou(f"não terminou em {limite} s") from e
        if r.returncode != 0 or not pdf.is_file():
            raise ConversaoFalhou(_detalhe(r, arquivo_erro))
    finally:
        Path(arquivo_erro).unlink(missing_ok=True)


def _pelo_word(docx: Path, pdf: Path, limite_segundos: int) -> None:
    arquivo_pid, arquivo_erro = _arquivo_temporario(".pid"), _arquivo_temporario(".err")
    try:
        try:
            r = _rodar_filho(_comando_filho(ARGUMENTO, str(docx), str(pdf), arquivo_pid, arquivo_erro), limite_segundos)
        except subprocess.TimeoutExpired as e:
            _encerrar_word_do_filho(Path(arquivo_pid))
            raise ConversaoFalhou(f"o Word não converteu o arquivo em {limite_segundos} s (encerrado)") from e
        if r.returncode != 0 or not pdf.is_file():
            _encerrar_word_do_filho(Path(arquivo_pid))
            raise ConversaoFalhou(f"o Word não converteu o arquivo: {_detalhe(r, arquivo_erro)}")
    finally:
        Path(arquivo_pid).unlink(missing_ok=True)
        Path(arquivo_erro).unlink(missing_ok=True)


def _encerrar_word_do_filho(arquivo_pid: Path) -> None:
    """Encerra só o Word que o processo filho abriu, e só se o PID ainda for mesmo um WINWORD.EXE."""
    try:
        pid = int(arquivo_pid.read_text().strip())
    except (OSError, ValueError):
        return
    import win32api
    import win32con
    import win32process

    try:
        processo = win32api.OpenProcess(win32con.PROCESS_TERMINATE | win32con.PROCESS_QUERY_INFORMATION, False, pid)
    except Exception:  # noqa: BLE001 - já terminou
        return
    try:
        if Path(win32process.GetModuleFileNameEx(processo, 0)).name.upper() == "WINWORD.EXE":
            win32api.TerminateProcess(processo, 1)
    except Exception:  # noqa: BLE001
        pass
    finally:
        win32api.CloseHandle(processo)


def _anotar_pid_do_word(word, arquivo_pid: Path) -> None:
    import win32gui
    import win32process

    marca = f"impressora-conversao-{os.getpid()}"
    word.Caption = marca
    janela = win32gui.FindWindow("OpusApp", marca)
    if janela:
        arquivo_pid.write_text(str(win32process.GetWindowThreadProcessId(janela)[1]))


def converter_no_word(docx: Path, pdf: Path, arquivo_pid: Path) -> None:
    """Roda no processo filho."""
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    try:
        word = win32com.client.DispatchEx("Word.Application")
    except Exception as e:  # noqa: BLE001
        raise ConversaoFalhou(f"o Microsoft Word não abriu (está instalado?): {e}") from e
    caiu = True
    try:
        with contextlib.suppress(Exception):  # sem PID, só não dá para encerrar o Word se travar
            _anotar_pid_do_word(word, arquivo_pid)
        word.Visible = False
        word.DisplayAlerts = 0
        word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        doc = word.Documents.Open(str(docx), False, True, False)  # FileName, ConfirmConversions, ReadOnly, AddToRecent
        if doc is None:
            raise ConversaoFalhou("o Word não abriu o arquivo")
        try:
            doc.ExportAsFixedFormat(str(pdf), _FORMATO_PDF)
        finally:
            doc.Close(0)
        caiu = False
    finally:
        try:
            word.Quit(0)
        except Exception:  # noqa: BLE001
            # Word que travou no meio já morreu: o Quit falha com AttributeError e escondia o erro real (14/12/2026)
            if not caiu:
                raise


def principal_filho(argumentos: list[str]) -> int:
    """Entrada do processo filho: <docx> <pdf> <arquivo_pid> <arquivo_erro>."""
    docx, pdf, arquivo_pid, arquivo_erro = (Path(a) for a in argumentos[:4])
    try:
        converter_no_word(docx, pdf, arquivo_pid)
        return 0
    except Exception as e:  # noqa: BLE001
        arquivo_erro.write_text(str(e) or type(e).__name__, encoding="utf-8")
        return 1


def converter_no_dxpdf(docx: Path, pdf: Path) -> None:
    """Roda no processo filho. Confere que saiu um PDF com páginas (um PDF vazio não pode passar como convertido)."""
    import dxpdf
    import pypdfium2

    dxpdf.convert_file(str(docx), str(pdf))
    documento = pypdfium2.PdfDocument(str(pdf))
    try:
        paginas = len(documento)
    finally:
        documento.close()
    if paginas < 1:
        pdf.unlink(missing_ok=True)
        raise ConversaoFalhou("o dxpdf gerou um PDF sem páginas")


def principal_filho_dxpdf(argumentos: list[str]) -> int:
    """Entrada do processo filho do dxpdf: <docx> <pdf> <arquivo_erro>."""
    docx, pdf, arquivo_erro = (Path(a) for a in argumentos[:3])
    try:
        converter_no_dxpdf(docx, pdf)
        return 0
    except Exception as e:  # noqa: BLE001
        arquivo_erro.write_text(str(e) or type(e).__name__, encoding="utf-8")
        return 1
