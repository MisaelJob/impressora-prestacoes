"""Integração com o Windows: uma cópia só aberta, iniciar com o Windows e o registro (log)."""

from __future__ import annotations

import contextlib
import logging
import sys
from logging.handlers import RotatingFileHandler
from pathlib import Path

from impressora_prestacao import config

CHAVE_RUN = r"Software\Microsoft\Windows\CurrentVersion\Run"
NOME_RUN = "ImpressoraPrestacoes"
_mutex = None


def uma_copia_so() -> bool:
    """True se esta é a única cópia aberta nesta sessão do Windows (duas cópias imprimiriam em dobro)."""
    global _mutex
    import win32api
    import win32event
    import winerror

    _mutex = win32event.CreateMutex(None, False, "Local\\ImpressoraPrestacoesGarrastazu")
    return win32api.GetLastError() != winerror.ERROR_ALREADY_EXISTS


def comando_de_inicio() -> str:
    if getattr(sys, "frozen", False):
        return f'"{sys.executable}" --minimizado'
    pythonw = Path(sys.executable).with_name("pythonw.exe")  # rodando pelo código (teste), sem o .exe
    return f'"{pythonw}" "{Path(__file__).resolve().with_name("__main__.py")}" --minimizado'


def inicia_com_windows() -> bool:
    import winreg

    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, CHAVE_RUN) as chave:
            winreg.QueryValueEx(chave, NOME_RUN)
            return True
    except OSError:
        return False


def definir_inicio_com_windows(ligar: bool) -> None:
    import winreg

    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, CHAVE_RUN, 0, winreg.KEY_SET_VALUE) as chave:
        if ligar:
            winreg.SetValueEx(chave, NOME_RUN, 0, winreg.REG_SZ, comando_de_inicio())
        else:
            with contextlib.suppress(FileNotFoundError):
                winreg.DeleteValue(chave, NOME_RUN)


def arquivo_de_registro() -> Path:
    return config.pasta_dados() / "registro.log"


def configurar_registro() -> None:
    raiz = logging.getLogger()
    raiz.setLevel(logging.INFO)
    manipulador = RotatingFileHandler(arquivo_de_registro(), maxBytes=2_000_000, backupCount=3, encoding="utf-8")
    manipulador.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s", "%d/%m/%Y %H:%M:%S"))
    raiz.addHandler(manipulador)
