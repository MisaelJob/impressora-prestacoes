"""Envia um e-mail pela conta Outlook de quem está usando, sem configurar nada no programa. Dois caminhos (`via`):

- `"web"` (padrão): Outlook na web, o mesmo do "novo Outlook", pelo Edge do programa (`email_web.py`).
- `"classico"`: o **Outlook clássico** instalado (o que vem no Microsoft 365/Office), por automação do Windows. O
  "novo Outlook" não deixa outro programa enviar por ele: para quem usa o novo, o caminho é o `"web"`.

Nos dois:
- Roda num **processo separado com limite de tempo** (como a conversão do Word): se o Outlook travar ou abrir uma
  janela de confirmação, o programa não fica preso. No tempo esgotado o Outlook da pessoa **não** é encerrado, e o
  envio fica como incerto ("confira em Itens Enviados"): pode ter saído.
- Depois do `Send`, pede o envio da Caixa de Saída e espera ela esvaziar, porque o Outlook aberto só para enviar pode
  fechar antes de mandar.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import time
from pathlib import Path

LIMITE_SEGUNDOS = 240  # inclui abrir o Outlook, se estiver fechado
ESPERA_ABRIR = 120
ARGUMENTO = "--enviar-email"
_SEM_JANELA = 0x08000000
_CAIXA_DE_SAIDA = 4  # olFolderOutbox


class EnvioFalhou(Exception):
    pass


def _comando(arquivo: str) -> list[str]:
    if getattr(sys, "frozen", False):
        return [sys.executable, ARGUMENTO, arquivo]
    return [sys.executable, "-m", "impressora_prestacao", ARGUMENTO, arquivo]


VIAS = {"web": "Outlook na web", "classico": "Outlook clássico"}


def enviar(para: list[str], assunto: str, html: str, via: str = "web", limite_segundos: int = LIMITE_SEGUNDOS) -> None:
    if via not in VIAS:
        raise EnvioFalhou(f"forma de envio desconhecida: {via}")
    fd, arquivo = tempfile.mkstemp(prefix="impressora-email-", suffix=".json")
    os.close(fd)
    erro = arquivo + ".erro"
    Path(arquivo).write_text(json.dumps({"para": para, "assunto": assunto, "html": html, "erro": erro, "via": via}),
                             encoding="utf-8")  # fmt: skip
    try:
        try:
            r = subprocess.run(_comando(arquivo), capture_output=True, text=True, timeout=limite_segundos,
                               creationflags=_SEM_JANELA)  # fmt: skip
        except subprocess.TimeoutExpired as e:
            raise EnvioFalhou(
                f"o {VIAS[via]} não respondeu em {limite_segundos} s; o e-mail pode ter saído: confira em Itens "
                "Enviados antes de enviar de novo"
            ) from e
        if r.returncode != 0:
            detalhe = Path(erro).read_text(encoding="utf-8", errors="replace").strip() if Path(erro).exists() else ""
            raise EnvioFalhou(detalhe or (r.stderr or "").strip()[-300:] or f"código {r.returncode}")
    finally:
        Path(arquivo).unlink(missing_ok=True)
        Path(erro).unlink(missing_ok=True)


def _enviar_no_outlook(para: list[str], assunto: str, html: str) -> None:
    import pythoncom

    pythoncom.CoInitialize()
    outlook = _outlook_aberto()
    if outlook is None:
        # 08/12/2026: aberto "escondido" pelo próprio Dispatch, o Outlook travou sem janela nenhuma (provável aviso ou
        # login que ninguém via). Aberto como se a pessoa clicasse, qualquer aviso aparece na tela.
        _abrir_outlook()
        fim = time.monotonic() + ESPERA_ABRIR
        while outlook is None and time.monotonic() < fim:
            time.sleep(3)
            outlook = _outlook_aberto()
        if outlook is None:
            raise EnvioFalhou(
                f"abri o Outlook, mas ele não ficou pronto em {ESPERA_ABRIR} s. Veja se ele está pedindo alguma "
                "coisa na tela e tente de novo"
            )
    mapi = outlook.GetNamespace("MAPI")
    mail = outlook.CreateItem(0)  # olMailItem
    mail.To = "; ".join(para)
    mail.Subject = assunto
    mail.HTMLBody = html
    mail.Send()
    try:
        mapi.SendAndReceive(False)
        saida = mapi.GetDefaultFolder(_CAIXA_DE_SAIDA)
        fim = time.monotonic() + 60
        while saida.Items.Count and time.monotonic() < fim:
            time.sleep(2)
    except Exception:  # noqa: BLE001 - o Send já foi aceito; esperar a Caixa de Saída é só garantia
        pass


def _outlook_aberto():
    """O Outlook que já está aberto nesta sessão, ou None."""
    import win32com.client

    try:
        return win32com.client.GetActiveObject("Outlook.Application")
    except Exception:  # noqa: BLE001
        return None


def caminho_do_outlook() -> str | None:
    """O OUTLOOK.EXE do Outlook clássico (registro "App Paths"), ou None se não estiver instalado."""
    import winreg

    for raiz in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(raiz, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE") as chave:
                caminho = winreg.QueryValue(chave, None)
                if caminho and Path(caminho.strip('"')).is_file():
                    return caminho.strip('"')
        except OSError:
            continue
    return None


def _abrir_outlook() -> None:
    caminho = caminho_do_outlook()
    if not caminho:
        raise EnvioFalhou(
            "o Outlook clássico não está instalado neste computador (o 'novo Outlook' não permite envio por outro "
            "programa)"
        )
    subprocess.Popen([caminho], close_fds=True)


def principal_filho(argumentos: list[str]) -> int:
    dados = json.loads(Path(argumentos[0]).read_text(encoding="utf-8"))
    try:
        if dados.get("via", "web") == "web":
            from impressora_prestacao import email_web

            email_web.enviar(dados["para"], dados["assunto"], dados["html"])
        else:
            _enviar_no_outlook(dados["para"], dados["assunto"], dados["html"])
        return 0
    except Exception as e:  # noqa: BLE001
        Path(dados["erro"]).write_text(str(e) or type(e).__name__, encoding="utf-8")
        return 1
