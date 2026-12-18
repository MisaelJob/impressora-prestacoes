"""Endereço web (SharePoint/OneDrive) de um arquivo sincronizado pelo OneDrive nesta máquina (25/11/2026).

O OneDrive registra cada pasta sincronizada em `HKCU\\Software\\SyncEngines\\Providers\\OneDrive\\<id>`: `MountPoint`
(a pasta local) e `FullRemotePath` (o endereço dela no SharePoint; já inclui a subpasta quando a pasta local é um
atalho, ex.: "FINANCEIRO - FINANCEIRO" → `.../sites/FINANCEIRO/Shared Documents/FINANCEIRO`, conferido com o Misael
em 25/11/2026; `UrlNamespace` aponta só para a raiz da biblioteca e daria link quebrado). Aqui só se lê o registro.

Quem abre o link entra com o próprio login: só vê quem tem acesso à pasta no SharePoint. Fora do Windows, ou com o
arquivo fora de uma pasta sincronizada, não há link (None).
"""

from __future__ import annotations

import contextlib
import functools
import sys
from pathlib import PureWindowsPath
from urllib.parse import quote, unquote, urlsplit, urlunsplit

CHAVE = r"Software\SyncEngines\Providers\OneDrive"


@functools.cache
def montagens() -> tuple[tuple[PureWindowsPath, str], ...]:
    """(pasta local, endereço remoto) de cada pasta sincronizada, da mais funda para a mais rasa. Lido uma vez por
    processo (pasta nova sincronizada: reinicie o painel)."""
    if sys.platform != "win32":
        return ()
    import winreg

    achadas = []
    try:
        raiz = winreg.OpenKey(winreg.HKEY_CURRENT_USER, CHAVE)
    except OSError:
        return ()
    with raiz:
        for i in range(winreg.QueryInfoKey(raiz)[0]):
            try:
                with winreg.OpenKey(raiz, winreg.EnumKey(raiz, i)) as chave:
                    valores = {}
                    for nome in ("MountPoint", "FullRemotePath", "UrlNamespace"):
                        with contextlib.suppress(OSError):  # valor ausente nesta pasta
                            valores[nome] = winreg.QueryValueEx(chave, nome)[0]
            except OSError:
                continue
            remoto = valores.get("FullRemotePath") or valores.get("UrlNamespace")
            if valores.get("MountPoint") and remoto:
                achadas.append((PureWindowsPath(valores["MountPoint"]), remoto))
    return tuple(sorted(achadas, key=lambda m: len(m[0].parts), reverse=True))


def _juntar(base: str, partes: tuple[str, ...]) -> str:
    s = urlsplit(base)
    caminho = quote(unquote(s.path).rstrip("/"), safe="/")
    caminho += "".join("/" + quote(p, safe="") for p in partes)
    return urlunsplit((s.scheme, s.netloc, caminho, "", ""))


def link_excel(caminho: str | None, aba: str, celula: str = "A1", lista=None) -> str | None:
    """Link que abre a planilha no Excel on-line já na aba `aba` (25/11/2026). O endereço direto do arquivo
    (`link_web`) não escolhe a aba; o `Doc.aspx?sourcedoc=<caminho no site>&activeCell='aba'!A1` escolhe (conferido
    pelo Misael clicando, com as abas do extrato bancário; `xlviewer.aspx` e `WopiFrame.aspx` também abriram certo).
    Fora de pasta sincronizada: None."""
    url = link_web(caminho, lista)
    if not url:
        return None
    s = urlsplit(url)
    no_site = unquote(s.path)  # /sites/FINANCEIRO/Shared Documents/.../arquivo.xlsx
    partes = no_site.split("/")
    site = "/".join(partes[:3]) if len(partes) > 2 and partes[1] in ("sites", "personal", "teams") else ""
    celula_alvo = quote(f"'{aba}'!{celula}", safe="")
    return (f"{s.scheme}://{s.netloc}{site}/_layouts/15/Doc.aspx?sourcedoc={quote(no_site, safe='')}"
            f"&action=default&activeCell={celula_alvo}")  # fmt: skip


def link_web(caminho: str | None, lista=None) -> str | None:
    """Endereço do arquivo no SharePoint/OneDrive, ou None. Arquivo (com extensão) leva `?web=1`: abre no navegador
    (Word/Excel/PDF on-line) em vez de baixar. `lista`: montagens (testes)."""
    if not caminho:
        return None
    alvo = PureWindowsPath(caminho)
    partes_alvo = [p.casefold() for p in alvo.parts]
    for pasta, remoto in montagens() if lista is None else lista:
        n = len(pasta.parts)
        if [p.casefold() for p in pasta.parts] == partes_alvo[:n]:
            url = _juntar(remoto, alvo.parts[n:])
            return url + "?web=1" if alvo.suffix else url
    return None
