"""Configuração comum dos testes: cada teste roda com uma pasta de usuário vazia (config, estado e perfil do Edge
do programa ficam em %LOCALAPPDATA%, nunca nos dados reais da máquina)."""

import pytest


@pytest.fixture(autouse=True)
def _usuario_vazio(tmp_path_factory, monkeypatch):
    casa = tmp_path_factory.mktemp("usuario")
    monkeypatch.setenv("USERPROFILE", str(casa))
    monkeypatch.setenv("HOME", str(casa))
    monkeypatch.setenv("LOCALAPPDATA", str(casa / "AppData" / "Local"))


@pytest.fixture(autouse=True)
def _sem_busca_no_onedrive_real(monkeypatch):
    """A busca automática da pasta BANCOS não lê o OneDrive da máquina nos testes (os que a testam passam as raízes)."""
    from impressora_prestacao import aviso, bancos

    monkeypatch.setattr(bancos, "raizes_padrao", lambda: [])
    monkeypatch.setattr(aviso, "_ACHADA", {"pasta": None, "tentou_em": 0.0})
