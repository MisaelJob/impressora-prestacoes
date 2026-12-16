"""Configuração comum dos testes: cada teste roda com uma pasta de usuário vazia (config, estado e perfil do Edge
do programa ficam em %LOCALAPPDATA%, nunca nos dados reais da máquina)."""

import pytest


@pytest.fixture(autouse=True)
def _usuario_vazio(tmp_path_factory, monkeypatch):
    casa = tmp_path_factory.mktemp("usuario")
    monkeypatch.setenv("USERPROFILE", str(casa))
    monkeypatch.setenv("HOME", str(casa))
    monkeypatch.setenv("LOCALAPPDATA", str(casa / "AppData" / "Local"))
