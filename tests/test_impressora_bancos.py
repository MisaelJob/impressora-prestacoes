"""Busca automática da pasta BANCOS (`impressora_prestacao/bancos.py` e `aviso.pasta_bancos`), com pastas de teste: o
OneDrive da máquina nunca é lido."""

from __future__ import annotations

from pathlib import Path, PureWindowsPath

import pytest

from impressora_prestacao import aviso, bancos, config
from impressora_prestacao.bancos import raizes_padrao as raizes_padrao_de_verdade  # o conftest troca o do módulo


def _extratos(pasta: Path, **anos_por_banco: list[str]) -> Path:
    """Cria `pasta/<BANCO>/<ANO>` para cada banco dado."""
    for banco, anos in anos_por_banco.items():
        for ano in anos:
            (pasta / banco / ano).mkdir(parents=True)
    return pasta


def test_acha_a_pasta_com_a_estrutura_dos_extratos_entre_varias(tmp_path):
    (tmp_path / "A" / "BANCOS" / "Banco Itau 2018").mkdir(parents=True)  # nomes de pasta antigos: não vale
    _extratos(tmp_path / "B" / "BANCOS", BANRISUL=["2020"])  # um banco só: não vale
    _extratos(tmp_path / "D" / "Excel" / "BANCOS", BANRISUL=["2019"], BB=["2019"])  # vale, mas antiga e menor
    certa = _extratos(tmp_path / "C" / "x" / "y" / "BANCOS", BANRISUL=["2025", "2026"], BB=["2026"], ITAU=["2026"])
    assert bancos.achar([tmp_path]) == certa


def test_empate_em_bancos_decide_o_ano_mais_recente(tmp_path):
    _extratos(tmp_path / "velha" / "BANCOS", BANRISUL=["2019"], BB=["2019"])
    nova = _extratos(tmp_path / "nova" / "BANCOS", BANRISUL=["2026"], BB=["2025"])
    assert bancos.achar([tmp_path]) == nova


def test_nome_da_pasta_e_dos_bancos_sem_diferenca_de_maiusculas(tmp_path):
    pasta = _extratos(tmp_path / "financeiro" / "Bancos", Banrisul=["2026"], bb=["2026"])
    assert bancos.achar([tmp_path]) == pasta


def test_ano_precisa_ser_pasta_de_quatro_digitos(tmp_path):
    _extratos(tmp_path / "BANCOS", BANRISUL=["extratos", "26"], BB=["2026"])
    assert bancos.achar([tmp_path]) is None  # só um banco com pasta de ano de verdade


def test_nao_achando_devolve_none(tmp_path):
    (tmp_path / "qualquer" / "coisa").mkdir(parents=True)
    assert bancos.achar([tmp_path]) is None
    assert bancos.achar([tmp_path / "nao-existe"]) is None
    assert bancos.achar([]) is None


def test_busca_para_no_limite_de_pastas(tmp_path):
    _extratos(tmp_path / "a" / "b" / "c" / "BANCOS", BANRISUL=["2026"], BB=["2026"])
    assert bancos.achar([tmp_path], limite=2) is None
    assert bancos.achar([tmp_path]) is not None


def test_busca_respeita_a_profundidade(tmp_path, monkeypatch):
    fundo = tmp_path.joinpath(*"abcdefghij") / "BANCOS"
    _extratos(fundo, BANRISUL=["2026"], BB=["2026"])
    assert bancos.achar([tmp_path]) is None  # 10 níveis: além do limite
    monkeypatch.setattr(bancos, "PROFUNDIDADE", 12)
    assert bancos.achar([tmp_path]) == fundo


def test_raizes_sem_repeticao_e_sem_pasta_dentro_de_pasta(tmp_path, monkeypatch):
    raiz = tmp_path / "OneDrive - Empresa"
    (raiz / "FINANCEIRO").mkdir(parents=True)
    fora = tmp_path / "OneDrive - Outra"
    fora.mkdir()
    from impressora_prestacao import link_web

    monkeypatch.setattr(link_web, "montagens", lambda: (
        (PureWindowsPath(raiz / "FINANCEIRO"), "x"), (PureWindowsPath(raiz), "y"), (PureWindowsPath(raiz), "z"),
        (PureWindowsPath(tmp_path / "nao-existe"), "w"),
    ))  # fmt: skip
    monkeypatch.setenv("OneDrive", str(fora))
    monkeypatch.delenv("OneDriveCommercial", raising=False)
    monkeypatch.delenv("OneDriveConsumer", raising=False)
    achadas = raizes_padrao_de_verdade()
    assert sorted(achadas) == sorted([raiz, fora]) and len(achadas) == 2


# ---------------------------------------------------------------- aviso.pasta_bancos
def test_pasta_escrita_valida_e_usada_sem_procurar(tmp_path, monkeypatch):
    monkeypatch.setattr(aviso.bancos, "achar", lambda *a, **k: pytest.fail("não devia procurar"))
    assert aviso.pasta_bancos(config.Config(pasta_bancos=str(tmp_path))) == str(tmp_path)


def test_caminho_escrito_que_nao_e_pasta_e_ignorado_e_procura_sozinho(tmp_path, monkeypatch, caplog):
    arquivo = tmp_path / "correcao.patch"
    arquivo.write_text("x")
    achada = tmp_path / "BANCOS"
    achada.mkdir()
    monkeypatch.setattr(aviso.bancos, "achar", lambda *a, **k: achada)
    with caplog.at_level("WARNING", logger="impressora"):
        assert aviso.pasta_bancos(config.Config(pasta_bancos=str(arquivo))) == str(achada)
        aviso.pasta_bancos(config.Config(pasta_bancos=str(arquivo)))
        assert aviso.pasta_bancos(config.Config(pasta_bancos=str(tmp_path / "nao-existe"))) == str(achada)
    assert [r.message.count("não é uma pasta") for r in caplog.records].count(1) == 2  # um aviso por caminho errado


def test_campo_vazio_procura_sozinho_e_guarda_o_resultado(tmp_path, monkeypatch):
    chamadas = []
    monkeypatch.setattr(aviso.bancos, "achar", lambda *a, **k: chamadas.append(1) or tmp_path)
    assert aviso.pasta_bancos(config.Config()) == str(tmp_path)
    assert aviso.pasta_bancos(config.Config()) == str(tmp_path)
    assert len(chamadas) == 1


def test_nao_achou_espera_dez_minutos_para_procurar_de_novo(monkeypatch):
    chamadas = []
    monkeypatch.setattr(aviso.bancos, "achar", lambda *a, **k: chamadas.append(1))
    assert aviso.pasta_bancos(config.Config()) == "" and aviso.pasta_bancos(config.Config()) == ""
    assert len(chamadas) == 1
    aviso._ACHADA["tentou_em"] -= aviso._REPETIR_BUSCA_S + 1
    aviso.pasta_bancos(config.Config())
    assert len(chamadas) == 2


def test_pasta_achada_que_sumiu_e_procurada_de_novo(tmp_path, monkeypatch):
    sumida = tmp_path / "sumiu"
    sumida.mkdir()
    chamadas = []
    monkeypatch.setattr(aviso.bancos, "achar", lambda *a, **k: chamadas.append(1) or sumida)
    assert aviso.pasta_bancos(config.Config()) == str(sumida)
    sumida.rmdir()
    aviso.pasta_bancos(config.Config())
    assert len(chamadas) == 2


def test_busca_que_falha_nao_derruba_o_aviso(monkeypatch):
    def quebra(*a, **k):
        raise PermissionError("OneDrive")

    monkeypatch.setattr(aviso.bancos, "achar", quebra)
    assert aviso.pasta_bancos(config.Config()) == ""


def test_deposito_achado_pela_pasta_descoberta_sozinha(tmp_path, monkeypatch):
    import openpyxl

    pasta = tmp_path / "BANCOS"
    (pasta / "BB" / "2025").mkdir(parents=True)
    (pasta / "BANRISUL" / "2026").mkdir(parents=True)
    wb = openpyxl.Workbook()
    guia = wb.active
    guia.title = "11"
    guia.append(["HISTÓRICO", "ENTRADA", "SAÍDA", "SALDO"])
    guia.append(["JOAO SILVA DEP PROCESSO", 5000.0, None, None])
    wb.save(pasta / "BANRISUL" / "2026" / "Banrisul Novembro 2026.xlsx")
    monkeypatch.setattr(bancos, "raizes_padrao", lambda: [tmp_path])  # só aqui a busca olha a pasta de teste
    grupo = {"contratante": "João Silva", "valor_processo": 5000.0, "criado_em": "2026-11-15 10:00:00"}
    banco, data, caminho, aba = aviso._deposito_do_excel(config.Config(), grupo)  # campo vazio
    assert (banco, data, aba) == ("Banrisul", "2026-11-11", "11") and caminho.endswith("Banrisul Novembro 2026.xlsx")
