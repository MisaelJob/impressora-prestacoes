"""Aviso das prestações a pagar da Impressora de Prestações (`impressora_prestacao/aviso.py` e `contaazul.py`), com
Conta Azul, Outlook e navegador falsos: nada sai para a rede."""

from __future__ import annotations

import json
from datetime import date, datetime

import pytest

from impressora_prestacao import aviso, config, contaazul, estado


@pytest.fixture
def dados(tmp_path, monkeypatch):
    monkeypatch.setenv("IMPRESSORA_PRESTACOES_DADOS", str(tmp_path / "dados"))
    return tmp_path


def _lanc(
    nome="Maria da Silva", vencimento="2026-12-15", unpaid=700.0, status="PENDING", sufixo=" - Prestação de Contas"
):
    return {"id": f"id-{nome}-{vencimento}", "description": nome + sufixo, "dueDate": vencimento, "paid": 0,
            "unpaid": unpaid, "status": status}  # fmt: skip


def _cfg(**k):
    base = {"aviso_para": "simone@x.com", "aviso_auto": True, "aviso_hora": "16:00", "aviso_hora_sexta": "14:00",
            "egarra_url": "https://egarra.exemplo"}  # fmt: skip
    return config.Config(**{**base, **k})


# ---------------------------------------------------------------- dias e horário
@pytest.mark.parametrize(
    ("hoje", "de", "ate"),
    [
        (date(2026, 12, 14), date(2026, 12, 15), date(2026, 12, 15)),  # segunda
        (date(2026, 12, 18), date(2026, 12, 19), date(2026, 12, 21)),  # sexta: sábado, domingo e segunda
        (date(2026, 12, 17), date(2026, 12, 18), date(2026, 12, 18)),  # quinta
    ],
)
def test_janela_de_amanha_ate_o_proximo_dia_util(hoje, de, ate):
    assert aviso.janela(hoje) == (de, ate)


def test_deve_enviar():
    cfg = _cfg()
    assert aviso.deve_enviar(cfg, datetime(2026, 12, 14, 16, 0), None)
    assert not aviso.deve_enviar(cfg, datetime(2026, 12, 14, 15, 59), None)
    assert not aviso.deve_enviar(cfg, datetime(2026, 12, 14, 16, 30), "2026-12-14")  # já tentou hoje
    assert aviso.deve_enviar(cfg, datetime(2026, 12, 18, 14, 0), None)  # sexta, 14:00
    assert not aviso.deve_enviar(cfg, datetime(2026, 12, 19, 16, 0), None)  # sábado
    assert not aviso.deve_enviar(_cfg(aviso_auto=False), datetime(2026, 12, 14, 17, 0), None)
    assert not aviso.deve_enviar(_cfg(aviso_para=""), datetime(2026, 12, 14, 17, 0), None)
    assert not aviso.deve_enviar(_cfg(aviso_hora="xx"), datetime(2026, 12, 14, 17, 0), None)


# ---------------------------------------------------------------- quem entra
def test_a_pagar_so_repasse_de_prestacao_nao_pago_na_janela():
    de = ate = date(2026, 12, 15)
    entra = _lanc()
    lancamentos = [
        entra,
        _lanc("Pago", status="ACQUITTED"),
        _lanc("Fora", vencimento="2026-12-16"),
        _lanc("Aluguel", sufixo=" - Aluguel de dezembro"),
    ]
    assert aviso.a_pagar(lancamentos, de, ate) == [entra]


@pytest.mark.parametrize(
    ("descricao", "contratante", "bate"),
    [
        ("Maria da Silva - Prestação de Contas", "MARIA DA SILVA", True),
        ("Euria  Lucia de Oliveira Amarante -Deposito no processo", "Euria Lucia de Oliveira Amarante", True),
        ("Claudette Conceição - Prestação de Contas", "Claudette Conceicao Scherer", True),
        ("NILVIA LEAL AZAREDO SOUZA - Prestação de Contas", "NILVIA LEAL AZEREDO SOUZA", True),
        ("Vera Lucia Leite - Prestação de Contas", "Vera Regina Medeiros Correa Porto", False),
        ("Gala Frigorifico - Prestação de Contas", "GALA FRIGORIFICO LTDA", True),
        ("Maria da Silva - Prestação de Contas", "", False),
    ],
)
def test_bate_nome(descricao, contratante, bate):
    assert aviso.bate_nome(descricao, contratante) is bate


def test_nome_da_descricao():
    assert aviso.nome_da_descricao("Fulano de Tal  - Prestação de Contas.") == "Fulano de Tal"
    assert aviso.nome_da_descricao("Prestação de contas Fulano X Adverso - Proc. 1") == "Fulano"


def _grupo(con, contratante, valor_processo, pdf, arquivo="abc.pdf", tabela="gar_contacts_arquivo", id_tarefa=7):
    cur = con.execute(
        "INSERT INTO grupos (id_tarefa, contratante, pdf, valor_processo, criado_em) VALUES (?,?,?,?,?)",
        (id_tarefa, contratante, pdf, valor_processo, "2026-12-10 10:00:00"),
    )
    con.execute(
        "INSERT INTO anexos (arquivo, fonte, tabela, id_tarefa, contratante, caminho, grupo, visto_em) "
        "VALUES (?,?,?,?,?,?,?,?)",
        (arquivo, "andamento", tabela, id_tarefa, contratante, pdf, cur.lastrowid, "2026-12-10 10:00:00"),
    )
    con.commit()


def test_itens_com_prestacao_no_programa_e_sem(dados, monkeypatch):
    con = estado.conectar()
    _grupo(con, "MARIA DA SILVA", 10000.0, str(dados / "maria.pdf"))
    monkeypatch.setattr(aviso.tabela_prestacao, "ler", lambda caminho: {"valor_repasse": 700.0})
    (dados / "maria.pdf").write_bytes(b"%PDF")
    de = ate = date(2026, 12, 15)
    lista = aviso.itens(_cfg(), con, [_lanc(), _lanc("Joao Souza", unpaid=300.0)], de, ate)
    joao, maria = lista  # ordem: vencimento, nome
    assert maria["valor_deposito"] == 10000.0 and maria["valor"] == 700.0 and maria["avisos"] == []
    assert maria["link"] == "https://egarra.exemplo/download/contacts/abc.pdf?tarefa=7"
    assert joao["valor_deposito"] is None and joao["link"] is None and joao["avisos"] == [aviso.SEM_PRESTACAO]
    con.close()


def test_itens_repasse_da_prestacao_diferente_vai_na_observacao(dados, monkeypatch):
    con = estado.conectar()
    _grupo(con, "MARIA DA SILVA", 10000.0, str(dados / "maria.pdf"))
    (dados / "maria.pdf").write_bytes(b"%PDF")
    monkeypatch.setattr(aviso.tabela_prestacao, "ler", lambda caminho: {"valor_repasse": 590.25})
    (item,) = aviso.itens(_cfg(), con, [_lanc()], date(2026, 12, 15), date(2026, 12, 15))
    assert item["avisos"] == ["repasse na prestação: R$ 590,25"]
    con.close()


# ---------------------------------------------------------------- e-mail
def test_montar_tabela_com_as_colunas_do_projeto_e_total():
    lista = [
        {"nome": "Maria", "vencimento": "2026-12-15", "valor": 700.0, "valor_deposito": 10000.0, "link": "https://e/1",
         "avisos": []},
        {"nome": "João", "vencimento": "2026-12-15", "valor": 1234.5, "valor_deposito": None, "link": None,
         "avisos": [aviso.SEM_PRESTACAO]},
    ]  # fmt: skip
    assunto, html = aviso.montar(lista, date(2026, 12, 15), date(2026, 12, 15))
    assert assunto == "Prestações a pagar em 15/12/2026: 2 lançamentos, R$ 1.934,50"
    for coluna in ("Nome", "Data do depósito", "Valor do depósito", "Banco", "Repasse", "Prestação", "Observação"):
        assert f">{coluna}</th>" in html
    assert "<b>R$ 10.000,00</b>" in html and "<b>R$ 1.934,50</b>" in html and "📄" in html
    assert aviso.SEM_PRESTACAO in html and "do extrato Excel (pasta BANCOS)" in html


def test_montar_sem_nada_e_sem_conta_azul():
    de, ate = date(2026, 12, 19), date(2026, 12, 21)
    assunto, html = aviso.montar([], de, ate)
    assert assunto == "Nenhuma prestação a pagar de 19/12/2026 a 21/12/2026"
    assunto, html = aviso.montar([], de, ate, "Não consegui ler a Conta Azul: venceu")
    assert "não montado" in assunto and "venceu" in html


def test_preparar_sem_conta_azul_diz_o_problema(dados, monkeypatch):
    def falha(de, ate):
        raise contaazul.SessaoExpirada(contaazul.MSG_SESSAO_EXPIRADA)

    monkeypatch.setattr(contaazul, "contas_a_pagar", falha)
    assunto, html, problema = aviso.preparar(_cfg(), date(2026, 12, 14))
    assert "não montado" in assunto and "Entrar na Conta Azul" in problema


def test_enviar_registra_o_dia_e_o_resultado(dados, monkeypatch):
    from impressora_prestacao import email_outlook

    enviados = []
    monkeypatch.setattr(contaazul, "contas_a_pagar", lambda de, ate: [_lanc(vencimento=de.isoformat())])
    monkeypatch.setattr(email_outlook, "enviar", lambda para, assunto, html, via: enviados.append((para, assunto)))
    texto = aviso.enviar(_cfg(), automatico=True)
    assert "enviado para simone@x.com" in texto
    assert enviados[0][0] == ["simone@x.com"] and "1 lançamento" in enviados[0][1]
    con = estado.conectar()
    assert estado.valor_ler(con, "aviso_ultimo_dia") == date.today().isoformat()
    assert "enviado para" in estado.valor_ler(con, "aviso_ultimo_resultado")
    con.close()


def test_enviar_sem_conta_azul_manda_o_aviso_e_devolve_o_erro(dados, monkeypatch):
    from impressora_prestacao import email_outlook

    enviados = []

    def falha(de, ate):
        raise contaazul.ErroContaAzul("A Conta Azul não respondeu em 60 s.")

    monkeypatch.setattr(contaazul, "contas_a_pagar", falha)
    monkeypatch.setattr(email_outlook, "enviar", lambda para, assunto, html, via: enviados.append(assunto))
    with pytest.raises(contaazul.ErroContaAzul, match="sem a tabela"):
        aviso.enviar(_cfg())
    assert len(enviados) == 1 and "não montado" in enviados[0]


# ---------------------------------------------------------------- Conta Azul: só leitura
def test_so_a_busca_de_contas_a_pagar_e_permitida():
    contaazul.validar("POST", contaazul.CONSULTA[1] + "?page=1&page_size=100")
    for metodo, url in (
        ("GET", contaazul.CONSULTA[1]),
        ("POST", "https://services.contaazul.com/finance-pro/v1/financial-events"),
        ("DELETE", contaazul.CONSULTA[1]),
    ):
        with pytest.raises(contaazul.OperacaoProibida):
            contaazul.validar(metodo, url)


def test_filtro_barra_escrita_na_conta_azul():
    assert contaazul.e_escrita("PUT", "https://services.contaazul.com/x")
    assert contaazul.e_escrita("POST", "https://services.contaazul.com/finance-pro/v1/installments/1")
    assert not contaazul.e_escrita("POST", contaazul.CONSULTA[1])
    assert not contaazul.e_escrita("DELETE", "https://outro.site/x")


class _Pagina:
    """Página falsa: devolve as respostas na ordem e guarda o que foi pedido."""

    def __init__(self, respostas):
        self.respostas, self.pedidos = list(respostas), []

    def evaluate(self, _js, argumentos):
        self.pedidos.append(argumentos)
        return self.respostas.pop(0)


def _nav(respostas):
    nav = contaazul.Navegador()
    nav.page = _Pagina(respostas)
    return nav


def _ok(itens, total=None):
    return {"status": 200, "body": json.dumps({"items": itens, "totalItems": len(itens) if total is None else total})}


def test_busca_junta_as_paginas_e_leva_os_filtros():
    nav = _nav([_ok([{"id": 1}], total=2), _ok([{"id": 2}], total=2)])
    assert nav.contas_a_pagar("2026-12-15", "2026-12-16") == [{"id": 1}, {"id": 2}]
    primeiro = nav.page.pedidos[0]
    assert primeiro["metodo"] == "POST" and primeiro["url"].endswith("?page=1&page_size=100")
    assert primeiro["corpo"]["dueDateFrom"] == "2026-12-15" and primeiro["corpo"]["type"] == "EXPENSE"


def test_busca_recusada_vira_sessao_expirada():
    with pytest.raises(contaazul.SessaoExpirada, match="Entrar na Conta Azul"):
        _nav([{"status": 401, "body": ""}]).contas_a_pagar("2026-12-15", "2026-12-15")


def test_busca_incompleta_ou_fora_do_formato_e_recusada():
    with pytest.raises(contaazul.ErroContaAzul, match="incompleta"):
        _nav([_ok([{"id": 1}], total=3), _ok([])]).contas_a_pagar("2026-12-15", "2026-12-15")
    with pytest.raises(contaazul.ErroContaAzul, match="formato inesperado"):
        _nav([{"status": 200, "body": "{}"}]).contas_a_pagar("2026-12-15", "2026-12-15")
    with pytest.raises(contaazul.ErroContaAzul, match="não respondeu"):
        _nav([{"status": contaazul.SEM_RESPOSTA, "body": ""}]).contas_a_pagar("2026-12-15", "2026-12-15")


def test_a_trava_e_solta_quando_o_edge_nao_abre(monkeypatch):
    def falha(self):
        raise contaazul.ErroContaAzul("sem Edge")

    monkeypatch.setattr(contaazul.Navegador, "_abrir", falha)
    with pytest.raises(contaazul.ErroContaAzul), contaazul.Navegador(esperar_s=1):
        pass
    assert not contaazul.trava.locked()


def test_data_manual_busca_so_aquele_dia(dados, monkeypatch):
    pedidos = []

    def lista(de, ate):
        pedidos.append((de, ate))
        return []

    monkeypatch.setattr(contaazul, "contas_a_pagar", lista)
    # sexta: o automático cobre sábado a segunda; o manual, só o dia escolhido
    aviso.preparar(_cfg(), date(2026, 12, 18))
    aviso.preparar(_cfg(), date(2026, 12, 18), vencimento=date(2027, 1, 7))
    assert pedidos == [(date(2026, 12, 19), date(2026, 12, 21)), (date(2027, 1, 7), date(2027, 1, 7))]


def test_enviar_com_data_manual_usa_a_data_no_assunto(dados, monkeypatch):
    from impressora_prestacao import email_outlook

    enviados = []
    monkeypatch.setattr(contaazul, "contas_a_pagar", lambda de, ate: [])
    monkeypatch.setattr(email_outlook, "enviar", lambda para, assunto, html, via: enviados.append(assunto))
    aviso.enviar(_cfg(), vencimento=date(2027, 1, 7))
    assert "em 07/01/2027" in enviados[0]


@pytest.mark.parametrize("texto", ["07/01/2027", " 2027-01-07 "])
def test_ler_data(texto):
    assert aviso.ler_data(texto) == date(2027, 1, 7)


@pytest.mark.parametrize("texto", ["", "31/02/2027", "amanhã", "7/1"])
def test_ler_data_invalida(texto):
    with pytest.raises(ValueError):
        aviso.ler_data(texto)


# ---------------------------------------------------------------- banco e data do depósito
def test_balao_busca_pelo_caso_da_parcela(monkeypatch):
    consultas = []

    def consultar(cfg, sql, params=()):
        consultas.append((sql, params))
        return [{"observacao": "Depósito Banrisul 03/12", "dt_cadastro": datetime(2026, 12, 4, 9, 0)}]

    monkeypatch.setattr(aviso.egarra, "consultar", consultar)
    assert aviso._balao_do_grupo(_cfg(), {"id_caso": 55}) == ("Banrisul", "2026-12-03")
    ((sql, params),) = consultas
    assert "fp.id_caso = %s" in sql and "JOIN" not in sql and params == (55,)  # gar_faturamento não tem id_caso


def test_erro_do_banco_no_deposito_nao_derruba_o_aviso(monkeypatch):
    def consultar(cfg, sql, params=()):
        raise RuntimeError("(1054, Unknown column)")  # erro cru do driver, não ErroEgarra

    monkeypatch.setattr(aviso.egarra, "consultar", consultar)
    dep = aviso._deposito_do_grupo(_cfg(), {"id_caso": 55, "id_tarefa": 7})
    assert dep == {"banco": None, "data_deposito": None, "link_banco": None}


# ---------------------------------------------------------------- _valor_da_celula
@pytest.mark.parametrize(
    ("raw", "esperado"),
    [
        (14177.86, 14177.86),       # float do Excel
        (1000, 1000.0),             # int do Excel
        (0, None),                  # zero não é entrada
        (-500.0, None),             # negativo não é entrada
        ("1.234,56", 1234.56),      # texto formatado em pt-BR
        ("-700,00", None),          # texto com traço (saída)
        (None, None),               # célula vazia
    ],
)
def test_valor_da_celula(raw, esperado):
    assert aviso._valor_da_celula(raw) == esperado


# ---------------------------------------------------------------- extrato Excel
def test_extrato_excel_com_valor_numerico(tmp_path, monkeypatch):
    """_deposito_do_excel acha o depósito quando a célula de entrada é float (como o Excel guarda)."""
    import openpyxl

    banco_dir = tmp_path / "BANRISUL" / "2026"
    banco_dir.mkdir(parents=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "11"
    ws.append(["HISTÓRICO", "ENTRADA", "SAÍDA", "SALDO"])
    ws.append(["JOAO SILVA DEP PROCESSO", 5000.0, None, None])
    wb.save(str(banco_dir / "Banrisul Novembro 2026.xlsx"))

    grupo = {
        "contratante": "João Silva",
        "valor_processo": 5000.0,
        "criado_em": "2026-11-15 10:00:00",
    }
    cfg = _cfg(pasta_bancos=str(tmp_path))
    banco, data, caminho, guia = aviso._deposito_do_excel(cfg, grupo)
    assert banco == "Banrisul" and data == "2026-11-11"
    assert caminho and caminho.endswith(".xlsx") and guia == "11"


def test_link_do_extrato_chega_ate_a_tabela(dados, monkeypatch):
    """O link achado em _deposito_do_grupo tem de ir para o item e virar link na coluna Banco do e-mail."""
    con = estado.conectar()
    _grupo(con, "MARIA DA SILVA", 10000.0, str(dados / "maria.pdf"))
    (dados / "maria.pdf").write_bytes(b"%PDF")
    monkeypatch.setattr(aviso.tabela_prestacao, "ler", lambda caminho: {"valor_repasse": 700.0})
    link = "https://site.exemplo/Doc.aspx?sourcedoc=%2Fextrato.xlsx&activeCell=%2715%27%21A1"
    monkeypatch.setattr(aviso, "_deposito_do_grupo",
                        lambda cfg, grupo: {"banco": "Banrisul", "data_deposito": "2026-12-15", "link_banco": link})
    de = ate = date(2026, 12, 15)
    (item,) = aviso.itens(_cfg(), con, [_lanc()], de, ate)
    assert item["link_banco"] == link
    _assunto, html = aviso.montar([item], de, ate)
    assert ">Banrisul</a>" in html and "https://site.exemplo/Doc.aspx" in html
    monkeypatch.setattr(aviso, "_deposito_do_grupo",  # sem link (balão ou tarefa): banco em texto simples
                        lambda cfg, grupo: {"banco": "Banrisul", "data_deposito": None, "link_banco": None})
    (sem,) = aviso.itens(_cfg(), con, [_lanc()], de, ate)
    html_sem = aviso.montar([sem], de, ate)[1]
    assert ">Banrisul</td>" in html_sem and ">Banrisul</a>" not in html_sem
    con.close()


def test_pasta_fora_do_ar_nao_derruba_o_aviso(monkeypatch):
    """OSError na leitura do Excel não derruba o aviso; banco e data ficam None."""
    def excel_offline(cfg, grupo):
        raise OSError("OneDrive offline")

    monkeypatch.setattr(aviso, "_deposito_do_excel", excel_offline)
    dep = aviso._deposito_do_grupo(_cfg(pasta_bancos="/qualquer"), {"id_caso": 55, "id_tarefa": 7})
    assert dep == {"banco": None, "data_deposito": None, "link_banco": None}
