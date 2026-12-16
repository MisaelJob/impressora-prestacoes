"""Regras de decisão da Impressora de Prestações (programa separado, `impressora_prestacao/`), com eGarra,
navegador e impressora falsos: nada sai para a rede nem para o papel."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from impressora_prestacao import config, conversao, documento, egarra, estado, impressao, rotina
from tests.apoio import _docx_real

TEXTO_PRESTACAO = (
    "PRESTAÇÃO DE CONTAS\nValor levantado no alvará: R$ 10.000,00\nHonorários contratuais de êxito (30%): "
    "R$ 3.000,00\nValor líquido a ser repassado ao cliente: R$ 7.000,00\n"
)


@pytest.fixture
def ambiente(tmp_path, monkeypatch):
    monkeypatch.setenv("IMPRESSORA_PRESTACOES_DADOS", str(tmp_path / "dados"))
    cfg = config.Config(inicio="2026-12-01 00:00:00", egarra_email="e", egarra_senha="s", db_host="h",
                        db_usuario="u", db_senha="s", db_nome="n")  # fmt: skip
    m = _Mundo(tmp_path)
    monkeypatch.setattr(rotina, "FONTES", (
        ("encerramento", lambda _c, desde: m.da_fonte("encerramento", desde), egarra.TABELA_TAREFA),
        ("andamento", lambda _c, desde: m.da_fonte("andamento", desde), egarra.TABELA_TAREFA),
        ("parcela", lambda _c, desde: m.da_fonte("parcela", desde), egarra.TABELA_PARCELA),
        ("outro_lugar", lambda _c, desde: m.da_fonte("outro_lugar", desde), egarra.TABELA_TAREFA),
    ))  # fmt: skip
    monkeypatch.setattr(documento, "extrair", lambda caminho: m.textos.get(Path(caminho).name, ""))
    monkeypatch.setattr(documento, "numero_de_paginas", lambda caminho: m.paginas.get(Path(caminho).name, 2))
    monkeypatch.setattr(documento, "valor_do_processo", lambda caminho: m.valores.get(Path(caminho).name))
    monkeypatch.setattr(impressao, "imprimir", m.imprimir)
    monkeypatch.setattr(conversao, "word_para_pdf", m.converter)
    return cfg, m


class _Mundo:
    def __init__(self, tmp_path):
        self.tmp = tmp_path
        self.anexos: list[dict] = []
        self.textos: dict[str, str] = {}
        self.paginas: dict[str, int] = {}
        self.valores: dict[str, float] = {}
        self.impressos: list[str] = []
        self.falha_impressao: dict[str, Exception] = {}
        self.falha_conversao = False
        self.falha_download: set[str] = set()
        self.login_ok = True

    def anexo(self, arquivo, fonte="andamento", texto=TEXTO_PRESTACAO, id_tarefa=1, id_caso=10,
              dt="2026-12-08 10:00:00", valor=10000.0):  # fmt: skip
        self.anexos.append({"arquivo": arquivo, "fonte": fonte, "id_tarefa": None if fonte == "parcela" else id_tarefa,
                            "id_parcela": 5 if fonte == "parcela" else None, "id_caso": id_caso,
                            "contratante": "Fulano", "nome_arquivo": arquivo, "dt_cadastro": dt})  # fmt: skip
        self.textos[arquivo] = texto
        if valor is not None:
            self.valores[arquivo] = valor

    def da_fonte(self, fonte, desde):
        return [dict(a) for a in self.anexos if a["fonte"] == fonte and a["dt_cadastro"] > desde]

    def imprimir(self, caminho, impressora=None):
        nome = Path(caminho).name
        if nome in self.falha_impressao:
            raise self.falha_impressao[nome]
        self.impressos.append(nome)

    def converter(self, docx):
        if self.falha_conversao:
            raise conversao.ConversaoFalhou("o Word travou")
        pdf = Path(docx).with_name(Path(docx).stem + ".convertido.pdf")
        pdf.write_bytes(b"%PDF")
        self.textos[pdf.name] = self.textos.get(Path(docx).name, "")
        return pdf

    def navegador(self, cfg):
        mundo = self

        class Nav:
            def __enter__(self):
                return self

            def __exit__(self, *_):
                return False

            def garantir_login(self, con=None, forcar=False):
                if not mundo.login_ok:
                    raise egarra.ErroEgarra("login recusado")

            def baixar(self, tabela, arquivo, id_tarefa, destino):
                if arquivo in mundo.falha_download:
                    raise egarra.ErroEgarra("timeout")
                destino.parent.mkdir(parents=True, exist_ok=True)
                destino.write_bytes(b"x")
                return destino

        return Nav()


def _rodar(cfg, m, imprimir=True):
    return rotina.rodar(cfg, imprimir=imprimir, navegador=m.navegador)


def _grupos():
    con = estado.conectar()
    try:
        return [dict(r) for r in con.execute("SELECT * FROM grupos ORDER BY id")]
    finally:
        con.close()


def _anexo(arquivo):
    con = estado.conectar()
    try:
        return dict(con.execute("SELECT * FROM anexos WHERE arquivo=?", (arquivo,)).fetchone())
    finally:
        con.close()


def test_pdf_de_prestacao_imprime_uma_vez(ambiente):
    cfg, m = ambiente
    m.anexo("a.pdf")
    r = _rodar(cfg, m)
    assert m.impressos == ["a.pdf"] and r["impressas"] == 1
    assert _grupos()[0]["estado"] == estado.FEITA
    _rodar(cfg, m)  # rodada seguinte: nada novo
    assert m.impressos == ["a.pdf"]


def test_word_da_mesma_tarefa_depois_nao_reimprime(ambiente):
    cfg, m = ambiente
    m.anexo("a.pdf")
    _rodar(cfg, m)
    m.anexo("a.docx", dt="2026-12-08 11:00:00")
    _rodar(cfg, m)
    assert m.impressos == ["a.pdf"]
    assert len(_grupos()) == 1


def test_anexo_antes_do_inicio_nao_sai(ambiente):
    cfg, m = ambiente
    m.anexo("velho.pdf", dt="2026-11-30 10:00:00")
    _rodar(cfg, m)
    assert m.impressos == []


def test_word_convertido_e_impresso(ambiente):
    cfg, m = ambiente
    m.anexo("a.docx")
    _rodar(cfg, m)
    assert m.impressos == ["a.convertido.pdf"]


def test_word_que_nao_converte_tenta_tres_vezes_e_sinaliza(ambiente):
    cfg, m = ambiente
    m.falha_conversao = True
    m.anexo("a.docx")
    _rodar(cfg, m)
    assert _grupos()[0]["estado"] == estado.NOVA_TENTATIVA
    _rodar(cfg, m)
    assert _grupos()[0]["estado"] == estado.NOVA_TENTATIVA
    _rodar(cfg, m)
    g = _grupos()[0]
    assert g["estado"] == estado.SINALIZADA and g["tentativas_word"] == 3
    assert m.impressos == []


def test_pdf_chega_depois_do_word_que_falhou(ambiente):
    cfg, m = ambiente
    m.falha_conversao = True
    m.anexo("a.docx")
    _rodar(cfg, m)
    m.anexo("a.pdf", dt="2026-12-08 11:00:00")
    _rodar(cfg, m)
    assert m.impressos == ["a.pdf"]
    assert _grupos()[0]["estado"] == estado.FEITA


def test_paginas_demais_nao_imprime(ambiente):
    cfg, m = ambiente
    m.anexo("grande.pdf")
    m.paginas["grande.pdf"] = 9
    _rodar(cfg, m)
    g = _grupos()[0]
    assert m.impressos == [] and g["estado"] == estado.SINALIZADA and "9 páginas" in g["motivo"]


def test_envio_que_falha_no_meio_nao_repete_nem_tenta_o_word(ambiente):
    cfg, m = ambiente
    m.anexo("a.pdf")
    m.anexo("a.docx", dt="2026-12-08 09:00:00")
    m.falha_impressao["a.pdf"] = impressao.ImpressaoIncerta("papel enroscou")
    _rodar(cfg, m)
    assert _grupos()[0]["estado"] == estado.CONFERIR
    assert m.impressos == []
    _rodar(cfg, m)
    assert m.impressos == []


def test_pdf_ilegivel_antes_da_impressora_usa_o_word(ambiente):
    cfg, m = ambiente
    m.anexo("a.docx", dt="2026-12-08 09:00:00")
    m.falha_conversao = True  # primeiro chega o Word, que não converte
    _rodar(cfg, m)
    m.falha_conversao = False
    m.anexo("a.pdf")
    m.falha_impressao["a.pdf"] = impressao.ImpressoraIndisponivel("PDF corrompido")
    _rodar(cfg, m)
    assert m.impressos == ["a.convertido.pdf"]


def test_mesma_prestacao_em_outra_tarefa_do_caso_nao_sai_de_novo(ambiente):
    cfg, m = ambiente
    m.anexo("t1.docx", id_tarefa=1)
    _rodar(cfg, m)
    m.anexo("t2.pdf", id_tarefa=2, dt="2026-12-08 11:00:00")
    _rodar(cfg, m)
    assert m.impressos == ["t1.convertido.pdf"]
    assert "já foi impressa" in _grupos()[1]["motivo"]


def test_outra_prestacao_do_caso_com_outro_valor_sai(ambiente):
    cfg, m = ambiente
    m.anexo("t1.pdf", id_tarefa=1)
    m.anexo("t2.pdf", id_tarefa=2, dt="2026-12-08 11:00:00", valor=5000.0)
    _rodar(cfg, m)
    assert m.impressos == ["t1.pdf", "t2.pdf"]


def test_anexo_de_parcela_vai_para_o_grupo_do_caso(ambiente):
    cfg, m = ambiente
    m.anexo("t.pdf", id_tarefa=1)
    _rodar(cfg, m)
    m.anexo("parcela.pdf", fonte="parcela", dt="2026-12-08 11:00:00")
    _rodar(cfg, m)
    assert m.impressos == ["t.pdf"] and len(_grupos()) == 1


def test_parcela_com_outro_valor_num_caso_ja_impresso_sai_em_grupo_novo(ambiente):
    """11/12/2026: com um só grupo recente no caso, o anexo de parcela entrava nele sem comparar o valor; a segunda
    prestação do caso não saía, e o PDF do grupo impresso era trocado."""
    cfg, m = ambiente
    m.anexo("t.pdf", id_tarefa=1)
    _rodar(cfg, m)
    m.anexo("parcela.pdf", fonte="parcela", dt="2026-12-08 11:00:00", valor=5000.0)
    _rodar(cfg, m)
    assert m.impressos == ["t.pdf", "parcela.pdf"] and len(_grupos()) == 2
    assert _grupos()[0]["pdf"].endswith("t.pdf")


def test_documento_que_nao_e_prestacao_nao_sai(ambiente):
    cfg, m = ambiente
    m.anexo("comprovante.pdf", texto="COMPROVANTE DE TRANSFERÊNCIA PIX R$ 7.000,00 " * 3)
    m.anexo("foto.jpg")
    _rodar(cfg, m)
    assert m.impressos == [] and _grupos() == []
    assert _anexo("comprovante.pdf")["situacao"] == estado.NAO_E


def test_duvida_espera_a_pessoa_e_imprime_quando_confirmada(ambiente):
    cfg, m = ambiente
    m.anexo("duvida.pdf", texto="PRESTAÇÃO DE CONTAS referente ao processo, conforme combinado com o cliente.")
    _rodar(cfg, m)
    assert m.impressos == [] and _anexo("duvida.pdf")["situacao"] == estado.DUVIDA
    rotina.anexo_e_prestacao(cfg, "duvida.pdf")
    assert m.impressos == ["duvida.pdf"]


def test_download_que_falha_tenta_de_novo_depois(ambiente):
    cfg, m = ambiente
    m.anexo("a.pdf")
    m.falha_download.add("a.pdf")
    r = _rodar(cfg, m)
    assert r["erros"] and _anexo("a.pdf")["situacao"] == estado.BAIXANDO_ERRO
    m.falha_download.clear()
    _rodar(cfg, m)  # ainda na espera: não tenta
    assert m.impressos == []
    rotina.tentar_download_de_novo("a.pdf")
    _rodar(cfg, m)
    assert m.impressos == ["a.pdf"]


def test_login_recusado_para_a_rodada_sem_perder_os_anexos(ambiente):
    cfg, m = ambiente
    m.anexo("a.pdf")
    m.login_ok = False
    with pytest.raises(egarra.ErroEgarra):
        _rodar(cfg, m)
    m.login_ok = True
    _rodar(cfg, m)
    assert m.impressos == ["a.pdf"]


def test_teste_sem_impressora(ambiente):
    cfg, m = ambiente
    m.anexo("a.pdf")
    _rodar(cfg, m, imprimir=False)
    assert m.impressos == [] and _grupos()[0]["estado"] == "pronta"


def test_prestacao_em_outro_lugar_sem_tarefa_imprime(ambiente):
    """10/12/2026: a prestação anexada no andamento do processo, sem tarefa (caso real do Emerson Ferreira Neves)."""
    cfg, m = ambiente
    m.anexo("proc.docx", fonte="outro_lugar", id_tarefa=None, id_caso=99)
    _rodar(cfg, m)
    assert m.impressos == ["proc.convertido.pdf"] and _grupos()[0]["id_caso"] == 99


def test_copia_em_outro_lugar_de_prestacao_ja_impressa_nao_sai(ambiente):
    cfg, m = ambiente
    m.anexo("a.pdf", id_caso=99)
    m.anexo("copia.pdf", fonte="outro_lugar", id_tarefa=None, id_caso=99, dt="2026-12-09 10:00:00")
    _rodar(cfg, m)
    assert m.impressos == ["a.pdf"] and len(_grupos()) == 1


def test_outro_lugar_duvida_sem_nome_de_prestacao_e_apagada(ambiente):
    cfg, m = ambiente
    m.anexo("laudo.pdf", fonte="outro_lugar", id_tarefa=None, texto="")  # sem texto: dúvida
    m.anexo("Prestacao escaneada.pdf", fonte="outro_lugar", id_tarefa=None, texto="")
    _rodar(cfg, m)
    with estado.conectar() as con:
        sit = {r["arquivo"]: (r["situacao"], r["caminho"]) for r in con.execute("SELECT * FROM anexos")}
    assert sit["laudo.pdf"] == (estado.NAO_E, None)
    assert sit["Prestacao escaneada.pdf"][0] == estado.DUVIDA and sit["Prestacao escaneada.pdf"][1]
    assert m.impressos == []


def test_aviso_antigo_no_caso_baixa_e_imprime(ambiente):
    """O anexo que antes de 10/12/2026 virou aviso 'imprima à mão' ('no_caso') volta, baixa e imprime no mesmo item."""
    cfg, m = ambiente
    with estado.conectar() as con:
        cur = con.execute("INSERT INTO grupos (id_caso, contratante, estado, motivo, criado_em) VALUES "
                          "(99, 'Fulano', 'sinalizada', 'sem tarefa', '2026-12-04 08:00:00')")  # fmt: skip
        con.execute(
            "INSERT INTO anexos (arquivo, fonte, tabela, id_caso, situacao, grupo, visto_em) VALUES "
            "('proc.pdf', 'caso', ?, 99, 'no_caso', ?, '2026-12-04')",
            (egarra.TABELA_TAREFA, cur.lastrowid),
        )
        con.commit()
    m.anexo("proc.pdf", fonte="outro_lugar", id_tarefa=None, id_caso=99)
    _rodar(cfg, m)
    assert m.impressos == ["proc.pdf"] and len(_grupos()) == 1 and _grupos()[0]["estado"] == estado.FEITA


def test_url_sem_tarefa():
    cfg = config.Config(egarra_url="https://e")
    assert egarra.url_do_anexo(cfg, egarra.TABELA_TAREFA, "m.pdf", None) == "https://e/download/contacts/m.pdf"
    assert egarra.url_do_anexo(cfg, egarra.TABELA_TAREFA, "m.pdf", 7) == "https://e/download/contacts/m.pdf?tarefa=7"


def test_configuracao_incompleta_nao_roda(ambiente):
    _cfg, m = ambiente
    with pytest.raises(egarra.ErroEgarra, match="Falta preencher"):
        rotina.rodar(config.Config(), navegador=m.navegador)


def test_filtro_do_navegador_so_deixa_ler_e_logar():
    base = "https://egarra.exemplo"
    assert egarra.permitida(base, "GET", base + "/download/contacts/x.pdf", login=False)
    assert not egarra.permitida(base, "POST", base + "/tarefas/salvar", login=False)
    assert not egarra.permitida(base, "POST", base + egarra.CAMINHO_LOGIN, login=False)
    assert egarra.permitida(base, "POST", base + egarra.CAMINHO_LOGIN, login=True)


def test_valor_do_processo_no_texto_corrido():
    assert documento._valor_no_texto("VALOR LEVANTADO NO ALVARÁ: R$ 12.345,67\nHONORÁRIOS") == 12345.67
    assert documento.mesmo_valor(10.0, 10.01) and not documento.mesmo_valor(10.0, 10.02)


# ------------------------------------------------------------------ sessão do eGarra e resumo por e-mail
def test_sessao_expirada_para_a_rodada_e_o_anexo_volta_como_novo(ambiente):
    cfg, m = ambiente
    m.anexo("a.pdf")
    m.login_ok = False
    with pytest.raises(egarra.ErroEgarra):
        _rodar(cfg, m)
    m.login_ok = True
    _rodar(cfg, m)
    assert m.impressos == ["a.pdf"]


def test_login_do_egarra_e_opcional():
    cfg = config.Config(db_host="h", db_usuario="u", db_senha="s", db_nome="n")
    assert cfg.faltando() == [] and not egarra.tem_senha(cfg)


def test_destinatarios_e_horario():
    from impressora_prestacao import resumo

    assert resumo.destinatarios("a@x.com; b@y.com.br, ") == ["a@x.com", "b@y.com.br"]
    with pytest.raises(ValueError):
        resumo.destinatarios("a@x.com, sem-arroba")
    with pytest.raises(ValueError):
        resumo.hora_do_envio("17h")


def test_envio_automatico_uma_vez_por_dia_util_depois_do_horario():
    from datetime import datetime

    from impressora_prestacao import resumo

    cfg = config.Config(email_para="a@x.com", email_auto=True, email_hora="17:00")
    terca_18h = datetime(2026, 12, 8, 18, 0)
    assert resumo.deve_enviar(cfg, terca_18h, None)
    assert not resumo.deve_enviar(cfg, terca_18h, "2026-12-08")  # já tentou hoje
    assert not resumo.deve_enviar(cfg, datetime(2026, 12, 8, 16, 59), None)  # antes do horário
    assert not resumo.deve_enviar(cfg, datetime(2026, 12, 12, 18, 0), None)  # sábado
    assert not resumo.deve_enviar(config.Config(email_para="a@x.com"), terca_18h, None)  # desligado


def test_resumo_lista_impressas_e_o_que_pede_atencao(ambiente, monkeypatch):
    from impressora_prestacao import email_outlook, resumo

    cfg, m = ambiente
    m.anexo("ok.pdf", id_tarefa=1, id_caso=1)
    m.anexo("grande.pdf", id_tarefa=2, id_caso=2)
    m.paginas["grande.pdf"] = 9
    m.anexo("duvida.pdf", id_tarefa=3, id_caso=3, texto="PRESTAÇÃO DE CONTAS conforme combinado com o cliente.")
    _rodar(cfg, m)
    enviados = []
    monkeypatch.setattr(
        email_outlook, "enviar", lambda para, assunto, html, via: enviados.append((para, assunto, html, via))
    )
    cfg.email_para = "a@x.com"
    assert "enviado" in resumo.enviar(cfg).lower()
    para, assunto, html, via = enviados[0]
    assert via == "web"  # padrão: novo Outlook / Outlook na web
    assert para == ["a@x.com"] and "1 impressa(s), 2 pedem atenção" in assunto
    assert "Imprimir à mão" in html and "É prestação?" in html and "9 páginas" in html
    # o próximo resumo começa do envio anterior: a impressa já não entra; o pendente continua
    resumo.enviar(cfg)
    assert "0 impressa(s), 2 pedem atenção" in enviados[1][1]


def test_resumo_que_falha_registra_o_erro_e_o_automatico_nao_repete_no_dia(ambiente, monkeypatch):
    from datetime import datetime

    from impressora_prestacao import email_outlook, resumo

    def falha(*_a, **_k):
        raise email_outlook.EnvioFalhou("Outlook clássico não instalado")

    monkeypatch.setattr(email_outlook, "enviar", falha)
    cfg = config.Config(email_para="a@x.com", email_auto=True, email_hora="00:00")
    with pytest.raises(email_outlook.EnvioFalhou):
        resumo.enviar(cfg, automatico=True)
    con = estado.conectar()
    try:
        assert "erro" in estado.valor_ler(con, "email_ultimo_resultado")
        assert not resumo.deve_enviar(cfg, datetime.now(), estado.valor_ler(con, "email_ultimo_dia"))
    finally:
        con.close()


def test_envio_escolhe_o_caminho_pela_configuracao(tmp_path, monkeypatch):
    import json

    from impressora_prestacao import email_outlook, email_web

    chamados = []
    monkeypatch.setattr(email_web, "enviar", lambda para, assunto, html: chamados.append("web"))
    monkeypatch.setattr(email_outlook, "_enviar_no_outlook", lambda para, assunto, html: chamados.append("classico"))
    for via in ("web", "classico"):
        arq = tmp_path / f"{via}.json"
        arq.write_text(json.dumps({"para": ["a@x.com"], "assunto": "s", "html": "<p>x</p>", "erro": str(arq) + ".e",
                                   "via": via}), encoding="utf-8")  # fmt: skip
        assert email_outlook.principal_filho([str(arq)]) == 0
    assert chamados == ["web", "classico"]
    with pytest.raises(email_outlook.EnvioFalhou):
        email_outlook.enviar(["a@x.com"], "s", "h", via="outro")


def test_outlook_na_web_reconhece_a_caixa_aberta():
    from impressora_prestacao import email_web

    assert email_web.caixa_aberta("https://outlook.cloud.microsoft/mail/")
    assert email_web.caixa_aberta("https://outlook.office.com/mail/inbox")
    assert not email_web.caixa_aberta("https://login.microsoftonline.com/common/oauth2/authorize")
    assert not email_web.caixa_aberta("https://outlook.cloud.microsoft/calendar/")


def test_digital_tem_valores_e_datas(ambiente, tmp_path):
    _cfg, m = ambiente
    m.textos["d.pdf"] = "Alvará de 01/12/2026: R$ 10.000,00; honorários R$ 3.000,00; repasse R$ 7.000,00"
    assert rotina.digital(tmp_path / "d.pdf") == {"d:01/12/2026", "v:10000,00", "v:3000,00", "v:7000,00"}


def test_resolvido_na_tela_segura_a_copia_em_outra_tarefa(ambiente):
    # 11/12/2026: grupo impresso à mão e marcado "resolvido" (FEITA sem impresso_em) conta como impresso
    cfg, m = ambiente
    m.anexo("t1.pdf", id_tarefa=1)
    m.paginas["t1.pdf"] = 9  # sinalizada: imprimir à mão
    _rodar(cfg, m)
    rotina.marcar_resolvido(_grupos()[0]["id"])
    m.anexo("t2.pdf", id_tarefa=2, dt="2026-12-08 11:00:00")
    _rodar(cfg, m)
    assert m.impressos == []
    assert "já foi impressa" in _grupos()[1]["motivo"]


def test_envio_interrompido_vira_conferir_e_nao_reimprime(ambiente):
    cfg, m = ambiente
    m.anexo("a.pdf")
    _rodar(cfg, m)
    con = estado.conectar()
    try:  # simula a rotina caída durante o envio
        con.execute("UPDATE grupos SET estado=?, impresso_em=NULL", (estado.ENVIANDO,))
        con.commit()
    finally:
        con.close()
    _rodar(cfg, m)
    assert m.impressos == ["a.pdf"] and _grupos()[0]["estado"] == estado.CONFERIR


def test_grupo_sem_decisao_e_decidido_na_rodada_seguinte(ambiente):
    cfg, m = ambiente
    m.anexo("a.pdf")
    _rodar(cfg, m, imprimir=False)
    con = estado.conectar()
    try:  # simula a rotina caída entre criar o grupo e decidir
        con.execute("UPDATE grupos SET estado=NULL")
        con.commit()
    finally:
        con.close()
    _rodar(cfg, m)
    assert m.impressos == ["a.pdf"] and _grupos()[0]["estado"] == estado.FEITA


def test_erro_inesperado_no_envio_vai_para_conferir(ambiente):
    cfg, m = ambiente
    m.anexo("a.pdf")
    m.falha_impressao["a.pdf"] = OSError("driver")
    _rodar(cfg, m)
    assert _grupos()[0]["estado"] == estado.CONFERIR
    del m.falha_impressao["a.pdf"]
    _rodar(cfg, m)
    assert m.impressos == []


def test_erro_ao_listar_impressoras_nao_e_envio(monkeypatch):
    def falha():
        raise RuntimeError("spooler parado")

    monkeypatch.setattr(impressao, "impressoras", falha)
    with pytest.raises(impressao.ImpressoraIndisponivel):
        impressao._escolher("HP")


@pytest.fixture
def dpapi_falso(tmp_path, monkeypatch):
    monkeypatch.setenv("IMPRESSORA_PRESTACOES_DADOS", str(tmp_path / "dados"))
    monkeypatch.setattr(config, "padrao_banco", lambda: {})
    monkeypatch.setattr(config, "_proteger", lambda b: b"CIFRA" + bytes(reversed(b)))
    monkeypatch.setattr(config, "_desproteger", lambda b: bytes(reversed(b[5:])))


def test_senhas_do_config_ficam_cifradas_e_voltam(dpapi_falso):
    cfg = config.Config(inicio="2026-12-01 00:00:00", egarra_senha="segredo-egarra", db_senha="segredo-banco")
    config.salvar(cfg)
    texto = config.arquivo().read_text(encoding="utf-8")
    assert "segredo-egarra" not in texto and "segredo-banco" not in texto and config.PREFIXO_CIFRADO in texto
    lido = config.carregar()
    assert lido.egarra_senha == "segredo-egarra" and lido.db_senha == "segredo-banco"


def test_config_antigo_em_texto_puro_e_regravado_cifrado(dpapi_falso):
    config.arquivo().write_text(
        json.dumps({"inicio": "2026-12-01 00:00:00", "db_senha": "antiga", "egarra_senha": ""}), encoding="utf-8"
    )
    assert config.carregar().db_senha == "antiga"
    assert "antiga" not in config.arquivo().read_text(encoding="utf-8")
    assert config.carregar().db_senha == "antiga"


def test_senha_que_nao_decifra_volta_vazia(dpapi_falso, monkeypatch):
    config.salvar(config.Config(inicio="2026-12-01 00:00:00", db_senha="x"))

    def falha(_b):
        raise OSError("outro usuário")

    monkeypatch.setattr(config, "_desproteger", falha)
    assert config.carregar().db_senha == ""


def test_dpapi_de_verdade_ida_e_volta():
    pytest.importorskip("win32crypt")
    assert config.decifrar(config.cifrar("s3nha")) == ("s3nha", True)


# ---------------------------------------------------------------- conversão em duas camadas: dxpdf e, se falhar, Word
@pytest.fixture
def camadas(monkeypatch):
    """Simula as duas camadas sem abrir processo: registra a ordem e grava o PDF de quem converte."""
    situacao = {"chamadas": [], "falha": set()}

    def camada(nome):
        def f(docx, pdf, limite):
            situacao["chamadas"].append(nome)
            if nome in situacao["falha"]:
                raise conversao.ConversaoFalhou(f"{nome} quebrou")
            pdf.write_bytes(f"%PDF {nome}".encode())

        return f

    monkeypatch.setattr(conversao, "_pelo_dxpdf", camada("dxpdf"))
    monkeypatch.setattr(conversao, "_pelo_word", camada("Word"))
    return situacao


def test_conversao_dxpdf_primeiro_e_o_word_nem_abre(tmp_path, camadas):
    docx = _docx_real(tmp_path / "p.docx", ["PRESTAÇÃO DE CONTAS"])
    pdf = conversao.word_para_pdf(docx)
    assert camadas["chamadas"] == ["dxpdf"] and pdf.read_bytes() == b"%PDF dxpdf"
    assert not pdf.with_name("p.convertendo.pdf").exists()


def test_conversao_dxpdf_falha_e_o_word_converte(tmp_path, camadas):
    camadas["falha"] = {"dxpdf"}
    docx = _docx_real(tmp_path / "p.docx", ["PRESTAÇÃO DE CONTAS"])
    assert conversao.word_para_pdf(docx).read_bytes() == b"%PDF Word"
    assert camadas["chamadas"] == ["dxpdf", "Word"]


def test_conversao_as_duas_falham_e_o_motivo_traz_as_duas(tmp_path, camadas):
    camadas["falha"] = {"dxpdf", "Word"}
    docx = _docx_real(tmp_path / "p.docx", ["PRESTAÇÃO DE CONTAS"])
    with pytest.raises(conversao.ConversaoFalhou) as e:
        conversao.word_para_pdf(docx)
    assert "dxpdf: dxpdf quebrou" in str(e.value) and "Word: Word quebrou" in str(e.value)
    assert not conversao.pdf_convertido_de(docx).exists()


def test_conversao_controle_de_alteracoes_pula_o_dxpdf(tmp_path, monkeypatch):
    com = _docx_real(tmp_path / "com.docx", ["texto"], alteracao=True)
    monkeypatch.setattr(conversao, "_rodar_filho", lambda *a, **k: pytest.fail("não devia chamar o dxpdf"))
    with pytest.raises(conversao.ConversaoFalhou, match="controle de alterações"):
        conversao._pelo_dxpdf(com, tmp_path / "x.pdf", 30)


def test_conversao_filho_do_exe_usa_o_argumento_do_dxpdf(monkeypatch):
    monkeypatch.setattr(conversao.sys, "frozen", True, raising=False)
    assert conversao._comando_filho(conversao.ARGUMENTO_DXPDF, "a.docx")[1:] == ["--converter-dxpdf", "a.docx"]


def test_conversao_dxpdf_de_verdade_pelo_processo_filho(tmp_path):
    """Conversão real: o programa chamado com --converter-dxpdf, como o .exe faz."""
    pytest.importorskip("dxpdf")
    docx = _docx_real(tmp_path / "p.docx", ["PRESTAÇÃO DE CONTAS", "Valor levantado: R$ 10.000,00"])
    pdf = tmp_path / "p.pdf"
    conversao._pelo_dxpdf(docx, pdf, 30)
    assert documento.numero_de_paginas(pdf) == 1
    assert "10.000,00" in documento.extrair(pdf)
