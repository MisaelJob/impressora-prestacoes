"""A janela do programa e o ícone ao lado do relógio.

A rotina roda numa thread própria (`Trabalhador`), a cada `intervalo_min`, só quando está Ativa. A janela só lê o
estado e chama as ações; fechar a janela não para o programa (ele continua no ícone ao lado do relógio). "Sair" no
menu do ícone encerra de verdade.
"""

from __future__ import annotations

import contextlib
import logging
import os
import sys
import threading
import tkinter as tk
from datetime import datetime, timedelta
from tkinter import messagebox, ttk

from impressora_prestacao import (
    aviso,
    bancos,
    config,
    contaazul,
    egarra,
    email_outlook,
    estado,
    impressao,
    resumo,
    rotina,
    sistema,
)

log = logging.getLogger("impressora")

VERDE, CINZA, VERMELHO, LARANJA = "#1e8e3e", "#7a7a7a", "#c5221f", "#d97706"


# ------------------------------------------------------------------ trabalhador
class Trabalhador(threading.Thread):
    def __init__(self, ao_terminar_rodada, ao_avisar):
        super().__init__(daemon=True, name="rotina")
        self.acordar = threading.Event()
        self.parar = False
        self.rodando = False
        self.ultima: datetime | None = None
        self.proxima: datetime | None = None
        self.ultimo_resumo: str = ""
        self.ultimo_erro: str | None = None
        self._ao_terminar = ao_terminar_rodada
        self._ao_avisar = ao_avisar
        self._agora_pedido = False

    def verificar_agora(self):
        self._agora_pedido = True
        self.acordar.set()

    def run(self):
        while not self.parar:
            cfg = config.carregar()
            agora = datetime.now()
            if cfg.ativo:
                if self._agora_pedido or self.proxima is None or agora >= self.proxima:
                    self._agora_pedido = False
                    self._uma_rodada(cfg)
                    self.proxima = datetime.now() + timedelta(minutes=max(1, int(cfg.intervalo_min or 1)))
            else:
                self.proxima = None
            self._email_no_horario(cfg)
            self._aviso_no_horario(cfg)
            self.acordar.wait(5)
            self.acordar.clear()

    def _email_no_horario(self, cfg):
        """Resumo automático: uma vez por dia útil, depois do horário (mesmo pausado: o e-mail diz que está pausado)."""
        try:
            con = estado.conectar()
            try:
                ultimo_dia = estado.valor_ler(con, "email_ultimo_dia")
            finally:
                con.close()
            if resumo.deve_enviar(cfg, datetime.now(), ultimo_dia):
                log.info("resumo por e-mail: %s", resumo.enviar(cfg, automatico=True))
                self._ao_avisar("Resumo das prestações enviado por e-mail.")
        except Exception as e:  # noqa: BLE001 - não tenta de novo hoje; o erro fica na aba E-mail
            log.warning("resumo por e-mail: %s", e)
            self._ao_avisar(f"Não consegui enviar o resumo por e-mail: {e}")

    def _aviso_no_horario(self, cfg):
        """Aviso das prestações a pagar: uma tentativa por dia útil, depois do horário (mesmo pausado)."""
        try:
            con = estado.conectar()
            try:
                ultimo_dia = estado.valor_ler(con, "aviso_ultimo_dia")
            finally:
                con.close()
            if aviso.deve_enviar(cfg, datetime.now(), ultimo_dia):
                log.info("aviso das prestações a pagar: %s", aviso.enviar(cfg, automatico=True))
                self._ao_avisar("Aviso das prestações a pagar enviado por e-mail.")
        except Exception as e:  # noqa: BLE001 - não tenta de novo hoje; o erro fica na aba Aviso a pagar
            log.warning("aviso das prestações a pagar: %s", e)
            self._ao_avisar(f"Aviso das prestações a pagar: {e}")

    def _uma_rodada(self, cfg):
        self.rodando = True
        antes = _contar_atencao()
        try:
            r = rotina.rodar(cfg, imprimir=not os.environ.get("IMPRESSORA_PRESTACOES_SEM_PAPEL"))
            self.ultimo_erro = None
            partes = [f"{r['anexos_novos']} anexo(s) novo(s)"]
            if r["prestacoes"]:
                partes.append(f"{r['prestacoes']} prestação(ões)")
            if r["impressas"]:
                partes.append(f"{r['impressas']} impressa(s)")
            if r["erros"]:
                partes.append(f"{len(r['erros'])} com problema")
            self.ultimo_resumo = ", ".join(partes)
            log.info("rodada: %s", self.ultimo_resumo)
            self._ao_terminar(r["impressas"], max(0, _contar_atencao() - antes), None)
        except egarra.ErroEgarra as e:
            self.ultimo_erro = str(e)
            log.warning("rodada: %s", e)
            self._ao_terminar(0, 0, str(e))
        except Exception as e:  # noqa: BLE001 - a thread não pode morrer
            self.ultimo_erro = f"{type(e).__name__}: {e}"
            log.exception("rodada")
            self._ao_terminar(0, 0, self.ultimo_erro)
        finally:
            self.ultima = datetime.now()
            self.rodando = False
            with contextlib.suppress(Exception):  # o e-mail do resumo mostra a última verificação
                con = estado.conectar()
                try:
                    estado.valor_gravar(con, "ultima_rodada", self.ultima.replace(microsecond=0).isoformat(sep=" "))
                    estado.valor_gravar(con, "ultimo_erro", self.ultimo_erro)
                finally:
                    con.close()


def _contar_atencao() -> int:
    try:
        con = estado.conectar()
        try:
            g = con.execute("SELECT COUNT(*) FROM grupos WHERE estado IN (?, ?)",
                            (estado.SINALIZADA, estado.CONFERIR)).fetchone()[0]  # fmt: skip
            a = con.execute("SELECT COUNT(*) FROM anexos WHERE situacao IN (?, ?)",
                            (estado.DUVIDA, estado.DESISTIU)).fetchone()[0]  # fmt: skip
            return g + a
        finally:
            con.close()
    except Exception:  # noqa: BLE001
        return 0


# ------------------------------------------------------------------ textos da lista
def _situacao(item: dict) -> tuple[str, str]:
    """(texto da situação, etiqueta de cor)."""
    if item["tipo"] == "anexo":
        return {
            estado.DUVIDA: ("❓ É prestação? Decida", "atencao"),
            estado.BAIXANDO_ERRO: ("🔄 Baixando de novo", "neutro"),
            estado.DESISTIU: ("⚠️ Não baixou", "atencao"),
        }.get(item["situacao"], (item["situacao"] or "", "neutro"))
    e = item["estado"]
    if e == estado.FEITA:
        return ("✅ Impressa", "ok") if item.get("impresso_em") else ("✅ Resolvida", "ok")
    return {
        estado.SINALIZADA: ("⚠️ Imprimir à mão", "atencao"),
        estado.NOVA_TENTATIVA: ("🔄 Tentando de novo", "neutro"),
        estado.CONFERIR: ("❗ Conferir a impressora", "erro"),
        estado.ENVIANDO: ("📤 Enviando", "neutro"),
        "pronta": ("Teste (não impressa)", "neutro"),
    }.get(e, (e or "", "neutro"))


def _data_br(texto: str | None) -> str:
    if not texto:
        return ""
    try:
        return datetime.fromisoformat(str(texto)).strftime("%d/%m/%Y %H:%M")
    except ValueError:
        return str(texto)


def _detalhe(item: dict) -> str:
    if item["tipo"] == "anexo":
        return f"{item.get('nome_original') or item['arquivo']}: {item.get('motivo') or ''}"
    partes = []
    if item.get("paginas"):
        partes.append(f"{item['paginas']} pág.")
    if item.get("motivo"):
        partes.append(item["motivo"])
    return " · ".join(partes)


# ------------------------------------------------------------------ janela
class App:
    def __init__(self, minimizado: bool):
        self.root = tk.Tk()
        self.root.title(f"{config.NOME_PROGRAMA} {config.VERSAO}")
        self.root.geometry("1000x640")
        self.root.minsize(820, 520)
        self.root.protocol("WM_DELETE_WINDOW", self.esconder)
        self._ja_avisou_bandeja = False
        self._tiques = 0
        self._ultimo_erro_avisado = None
        self.itens: dict[str, dict] = {}
        self.icone = None

        estilo = ttk.Style(self.root)
        if "vista" in estilo.theme_names():
            estilo.theme_use("vista")
        estilo.configure("Grande.TButton", font=("Segoe UI", 11, "bold"), padding=(16, 8))
        estilo.configure("Treeview", rowheight=26, font=("Segoe UI", 10))

        self.trabalhador = Trabalhador(
            self._rodada_terminou, lambda texto: self.root.after(0, lambda: self._avisar(texto))
        )
        self._montar()
        self._carregar_config_na_tela()
        self.atualizar_lista()
        self._tique()
        self.trabalhador.start()
        self._iniciar_bandeja()
        if minimizado:
            self.root.withdraw()

    # --- montagem
    def _montar(self):
        topo = ttk.Frame(self.root, padding=(14, 12, 14, 6))
        topo.pack(fill="x")
        self.lbl_estado = tk.Label(topo, text="", font=("Segoe UI", 18, "bold"))
        self.lbl_estado.grid(row=0, column=0, rowspan=2, sticky="w", padx=(0, 18))
        self.btn_ativar = ttk.Button(topo, text="", style="Grande.TButton", command=self.alternar_ativo)
        self.btn_ativar.grid(row=0, column=1, rowspan=2, padx=4)
        ttk.Button(topo, text="Verificar agora", command=self.verificar_agora).grid(row=0, column=2, rowspan=2, padx=4)
        ttk.Button(topo, text="🔑 Entrar no eGarra", command=self.entrar_janela).grid(
            row=0, column=3, rowspan=2, padx=4
        )
        self.lbl_info = ttk.Label(topo, text="", justify="left")
        self.lbl_info.grid(row=0, column=4, rowspan=2, sticky="w", padx=(18, 0))
        self.lbl_erro = tk.Label(self.root, text="", fg=VERMELHO, font=("Segoe UI", 10), anchor="w", justify="left",
                                 wraplength=960)  # fmt: skip
        self.lbl_erro.pack(fill="x", padx=14)

        abas = ttk.Notebook(self.root)
        abas.pack(fill="both", expand=True, padx=10, pady=(4, 10))
        self.abas = abas
        abas.add(self._aba_lista(abas), text="  Prestações  ")
        abas.add(self._aba_config(abas), text="  Configurações  ")
        abas.add(self._aba_email(abas), text="  E-mail  ")
        abas.add(self._aba_aviso(abas), text="  Aviso a pagar  ")
        abas.add(self._aba_registro(abas), text="  Registro  ")
        abas.add(self._aba_ajuda(abas), text="  Como usar  ")

    def _aba_lista(self, pai):
        f = ttk.Frame(pai, padding=8)
        colunas = ("data", "cliente", "situacao", "detalhe")
        self.lista = ttk.Treeview(f, columns=colunas, show="headings", selectmode="browse")
        for c, titulo, largura in (("data", "Data", 130), ("cliente", "Cliente", 240), ("situacao", "Situação", 190),
                                   ("detalhe", "Detalhe", 420)):  # fmt: skip
            self.lista.heading(c, text=titulo)
            self.lista.column(c, width=largura, stretch=c == "detalhe")
        self.lista.tag_configure("ok", foreground=VERDE)
        self.lista.tag_configure("atencao", foreground=LARANJA)
        self.lista.tag_configure("erro", foreground=VERMELHO)
        barra = ttk.Scrollbar(f, orient="vertical", command=self.lista.yview)
        self.lista.configure(yscrollcommand=barra.set)
        self.lista.grid(row=0, column=0, sticky="nsew")
        barra.grid(row=0, column=1, sticky="ns")
        self.lista.bind("<<TreeviewSelect>>", lambda _e: self._botoes_da_selecao())
        self.lista.bind("<Double-1>", lambda _e: self.abrir_arquivo())
        f.rowconfigure(0, weight=1)
        f.columnconfigure(0, weight=1)

        botoes = ttk.Frame(f, padding=(0, 8, 0, 0))
        botoes.grid(row=1, column=0, columnspan=2, sticky="w")
        self.b_imprimir = ttk.Button(botoes, text="🖨 Imprimir", command=self.imprimir_selecionado)
        self.b_sim = ttk.Button(botoes, text="✔ É prestação: imprimir", command=self.e_prestacao)
        self.b_nao = ttk.Button(botoes, text="✖ Não é prestação", command=self.nao_e_prestacao)
        self.b_resolvido = ttk.Button(botoes, text="Marcar como resolvido", command=self.marcar_resolvido)
        self.b_baixar = ttk.Button(botoes, text="Tentar baixar de novo", command=self.baixar_de_novo)
        self.b_abrir = ttk.Button(botoes, text="Abrir arquivo", command=self.abrir_arquivo)
        for b in (self.b_imprimir, self.b_sim, self.b_nao, self.b_resolvido, self.b_baixar, self.b_abrir):
            b.pack(side="left", padx=(0, 6))
        ttk.Button(botoes, text="Abrir pasta dos arquivos",
                   command=lambda: os.startfile(config.pasta("baixados"))).pack(side="left", padx=(12, 0))  # fmt: skip
        self._botoes_da_selecao()
        return f

    def _aba_config(self, pai):
        f = ttk.Frame(pai, padding=14)
        self.campos: dict[str, tk.Variable] = {}

        def linha(r, rotulo, nome, senha=False, largura=42, dica=""):
            ttk.Label(f, text=rotulo).grid(row=r, column=0, sticky="w", pady=3)
            v = tk.StringVar()
            ttk.Entry(f, textvariable=v, width=largura, show="•" if senha else "").grid(row=r, column=1, sticky="w")
            if dica:
                ttk.Label(f, text=dica, foreground=CINZA).grid(row=r, column=2, sticky="w", padx=8)
            self.campos[nome] = v

        def titulo(r, texto):
            ttk.Label(f, text=texto, font=("Segoe UI", 11, "bold")).grid(row=r, column=0, columnspan=3, sticky="w",
                                                                          pady=(12, 2))  # fmt: skip

        titulo(0, "Impressão")
        ttk.Label(f, text="Impressora").grid(row=1, column=0, sticky="w", pady=3)
        self.v_impressora = tk.StringVar()
        self.cb_impressora = ttk.Combobox(f, textvariable=self.v_impressora, width=40, state="readonly")
        self.cb_impressora.grid(row=1, column=1, sticky="w")
        ttk.Button(f, text="Imprimir página de teste", command=self.pagina_teste).grid(row=1, column=2, sticky="w",
                                                                                      padx=8)  # fmt: skip
        linha(2, "Verificar a cada (minutos)", "intervalo_min", largura=8)
        linha(3, "Imprimir só a partir de", "inicio", largura=18, dica="dd/mm/aaaa hh:mm — anexos anteriores não saem")
        linha(4, "Limite de páginas", "limite_paginas", largura=8, dica="acima disso não imprime sozinho")

        titulo(5, "Login do eGarra (opcional)")
        linha(6, "Endereço", "egarra_url")
        linha(7, "E-mail", "egarra_email")
        linha(8, "Senha", "egarra_senha", senha=True, dica="com a senha, o programa entra sozinho se a sessão cair")

        titulo(9, "Banco de dados do eGarra (já vem preenchido)")
        linha(10, "Endereço (servidor)", "db_host")
        linha(11, "Porta", "db_porta", largura=8)
        linha(12, "Usuário", "db_usuario")
        linha(13, "Senha", "db_senha", senha=True)
        linha(14, "Nome do banco", "db_nome")

        self.v_iniciar = tk.BooleanVar()
        ttk.Checkbutton(f, text="Abrir o programa junto com o Windows", variable=self.v_iniciar).grid(
            row=15, column=0, columnspan=2, sticky="w", pady=(14, 4))  # fmt: skip

        botoes = ttk.Frame(f)
        botoes.grid(row=16, column=0, columnspan=3, sticky="w", pady=(10, 0))
        ttk.Button(botoes, text="💾 Salvar", style="Grande.TButton", command=self.salvar_config).pack(side="left")
        ttk.Button(botoes, text="Testar banco", command=self.testar_banco).pack(side="left", padx=(12, 4))
        ttk.Button(botoes, text="Testar eGarra", command=self.testar_egarra).pack(side="left", padx=4)
        return f

    def _aba_email(self, pai):
        f = ttk.Frame(pai, padding=14)
        ttk.Label(f, text="Resumo por e-mail", font=("Segoe UI", 11, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w")  # fmt: skip
        ttk.Label(f, text="Lista do que foi impresso e do que precisa de atenção. Sai pelo Outlook da conta de quem "
                  "está usando: não precisa de senha.", foreground=CINZA, wraplength=820,
                  justify="left").grid(row=1, column=0, columnspan=3, sticky="w", pady=(2, 10))  # fmt: skip
        ttk.Label(f, text="Enviar pelo").grid(row=5, column=0, sticky="nw", pady=(12, 3))
        self.v_email_via = tk.StringVar(value="web")
        vias = ttk.Frame(f)
        vias.grid(row=5, column=1, columnspan=2, sticky="w", pady=(12, 3))
        ttk.Radiobutton(vias, text="Novo Outlook / Outlook na web (recomendado)", value="web",
                        variable=self.v_email_via).grid(row=0, column=0, sticky="w")  # fmt: skip
        ttk.Button(vias, text="🔑 Entrar no Outlook", command=self.entrar_outlook).grid(row=0, column=1, padx=12)
        ttk.Radiobutton(vias, text="Outlook clássico instalado no computador", value="classico",
                        variable=self.v_email_via).grid(row=1, column=0, sticky="w", pady=(4, 0))  # fmt: skip
        ttk.Label(vias, text="No novo Outlook o login costuma entrar sozinho; se o envio pedir login, clique em "
                  "'Entrar no Outlook' uma vez.", foreground=CINZA, wraplength=700,
                  justify="left").grid(row=2, column=0, columnspan=2, sticky="w", pady=(4, 0))  # fmt: skip
        ttk.Label(f, text="Enviar para").grid(row=2, column=0, sticky="w", pady=3)
        self.v_email_para = tk.StringVar()
        ttk.Entry(f, textvariable=self.v_email_para, width=60).grid(row=2, column=1, sticky="w")
        ttk.Label(f, text="um ou mais e-mails, separados por vírgula", foreground=CINZA).grid(
            row=2, column=2, sticky="w", padx=8)  # fmt: skip
        self.v_email_auto = tk.BooleanVar()
        ttk.Checkbutton(f, text="Enviar sozinho todo dia útil (segunda a sexta)", variable=self.v_email_auto).grid(
            row=3, column=0, columnspan=2, sticky="w", pady=(8, 3))  # fmt: skip
        ttk.Label(f, text="Horário").grid(row=4, column=0, sticky="w", pady=3)
        self.v_email_hora = tk.StringVar()
        ttk.Entry(f, textvariable=self.v_email_hora, width=8).grid(row=4, column=1, sticky="w")
        botoes = ttk.Frame(f)
        botoes.grid(row=6, column=0, columnspan=3, sticky="w", pady=(14, 0))
        ttk.Button(botoes, text="💾 Salvar", style="Grande.TButton", command=self.salvar_email).pack(side="left")
        ttk.Button(botoes, text="Ver prévia", command=self.previa_email).pack(side="left", padx=(12, 4))
        ttk.Button(botoes, text="✉ Enviar agora", command=self.enviar_email).pack(side="left", padx=4)
        self.lbl_email = ttk.Label(f, text="", foreground=CINZA)
        self.lbl_email.grid(row=8, column=0, columnspan=3, sticky="w", pady=(14, 0))
        return f

    def _aba_aviso(self, pai):
        f = ttk.Frame(pai, padding=14)
        ttk.Label(f, text="Aviso das prestações a pagar", font=("Segoe UI", 11, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w")  # fmt: skip
        ttk.Label(f, text="Tabela dos repasses de prestação de contas lançados na Conta Azul e não pagos, com "
                  "vencimento de amanhã até o próximo dia útil (o mesmo aviso das 16h do financeiro). A Conta Azul é "
                  "só lida, nunca alterada. Banco e data do depósito vêm do extrato Excel (pasta BANCOS), do balão da parcela ou do texto da tarefa no eGarra. "
                  "Sai pelo Outlook escolhido na aba E-mail.", foreground=CINZA, wraplength=820,
                  justify="left").grid(row=1, column=0, columnspan=3, sticky="w", pady=(2, 10))  # fmt: skip
        conta = ttk.Frame(f)
        conta.grid(row=2, column=0, columnspan=3, sticky="w", pady=(0, 8))
        ttk.Button(conta, text="🔑 Entrar na Conta Azul", command=self.entrar_conta_azul).pack(side="left")
        ttk.Button(conta, text="Testar Conta Azul", command=self.testar_conta_azul).pack(side="left", padx=8)
        ttk.Label(conta, text="login e código de verificação uma vez; a sessão vence em cerca de uma semana",
                  foreground=CINZA).pack(side="left", padx=4)  # fmt: skip
        ttk.Label(f, text="Enviar para").grid(row=3, column=0, sticky="w", pady=3)
        self.v_aviso_para = tk.StringVar()
        ttk.Entry(f, textvariable=self.v_aviso_para, width=60).grid(row=3, column=1, sticky="w")
        ttk.Label(f, text="um ou mais e-mails, separados por vírgula", foreground=CINZA).grid(
            row=3, column=2, sticky="w", padx=8)  # fmt: skip
        self.v_aviso_auto = tk.BooleanVar()
        ttk.Checkbutton(f, text="Enviar sozinho todo dia útil (segunda a sexta)", variable=self.v_aviso_auto).grid(
            row=4, column=0, columnspan=2, sticky="w", pady=(8, 3))  # fmt: skip
        ttk.Label(f, text="Horário").grid(row=5, column=0, sticky="w", pady=3)
        self.v_aviso_hora = tk.StringVar()
        ttk.Entry(f, textvariable=self.v_aviso_hora, width=8).grid(row=5, column=1, sticky="w")
        ttk.Label(f, text="Horário na sexta").grid(row=6, column=0, sticky="w", pady=3)
        self.v_aviso_hora_sexta = tk.StringVar()
        ttk.Entry(f, textvariable=self.v_aviso_hora_sexta, width=8).grid(row=6, column=1, sticky="w")
        ttk.Label(f, text="Pasta BANCOS").grid(row=7, column=0, sticky="w", pady=3)
        self.v_pasta_bancos = tk.StringVar()
        ttk.Entry(f, textvariable=self.v_pasta_bancos, width=60).grid(row=7, column=1, sticky="w")
        ao_lado = ttk.Frame(f)
        ao_lado.grid(row=7, column=2, sticky="w", padx=8)
        ttk.Button(ao_lado, text="Procurar", command=self.procurar_pasta_bancos).pack(side="left")
        ttk.Label(ao_lado, text="vazio = o programa procura sozinho no OneDrive", foreground=CINZA).pack(
            side="left", padx=8)  # fmt: skip
        ttk.Label(f, text="Vencimento (prévia e envio agora)").grid(row=8, column=0, sticky="w", pady=(10, 3))
        escolha = ttk.Frame(f)
        escolha.grid(row=8, column=1, columnspan=2, sticky="w", pady=(10, 3))
        self.v_aviso_modo = tk.StringVar(value="auto")
        ttk.Radiobutton(escolha, text="Automático (amanhã até o próximo dia útil)", value="auto",
                        variable=self.v_aviso_modo).pack(side="left")  # fmt: skip
        ttk.Radiobutton(escolha, text="Data manual:", value="manual", variable=self.v_aviso_modo).pack(
            side="left", padx=(14, 4))  # fmt: skip
        self.v_aviso_data = tk.StringVar()
        ttk.Entry(escolha, textvariable=self.v_aviso_data, width=12).pack(side="left")
        ttk.Label(escolha, text="dd/mm/aaaa; só esse dia. O envio sozinho é sempre automático.",
                  foreground=CINZA).pack(side="left", padx=8)  # fmt: skip
        botoes = ttk.Frame(f)
        botoes.grid(row=9, column=0, columnspan=3, sticky="w", pady=(14, 0))
        ttk.Button(botoes, text="💾 Salvar", style="Grande.TButton", command=self.salvar_aviso).pack(side="left")
        ttk.Button(botoes, text="Ver prévia", command=self.previa_aviso).pack(side="left", padx=(12, 4))
        ttk.Button(botoes, text="✉ Enviar agora", command=self.enviar_aviso).pack(side="left", padx=4)
        self.lbl_aviso = ttk.Label(f, text="", foreground=CINZA)
        self.lbl_aviso.grid(row=10, column=0, columnspan=3, sticky="w", pady=(14, 0))
        return f

    def _aba_registro(self, pai):
        f = ttk.Frame(pai, padding=8)
        self.txt_registro = tk.Text(f, wrap="none", font=("Consolas", 9), state="disabled")
        barra = ttk.Scrollbar(f, orient="vertical", command=self.txt_registro.yview)
        self.txt_registro.configure(yscrollcommand=barra.set)
        self.txt_registro.grid(row=0, column=0, sticky="nsew")
        barra.grid(row=0, column=1, sticky="ns")
        f.rowconfigure(0, weight=1)
        f.columnconfigure(0, weight=1)
        b = ttk.Frame(f, padding=(0, 6, 0, 0))
        b.grid(row=1, column=0, sticky="w")
        ttk.Button(b, text="Atualizar", command=self.mostrar_registro).pack(side="left")
        ttk.Button(b, text="Abrir pasta do programa",
                   command=lambda: os.startfile(config.pasta_dados())).pack(side="left", padx=6)  # fmt: skip
        return f

    def _aba_ajuda(self, pai):
        f = ttk.Frame(pai, padding=16)
        texto = (
            "O programa imprime sozinho as prestações de contas anexadas no eGarra.\n\n"
            "1. Clique em 'Entrar no eGarra' e faça o login na janela que abrir. O programa guarda a sessão.\n"
            "2. Na aba Configurações, escolha a impressora e clique em Salvar ('Imprimir página de teste' confere).\n"
            "3. Clique em ATIVAR. Enquanto estiver ativo, ele verifica a cada minuto e imprime o que for novo.\n"
            "4. Fechar a janela não desliga o programa: ele continua no ícone perto do relógio. Para desligar, clique "
            "em PAUSAR. Para fechar de vez, clique com o botão direito no ícone e escolha Sair.\n\n"
            "Na lista de Prestações:\n"
            "• ✅ Impressa: saiu na impressora.\n"
            "• ⚠️ Imprimir à mão: o programa não imprimiu sozinho (o motivo está no Detalhe). Clique em Imprimir ou "
            "imprima pelo arquivo e use 'Marcar como resolvido'.\n"
            "• ❓ É prestação?: o programa não teve certeza. Abra o arquivo e escolha 'É prestação: imprimir' ou "
            "'Não é prestação'.\n"
            "• ❗ Conferir a impressora: o envio falhou no meio. Veja o que saiu antes de imprimir de novo.\n\n"
            "Se aparecer 'a sessão do eGarra expirou', clique de novo em 'Entrar no eGarra'. Para o programa entrar "
            "sozinho, preencha o e-mail e a senha do eGarra nas Configurações.\n\n"
            "Na aba E-mail, ponha para quem vai o resumo diário. Ele sai pela sua conta do Outlook: no novo Outlook "
            "(o padrão) ou no Outlook clássico. Se pedir login, clique em 'Entrar no Outlook' uma vez.\n\n"
            "Na aba Aviso a pagar, o programa manda a tabela das prestações a pagar (lidas da Conta Azul, só "
            "leitura). Clique em 'Entrar na Conta Azul' e faça o login e o código de verificação; repita quando "
            "aparecer que a sessão da Conta Azul venceu (cerca de uma vez por semana).\n\n"
            "Importante: deixe o programa ATIVO em uma máquina só. Duas máquinas ativas imprimem cada prestação duas "
            "vezes.\n\n"
            "Prestação em Word é convertida pelo Microsoft Word da máquina. O download usa o Microsoft Edge, que já "
            "vem no Windows."
        )
        ttk.Label(f, text=texto, wraplength=900, justify="left", font=("Segoe UI", 10)).pack(anchor="w")
        return f

    # --- estado na tela
    def _tique(self):
        cfg = config.carregar()
        t = self.trabalhador
        if t.rodando:
            self.lbl_estado.config(text="● Verificando...", fg=VERDE)
        elif cfg.ativo:
            self.lbl_estado.config(text="● ATIVO", fg=VERDE)
        else:
            self.lbl_estado.config(text="⏸ PAUSADO", fg=CINZA)
        self.btn_ativar.config(text="⏸  Pausar" if cfg.ativo else "▶  Ativar")
        linhas = [f"Impressora: {cfg.impressora or (impressao.impressora_padrao() or '—') + ' (padrão)'}"]
        linhas.append(f"Última verificação: {t.ultima:%d/%m %H:%M:%S} — {t.ultimo_resumo}" if t.ultima
                      else "Última verificação: ainda não verificou")  # fmt: skip
        if cfg.ativo and t.proxima and not t.rodando:
            linhas.append(f"Próxima: {t.proxima:%H:%M:%S}")
        self.lbl_info.config(text="\n".join(linhas))
        faltando = cfg.faltando()
        if t.ultimo_erro:
            self.lbl_erro.config(text=f"Problema na última verificação: {t.ultimo_erro}")
        elif faltando:
            self.lbl_erro.config(text="Falta preencher nas Configurações: " + ", ".join(faltando) + ".")
        else:
            self.lbl_erro.config(text="")
        self._atualizar_bandeja(cfg)
        if self._tiques % 5 == 0:  # o resultado do último e-mail (lido do banco de controle a cada 5 s)
            with contextlib.suppress(Exception):
                con = estado.conectar()
                try:
                    ultimo = estado.valor_ler(con, "email_ultimo_resultado")
                finally:
                    con.close()
                auto = f"automático às {cfg.email_hora} nos dias úteis" if cfg.email_auto else "automático desligado"
                self.lbl_email.config(text=f"Último e-mail: {ultimo or 'nenhum ainda'}  ·  {auto}")
            with contextlib.suppress(Exception):
                con = estado.conectar()
                try:
                    ultimo = estado.valor_ler(con, "aviso_ultimo_resultado")
                finally:
                    con.close()
                auto = (f"automático às {cfg.aviso_hora} (sexta, {cfg.aviso_hora_sexta}) nos dias úteis"
                        if cfg.aviso_auto else "automático desligado")  # fmt: skip
                self.lbl_aviso.config(text=f"Último aviso: {ultimo or 'nenhum ainda'}  ·  {auto}")
        self._tiques += 1
        self.root.after(1000, self._tique)

    def atualizar_lista(self):
        try:
            itens = estado.lista_para_tela()
        except Exception:  # noqa: BLE001
            log.exception("lista")
            return
        selecionado = self.lista.selection()
        self.lista.delete(*self.lista.get_children())
        self.itens = {}
        for item in itens:
            chave = f"g{item['id']}" if item["tipo"] == "grupo" else f"a{item['arquivo']}"
            texto, cor = _situacao(item)
            data = item.get("impresso_em") or item.get("decidido_em") or item.get("criado_em") or item.get("visto_em")
            valores = (_data_br(data), item.get("contratante") or "", texto, _detalhe(item))
            self.lista.insert("", "end", iid=chave, tags=(cor,), values=valores)
            self.itens[chave] = item
        if selecionado and selecionado[0] in self.itens:
            self.lista.selection_set(selecionado[0])
        self._botoes_da_selecao()

    def _selecionado(self) -> dict | None:
        s = self.lista.selection()
        return self.itens.get(s[0]) if s else None

    def _botoes_da_selecao(self):
        item = self._selecionado()
        grupo = item is not None and item["tipo"] == "grupo"
        duvida = item is not None and item["tipo"] == "anexo" and item["situacao"] == estado.DUVIDA
        sem_baixar = item is not None and item["tipo"] == "anexo" and item["situacao"] in (estado.BAIXANDO_ERRO,
                                                                                         estado.DESISTIU)  # fmt: skip
        tem_arquivo = item is not None and rotina.arquivo_do_item(item) is not None

        def ligar(b, sim):
            b.state(["!disabled"] if sim else ["disabled"])

        ligar(self.b_imprimir, grupo and tem_arquivo)
        ligar(self.b_sim, duvida)
        ligar(self.b_nao, duvida)
        ligar(self.b_resolvido, grupo and item["estado"] != estado.FEITA)
        ligar(self.b_baixar, sem_baixar)
        ligar(self.b_abrir, tem_arquivo)

    def mostrar_registro(self):
        try:
            linhas = sistema.arquivo_de_registro().read_text(encoding="utf-8", errors="replace").splitlines()[-400:]
        except OSError:
            linhas = ["(sem registro ainda)"]
        self.txt_registro.config(state="normal")
        self.txt_registro.delete("1.0", "end")
        self.txt_registro.insert("end", "\n".join(linhas))
        self.txt_registro.see("end")
        self.txt_registro.config(state="disabled")

    # --- rodada
    def _rodada_terminou(self, impressas: int, atencao: int, erro: str | None):
        def na_tela():
            self.atualizar_lista()
            if impressas:
                self._avisar(f"{impressas} prestação(ões) de contas impressa(s).")
            if atencao:
                self._avisar(f"{atencao} prestação(ões) precisam de atenção. Abra o programa para ver.")
            if erro and erro != self._ultimo_erro_avisado:  # avisa uma vez cada problema novo (ex.: sessão expirou)
                self._avisar(erro)
            self._ultimo_erro_avisado = erro

        self.root.after(0, na_tela)

    def alternar_ativo(self):
        cfg = config.carregar()
        if not cfg.ativo and cfg.faltando():
            messagebox.showwarning(config.NOME_PROGRAMA, "Antes de ativar, preencha nas Configurações: "
                                   + ", ".join(cfg.faltando()) + ".")  # fmt: skip
            self.abas.select(1)
            return
        cfg.ativo = not cfg.ativo
        config.salvar(cfg)
        log.info("programa %s", "ATIVADO" if cfg.ativo else "PAUSADO")
        self.trabalhador.proxima = None
        self.trabalhador.acordar.set()

    def verificar_agora(self):
        cfg = config.carregar()
        if not cfg.ativo:
            messagebox.showinfo(config.NOME_PROGRAMA, "O programa está PAUSADO. Clique em Ativar para ele verificar.")
            return
        self.trabalhador.verificar_agora()

    # --- ações em segundo plano (não travam a janela)
    def _em_segundo_plano(self, funcao, ok_msg=True, depois=None):
        self.root.config(cursor="watch")

        def rodar():
            try:
                resultado, erro = funcao(), None
            except Exception as e:  # noqa: BLE001
                resultado, erro = None, e
                if not isinstance(e, (egarra.ErroEgarra, impressao.ImpressoraIndisponivel, rotina.PaginasDemais)):
                    log.exception("ação da tela")

            def na_tela():
                self.root.config(cursor="")
                if erro is not None:
                    if depois:
                        depois(None, erro)
                    else:
                        messagebox.showerror(config.NOME_PROGRAMA, str(erro) or type(erro).__name__)
                else:
                    if ok_msg and resultado:
                        messagebox.showinfo(config.NOME_PROGRAMA, str(resultado))
                    if depois:
                        depois(resultado, None)
                self.atualizar_lista()

            self.root.after(0, na_tela)

        threading.Thread(target=rodar, daemon=True).start()

    def imprimir_selecionado(self, forcar=False):
        item = self._selecionado()
        if not item:
            return
        cfg = config.carregar()

        def depois(_r, erro):
            if isinstance(erro, rotina.PaginasDemais):
                if messagebox.askyesno(config.NOME_PROGRAMA, f"Este arquivo {erro}. Imprimir mesmo assim?"):
                    self.imprimir_selecionado(forcar=True)
            elif erro is not None:
                messagebox.showerror(config.NOME_PROGRAMA, str(erro))

        if (
            item.get("impresso_em")
            and not forcar
            and not messagebox.askyesno(config.NOME_PROGRAMA, "Esta prestação já foi impressa. Imprimir de novo?")
        ):
            return
        self._em_segundo_plano(lambda: rotina.imprimir_grupo(cfg, item["id"], forcar), depois=depois)

    def e_prestacao(self):
        item = self._selecionado()
        if item:
            cfg = config.carregar()
            self._em_segundo_plano(lambda: rotina.anexo_e_prestacao(cfg, item["arquivo"]))

    def nao_e_prestacao(self):
        item = self._selecionado()
        if item:
            self._em_segundo_plano(lambda: rotina.anexo_nao_e_prestacao(item["arquivo"]), ok_msg=False)

    def marcar_resolvido(self):
        item = self._selecionado()
        if item and messagebox.askyesno(config.NOME_PROGRAMA, "Marcar como resolvida (já impressa à mão)?"):
            self._em_segundo_plano(lambda: rotina.marcar_resolvido(item["id"]), ok_msg=False)

    def baixar_de_novo(self):
        item = self._selecionado()
        if item:
            rotina.tentar_download_de_novo(item["arquivo"])
            self.trabalhador.verificar_agora()
            self.atualizar_lista()

    def abrir_arquivo(self):
        item = self._selecionado()
        arquivo = rotina.arquivo_do_item(item) if item else None
        if arquivo:
            os.startfile(arquivo)

    # --- configurações
    def _carregar_config_na_tela(self):
        cfg = config.carregar()
        for nome, v in self.campos.items():
            valor = getattr(cfg, nome)
            if nome == "inicio":
                valor = _data_br(valor)
            v.set(str(valor))
        try:
            lista = impressao.impressoras()
        except Exception:  # noqa: BLE001
            lista = []
        self.cb_impressora["values"] = ["(impressora padrão do Windows)", *lista]
        self.v_impressora.set(cfg.impressora or "(impressora padrão do Windows)")
        self.v_iniciar.set(sistema.inicia_com_windows())
        self.v_email_para.set(cfg.email_para)
        self.v_email_auto.set(cfg.email_auto)
        self.v_email_hora.set(cfg.email_hora)
        self.v_email_via.set(cfg.email_via if cfg.email_via in email_outlook.VIAS else "web")
        self.v_aviso_para.set(cfg.aviso_para)
        self.v_aviso_auto.set(cfg.aviso_auto)
        self.v_aviso_hora.set(cfg.aviso_hora)
        self.v_aviso_hora_sexta.set(cfg.aviso_hora_sexta)
        self.v_pasta_bancos.set(cfg.pasta_bancos)

    # --- e-mail do resumo
    def _email_da_tela(self) -> config.Config:
        cfg = config.carregar()
        para = ", ".join(resumo.destinatarios(self.v_email_para.get()))
        resumo.hora_do_envio(self.v_email_hora.get())
        if self.v_email_auto.get() and not para:
            raise ValueError("Para enviar sozinho, preencha para quem vai o e-mail.")
        cfg.email_para, cfg.email_auto, cfg.email_hora = para, self.v_email_auto.get(), self.v_email_hora.get().strip()
        cfg.email_via = self.v_email_via.get()
        return cfg

    def entrar_outlook(self):
        from impressora_prestacao import email_web

        messagebox.showinfo(config.NOME_PROGRAMA, "Vai abrir o Edge no Outlook. Se pedir, entre com a sua conta; a "
                            "janela fecha sozinha quando a caixa de entrada abrir (espera até 5 minutos).")  # fmt: skip
        self._em_segundo_plano(email_web.entrar_com_janela)

    def salvar_email(self):
        try:
            cfg = self._email_da_tela()
        except ValueError as e:
            messagebox.showerror(config.NOME_PROGRAMA, str(e))
            return
        config.salvar(cfg)
        self.v_email_para.set(cfg.email_para)
        log.info("configuração do e-mail salva")
        messagebox.showinfo(config.NOME_PROGRAMA, "E-mail salvo.")

    def previa_email(self):
        import tempfile

        assunto, html = resumo.previa(config.carregar())
        arquivo = os.path.join(tempfile.gettempdir(), "impressora-prestacoes-previa.html")
        with open(arquivo, "w", encoding="utf-8") as f:
            f.write(
                f"<html><head><meta charset='utf-8'><title>{assunto}</title></head><body>"
                f"<p style='font-family:Segoe UI;color:#555'>Assunto: <b>{assunto}</b></p><hr>{html}</body></html>"
            )
        os.startfile(arquivo)

    def enviar_email(self):
        try:
            cfg = self._email_da_tela()
        except ValueError as e:
            messagebox.showerror(config.NOME_PROGRAMA, str(e))
            return
        if not cfg.email_para:
            messagebox.showwarning(config.NOME_PROGRAMA, "Preencha para quem vai o e-mail.")
            return
        if not messagebox.askyesno(config.NOME_PROGRAMA, f"Enviar agora o resumo para {cfg.email_para}?"):
            return
        config.salvar(cfg)
        self._em_segundo_plano(lambda: resumo.enviar(cfg))

    # --- aviso das prestações a pagar
    def _aviso_da_tela(self) -> config.Config:
        cfg = config.carregar()
        para = ", ".join(resumo.destinatarios(self.v_aviso_para.get()))
        aviso.hora_do_envio(self.v_aviso_hora.get())
        aviso.hora_do_envio(self.v_aviso_hora_sexta.get())
        if self.v_aviso_auto.get() and not para:
            raise ValueError("Para enviar sozinho, preencha para quem vai o aviso.")
        cfg.aviso_para, cfg.aviso_auto = para, self.v_aviso_auto.get()
        cfg.aviso_hora, cfg.aviso_hora_sexta = self.v_aviso_hora.get().strip(), self.v_aviso_hora_sexta.get().strip()
        cfg.pasta_bancos = self.v_pasta_bancos.get().strip()
        return cfg

    def salvar_aviso(self):
        try:
            cfg = self._aviso_da_tela()
        except ValueError as e:
            messagebox.showerror(config.NOME_PROGRAMA, str(e))
            return
        config.salvar(cfg)
        self.v_aviso_para.set(cfg.aviso_para)
        log.info("configuração do aviso salva")
        if cfg.pasta_bancos and not os.path.isdir(cfg.pasta_bancos):
            messagebox.showwarning(config.NOME_PROGRAMA, "Aviso salvo, mas o que está em Pasta BANCOS não é uma pasta "
                                   "que exista. Apague o campo ou clique em Procurar; enquanto isso o programa "
                                   "procura a pasta sozinho.")  # fmt: skip
            return
        messagebox.showinfo(config.NOME_PROGRAMA, "Aviso salvo.")

    def procurar_pasta_bancos(self):
        def depois(achada, erro):
            if erro is not None:
                messagebox.showerror(config.NOME_PROGRAMA, f"A busca falhou: {erro}")
            elif achada:
                self.v_pasta_bancos.set(str(achada))
                messagebox.showinfo(config.NOME_PROGRAMA, f"Achei a pasta BANCOS:\n{achada}\n\nClique em Salvar para "
                                    "guardar (com o campo vazio o programa também acha sozinho).")  # fmt: skip
            else:
                messagebox.showwarning(config.NOME_PROGRAMA, "Não achei a pasta BANCOS no OneDrive desta máquina. Cole "
                                       "o caminho dela no campo e clique em Salvar.")  # fmt: skip

        self._em_segundo_plano(bancos.achar, ok_msg=False, depois=depois)

    def entrar_conta_azul(self):
        messagebox.showinfo(config.NOME_PROGRAMA, "Vai abrir o Edge na Conta Azul. Entre com a conta do escritório "
                            "e o código de verificação; a janela fecha sozinha quando o login terminar (espera até "
                            "10 minutos).")  # fmt: skip
        self._em_segundo_plano(contaazul.entrar_com_janela)

    def testar_conta_azul(self):
        self._em_segundo_plano(contaazul.testar)

    def _vencimento_aviso(self):
        """None no modo automático; a data digitada no manual (ValueError se estiver errada)."""
        if self.v_aviso_modo.get() != "manual":
            return None
        return aviso.ler_data(self.v_aviso_data.get())

    def previa_aviso(self):
        import tempfile

        def abrir(resultado, erro):
            if erro is not None:
                messagebox.showerror(config.NOME_PROGRAMA, str(erro))
                return
            assunto, html, _problema = resultado
            arquivo = os.path.join(tempfile.gettempdir(), "impressora-prestacoes-aviso.html")
            with open(arquivo, "w", encoding="utf-8") as f:
                f.write(
                    f"<html><head><meta charset='utf-8'><title>{assunto}</title></head><body>"
                    f"<p style='font-family:Segoe UI;color:#555'>Assunto: <b>{assunto}</b></p><hr>{html}</body></html>"
                )
            os.startfile(arquivo)

        cfg = config.carregar()
        try:
            vencimento = self._vencimento_aviso()
        except ValueError as e:
            messagebox.showerror(config.NOME_PROGRAMA, str(e))
            return
        self._em_segundo_plano(lambda: aviso.preparar(cfg, vencimento=vencimento), ok_msg=False, depois=abrir)

    def enviar_aviso(self):
        try:
            cfg = self._aviso_da_tela()
            vencimento = self._vencimento_aviso()
        except ValueError as e:
            messagebox.showerror(config.NOME_PROGRAMA, str(e))
            return
        if not cfg.aviso_para:
            messagebox.showwarning(config.NOME_PROGRAMA, "Preencha para quem vai o aviso.")
            return
        quando = f" (vencimento {vencimento:%d/%m/%Y})" if vencimento else ""
        if not messagebox.askyesno(config.NOME_PROGRAMA, f"Enviar agora o aviso das prestações a pagar{quando} "
                                   f"para {cfg.aviso_para}?"):  # fmt: skip
            return
        config.salvar(cfg)
        self._em_segundo_plano(lambda: aviso.enviar(cfg, vencimento=vencimento))

    def _config_da_tela(self) -> config.Config:
        cfg = config.carregar()
        novo = config.Config(**{**cfg.__dict__})
        for nome, v in self.campos.items():
            texto = v.get().strip() if "senha" not in nome else v.get()
            if nome in ("intervalo_min", "limite_paginas", "db_porta"):
                try:
                    numero = int(texto)
                    if numero < 1:
                        raise ValueError
                except ValueError as e:
                    raise ValueError(f"'{texto}' não é um número válido.") from e
                setattr(novo, nome, numero)
            elif nome == "inicio":
                try:
                    novo.inicio = datetime.strptime(texto, "%d/%m/%Y %H:%M").isoformat(sep=" ")
                except ValueError as e:
                    raise ValueError("Data de início: use o formato dd/mm/aaaa hh:mm (ex.: 08/12/2026 09:00).") from e
            else:
                setattr(novo, nome, texto)
        escolhida = self.v_impressora.get()
        novo.impressora = "" if escolhida.startswith("(") else escolhida
        return novo

    def salvar_config(self):
        try:
            novo = self._config_da_tela()
        except ValueError as e:
            messagebox.showerror(config.NOME_PROGRAMA, str(e))
            return
        antigo = config.carregar()
        if novo.inicio != antigo.inicio:
            if novo.inicio < antigo.inicio and not messagebox.askyesno(
                config.NOME_PROGRAMA,
                f"O programa vai procurar prestações anexadas desde {_data_br(novo.inicio)}. As que ele já viu não "
                "saem de novo, mas as outras desse período podem ser impressas agora. Continuar?",
            ):
                return
            con = estado.conectar()
            try:
                estado.zerar_cursores(con)
            finally:
                con.close()
        config.salvar(novo)
        try:
            sistema.definir_inicio_com_windows(self.v_iniciar.get())
        except OSError as e:
            messagebox.showwarning(config.NOME_PROGRAMA, f"Não consegui mudar o início com o Windows: {e}")
        log.info("configurações salvas")
        messagebox.showinfo(config.NOME_PROGRAMA, "Configurações salvas.")

    def _com_tela(self, funcao):
        """Roda um teste com o que está na tela (mesmo sem salvar), em segundo plano."""
        try:
            cfg = self._config_da_tela()
        except ValueError as e:
            messagebox.showerror(config.NOME_PROGRAMA, str(e))
            return
        self._em_segundo_plano(lambda: funcao(cfg))

    def testar_banco(self):
        self._com_tela(egarra.testar_banco)

    def testar_egarra(self):
        def teste(cfg):
            with rotina.trava:
                return egarra.testar_egarra(cfg)

        self._com_tela(teste)

    def entrar_janela(self):
        def entrar(cfg):
            with rotina.trava:
                return egarra.entrar_com_janela(cfg)

        messagebox.showinfo(config.NOME_PROGRAMA, "Vai abrir o Edge na tela de login do eGarra. Entre normalmente; "
                            "a janela fecha sozinha depois do login (espera até 5 minutos).")  # fmt: skip
        self._com_tela(entrar)

    def pagina_teste(self):
        escolhida = self.v_impressora.get()
        nome = None if escolhida.startswith("(") else escolhida
        self._em_segundo_plano(lambda: impressao.pagina_de_teste(nome))

    # --- janela e ícone
    def mostrar(self):
        self.root.deiconify()
        self.root.lift()
        self.root.focus_force()
        self.atualizar_lista()

    def esconder(self):
        self.root.withdraw()
        if not self._ja_avisou_bandeja:
            self._ja_avisou_bandeja = True
            estado_txt = "continua ATIVO" if config.carregar().ativo else "está PAUSADO"
            self._avisar(f"O programa {estado_txt} no ícone perto do relógio.")

    def sair(self):
        if config.carregar().ativo and not messagebox.askyesno(
            config.NOME_PROGRAMA, "O programa está ATIVO. Fechando, ele para de imprimir até ser aberto de novo. Sair?"
        ):
            return
        self.trabalhador.parar = True
        self.trabalhador.acordar.set()
        if self.icone:
            self.icone.stop()
        self.root.destroy()

    def _avisar(self, texto: str):
        try:
            if self.icone:
                self.icone.notify(texto, config.NOME_PROGRAMA)
        except Exception:  # noqa: BLE001
            pass

    def _iniciar_bandeja(self):
        try:
            import pystray
        except ImportError:
            return
        self._img_ativo, self._img_pausado = _imagem_icone(VERDE), _imagem_icone(CINZA)

        def na_tela(funcao):
            return lambda *_: self.root.after(0, funcao)

        menu = pystray.Menu(
            pystray.MenuItem("Abrir", na_tela(self.mostrar), default=True),
            pystray.MenuItem(
                lambda _i: "Pausar" if config.carregar().ativo else "Ativar", na_tela(self.alternar_ativo)
            ),
            pystray.MenuItem("Verificar agora", na_tela(self.verificar_agora)),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("Sair", na_tela(self._sair_pelo_icone)),
        )
        self.icone = pystray.Icon("ImpressoraPrestacoes", self._img_pausado, config.NOME_PROGRAMA, menu)
        self.icone.run_detached()

    def _sair_pelo_icone(self):
        self.mostrar()
        self.sair()

    def _atualizar_bandeja(self, cfg):
        if not self.icone:
            return
        try:
            self.icone.icon = self._img_ativo if cfg.ativo else self._img_pausado
            self.icone.title = f"{config.NOME_PROGRAMA}: {'ATIVO' if cfg.ativo else 'PAUSADO'}"
        except Exception:  # noqa: BLE001
            pass

    def rodar(self):
        self.root.mainloop()


def _imagem_icone(cor: str):
    from PIL import Image, ImageDraw

    img = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((6, 22, 58, 48), radius=6, fill=cor)  # corpo da impressora
    d.rectangle((16, 8, 48, 24), fill="white", outline=cor, width=3)  # folha entrando
    d.rectangle((16, 40, 48, 60), fill="white", outline=cor, width=3)  # folha saindo
    d.line((22, 48, 42, 48), fill=cor, width=2)
    d.line((22, 54, 38, 54), fill=cor, width=2)
    return img


def autoteste(argv: list[str]) -> int:
    """Confere, sem login e sem imprimir, as peças que o pacote precisa: bibliotecas, impressoras, o Edge abrindo a
    tela de login do eGarra e (com um .docx) a conversão (dxpdf e, se falhar, Word). Grava um JSON em `argv[0]`."""
    import json
    from pathlib import Path

    from impressora_prestacao import conversao, documento

    saida: dict = {}

    def passo(nome, funcao):
        try:
            saida[nome] = {"ok": True, "resultado": funcao()}
        except Exception as e:  # noqa: BLE001
            saida[nome] = {"ok": False, "erro": f"{type(e).__name__}: {e}"}

    def bibliotecas():
        import dxpdf  # noqa: F401
        import pdfplumber  # noqa: F401
        import pymysql  # noqa: F401
        import pypdfium2  # noqa: F401
        import pystray  # noqa: F401

        return "ok"

    def edge():
        cfg = config.Config()
        with egarra.Navegador(cfg) as nav:
            nav.page.goto(egarra._base(cfg) + egarra.CAMINHO_LOGIN)
            return {"url": nav.page.url, "tela_de_login": egarra.caiu_no_login(nav.page.url)}

    passo("bibliotecas", bibliotecas)
    passo("impressoras", lambda: {"padrao": impressao.impressora_padrao(), "todas": impressao.impressoras()})
    passo("edge_egarra", edge)
    if len(argv) > 1:
        docx = Path(argv[1])
        passo("word", lambda: str(conversao.word_para_pdf(docx)))
        passo("paginas", lambda: documento.numero_de_paginas(conversao.pdf_convertido_de(docx)))
    Path(argv[0]).write_text(json.dumps(saida, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0 if all(v["ok"] for v in saida.values()) else 1


def main(argv: list[str] | None = None) -> int:
    from impressora_prestacao import conversao

    argv = list(sys.argv[1:] if argv is None else argv)
    if argv and argv[0] == conversao.ARGUMENTO:  # processo filho da conversão do Word
        return conversao.principal_filho(argv[1:])
    if argv and argv[0] == conversao.ARGUMENTO_DXPDF:  # processo filho da conversão pelo dxpdf
        return conversao.principal_filho_dxpdf(argv[1:])
    if argv and argv[0] == email_outlook.ARGUMENTO:  # processo filho do envio pelo Outlook
        return email_outlook.principal_filho(argv[1:])
    if argv and argv[0] == "--autoteste":  # diagnóstico sem login: <arquivo de saída .json> [<.docx para converter>]
        return autoteste(argv[1:])
    sistema.configurar_registro()
    if not sistema.uma_copia_so():
        raiz = tk.Tk()
        raiz.withdraw()
        messagebox.showinfo(config.NOME_PROGRAMA, "O programa já está aberto: procure o ícone perto do relógio.")
        return 0
    log.info("programa aberto (versão %s)", config.VERSAO)
    App(minimizado="--minimizado" in argv).rodar()
    log.info("programa fechado")
    return 0
