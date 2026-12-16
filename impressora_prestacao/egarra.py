"""eGarra, só leitura: acha os anexos novos no banco e baixa os arquivos pelo navegador.

Banco: as mesmas consultas da câmera 2 do projeto (`recebimentos/deteccao.py`, 08/12/2026). A sessão do banco
abre em `TRANSACTION READ ONLY` e só aceita SELECT.

Download: o mesmo caminho do projeto (`recebimentos/anexos.py`), com o **Microsoft Edge que já vem no Windows**
(Playwright, canal `msedge`), escondido, com um perfil próprio do programa. Se a sessão caiu, entra sozinho com o
e-mail e a senha da configuração (até 3 tentativas por dia, para não bloquear a conta). Um filtro deixa sair para o
eGarra só leitura (GET) e o envio do formulário de login.
"""

from __future__ import annotations

import contextlib
import re
from datetime import date
from pathlib import Path
from urllib.parse import urlsplit

from impressora_prestacao import config, estado

CLASSIFICACOES_PRESTACAO = (59, 60, 61)  # 59, 60 e 61: prestação de contas (alvará, RPV...)
IDS_FINANCEIRO = (298, 5008, 5361)  # Simone Bacelar, Aline Priscila Rambo Lopes, Misael Bastos
OBJETO_ACORDO_PARCELADO = 52  # Verificar Cumprimento de Acordo Parcelado

_FILTRO_PORTA = f"""(
    t.id_tarefa_classificacao IN {CLASSIFICACOES_PRESTACAO}
    OR (
        t.descricao LIKE '%%cebemos%%'
        AND t.descricao REGEXP '[0-9]{{1,2}}/[0-9]{{2}}'
        AND (
            t.id_responsavel IN {IDS_FINANCEIRO} OR t.id_revisor IN {IDS_FINANCEIRO}
            OR t.id_cadastro IN {IDS_FINANCEIRO} OR t.id_atualiza IN {IDS_FINANCEIRO}
            OR t.id_conclusao IN {IDS_FINANCEIRO}
        )
    )
    OR t.id_tarefa_objeto = {OBJETO_ACORDO_PARCELADO}
)"""

TABELA_TAREFA = "gar_contacts_arquivo"
TABELA_PARCELA = "gar_faturamento_parcelas_arquivo"


class ErroEgarra(Exception):
    """Falha prevista, com uma mensagem para a tela."""


# ------------------------------------------------------------------ banco
def _conectar(cfg: config.Config):
    import pymysql

    try:
        return pymysql.connect(
            host=cfg.db_host.strip(), port=int(cfg.db_porta or 3306), user=cfg.db_usuario.strip(),
            password=cfg.db_senha, database=cfg.db_nome.strip(), cursorclass=pymysql.cursors.DictCursor,
            charset="utf8mb4", connect_timeout=10, read_timeout=120,
            init_command="SET SESSION TRANSACTION READ ONLY",
        )  # fmt: skip
    except Exception as e:  # 11/12/2026: sem o texto do driver, que traz endereço e usuário do banco
        codigo = e.args[0] if e.args and isinstance(e.args[0], int) else None
        raise ErroEgarra(
            f"Não consegui conectar ao banco do eGarra ({type(e).__name__}{f' {codigo}' if codigo else ''}). "
            "Confira a rede ou a VPN."
        ) from None


def consultar(cfg: config.Config, sql: str, params=()) -> list[dict]:
    if not sql.lstrip().lower().startswith("select"):
        raise ValueError("Só consultas de leitura.")
    con = _conectar(cfg)
    try:
        with con.cursor() as cur:
            cur.execute(sql, params or None)
            return list(cur.fetchall())
    finally:
        con.close()


def testar_banco(cfg: config.Config) -> str:
    r = consultar(cfg, "SELECT NOW() AS agora, (SELECT COUNT(*) FROM gar_tarefa) AS tarefas")
    return f"Banco OK (hora do servidor: {r[0]['agora']})."


def _anexos_da_tarefa(cfg, tipo: str, desde: str) -> list[dict]:
    return consultar(
        cfg,
        f"""
        SELECT a.id AS id_anexo, a.id_tarefa, a.nome_arquivo, a.arquivo, a.dt_cadastro,
               t.id_caso, ct.nome AS contratante
        FROM gar_contacts_arquivo a
        JOIN gar_tarefa t ON t.id = a.id_tarefa
        LEFT JOIN gar_contacts ct ON ct.id = t.id_contacts
        WHERE a.tipo = %s AND t.id_excluido = 0 AND a.dt_cadastro > %s AND {_FILTRO_PORTA}
        ORDER BY a.dt_cadastro
        """,
        (tipo, desde),
    )


def anexos_de_encerramento(cfg, desde: str) -> list[dict]:
    """Anexos no encerramento das tarefas de prestação."""
    return _anexos_da_tarefa(cfg, "tarefa_encerrar", desde)


def anexos_de_andamento(cfg, desde: str) -> list[dict]:
    """Anexos nos andamentos das tarefas de prestação (o lugar mais comum)."""
    return _anexos_da_tarefa(cfg, "movimentacao", desde)


def anexos_de_parcela(cfg, desde: str) -> list[dict]:
    """Anexos das parcelas: sem classificação para filtrar; o conteúdo decide."""
    return consultar(
        cfg,
        """
        SELECT a.id AS id_anexo, a.id_faturamento_parcelas AS id_parcela, a.nome_arquivo, a.arquivo,
               a.dt_cadastro, fp.id_caso, ct.nome AS contratante
        FROM gar_faturamento_parcelas_arquivo a
        JOIN gar_faturamento_parcelas fp ON fp.id = a.id_faturamento_parcelas
        LEFT JOIN gar_contacts ct ON ct.id = fp.id_cliente
        WHERE a.dt_cadastro > %s
        ORDER BY a.dt_cadastro
        """,
        (desde,),
    )


# 10/12/2026 (Misael: "não importa onde foi postada a prestação, tem que imprimir e identificar"): os PDF/Word da
# `gar_contacts_arquivo` fora das tarefas de prestação (andamento do caso ou do processo sem tarefa, tarefa de outra
# classificação, documentos da tarefa, anexo do caso). As mesmas regras do projeto (`recebimentos/deteccao.py`).
EXTENSOES_DOCUMENTO = ("pdf", "docx", "doc", "odt", "rtf")
LIMITE_OUTRO_LUGAR = 20  # por rodada: ~230 documentos por dia, ~1,9 s cada (medido em 10/12/2026)


def anexos_em_outro_lugar(cfg, desde: str) -> list[dict]:
    """Os PDF/Word cadastrados a partir de `desde` que as fontes de tarefa não cobrem, no máximo
    `LIMITE_OUTRO_LUGAR`. `>=`: o lote pode cortar um segundo ao meio; o que já foi visto a rodada pula (pelo nome do
    arquivo)."""
    return consultar(
        cfg,
        f"""
        SELECT a.id AS id_anexo, NULLIF(a.id_tarefa, 0) AS id_tarefa, a.nome_arquivo, a.arquivo, a.dt_cadastro,
               COALESCE(NULLIF(a.id_caso, 0), t.id_caso) AS id_caso, ct.nome AS contratante
        FROM gar_contacts_arquivo a
        LEFT JOIN gar_tarefa t ON t.id = a.id_tarefa AND a.id_tarefa > 0
        LEFT JOIN gar_caso ca ON ca.id = COALESCE(NULLIF(a.id_caso, 0), t.id_caso)
        LEFT JOIN gar_contratacao co ON co.id = ca.id_contratacao
        LEFT JOIN gar_contacts ct ON ct.id = COALESCE(NULLIF(t.id_contacts, 0), co.id_contacts)
        WHERE a.dt_cadastro >= %s
          AND LOWER(SUBSTRING_INDEX(a.arquivo, '.', -1)) IN {EXTENSOES_DOCUMENTO}
          AND COALESCE(t.id_excluido, 0) = 0
          AND NOT COALESCE(a.tipo IN ('tarefa_encerrar', 'movimentacao') AND a.id_tarefa > 0 AND {_FILTRO_PORTA}, 0)
        ORDER BY a.dt_cadastro, a.id
        LIMIT {LIMITE_OUTRO_LUGAR}
        """,
        (desde,),
    )


# ------------------------------------------------------------------ navegador
CAMINHO_LOGIN = "/financeiro/login"
CAMINHO_TESTE = "/tarefas"  # tela que exige login
MAX_LOGIN_DIA = 3


def _base(cfg) -> str:
    return (cfg.egarra_url or "https://egarra.garrastazu.adv.br").strip().rstrip("/")


def caiu_no_login(url: str) -> bool:
    return urlsplit(url or "").path.rstrip("/").endswith(CAMINHO_LOGIN)


def permitida(base: str, metodo: str, url: str, login: bool) -> bool:
    """Só leitura: GET/HEAD/OPTIONS sempre; POST só o do formulário de login, só durante o login."""
    if metodo in ("GET", "HEAD", "OPTIONS"):
        return True
    partes = urlsplit(url)
    return login and metodo == "POST" and partes.netloc == urlsplit(base).netloc and partes.path == CAMINHO_LOGIN


def url_do_anexo(cfg, tabela: str, arquivo: str, id_tarefa: int | None) -> str:
    if tabela == TABELA_TAREFA:  # 10/12/2026: sem tarefa, o mesmo caminho sem o parâmetro (testado no eGarra)
        return f"{_base(cfg)}/download/contacts/{arquivo}" + (f"?tarefa={id_tarefa}" if id_tarefa else "")
    return f"{_base(cfg)}/download/parcelas/{arquivo}"


def nome_seguro(arquivo: str) -> str:
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", arquivo)[:180]


class Navegador:
    """Edge escondido com o perfil do programa. Use com `with`. Todos os métodos na mesma thread."""

    def __init__(self, cfg: config.Config, visivel: bool = False):
        self.cfg, self.visivel = cfg, visivel
        self._pw = self._ctx = self.page = None
        self._login_liberado = False

    def __enter__(self):
        from playwright.sync_api import sync_playwright

        self._pw = sync_playwright().start()
        try:
            self._ctx = self._pw.chromium.launch_persistent_context(
                user_data_dir=str(config.pasta("perfil_navegador")), channel="msedge", headless=not self.visivel,
                accept_downloads=True, viewport={"width": 1300, "height": 850},
            )  # fmt: skip
        except Exception as e:
            self._pw.stop()
            raise ErroEgarra(
                f"Não consegui abrir o Microsoft Edge ({type(e).__name__}). Ele vem com o Windows: confira se está "
                "instalado e atualizado."
            ) from e
        if not self.visivel:
            self._ctx.route("**/*", self._filtro)
        self.page = self._ctx.pages[0] if self._ctx.pages else self._ctx.new_page()
        return self

    def __exit__(self, *_):
        with contextlib.suppress(Exception):
            self._ctx.close()
        with contextlib.suppress(Exception):
            self._pw.stop()

    def _filtro(self, route, request):
        if permitida(_base(self.cfg), request.method, request.url, self._login_liberado):
            return route.continue_()
        return route.abort()

    # --- sessão e login
    def tela_de_login(self) -> bool:
        """A página aberta é a tela de login (pelo endereço ou pelo formulário na página)."""
        if caiu_no_login(self.page.url):
            return True
        try:
            return self.page.locator('input[name="login[email]"]').count() > 0
        except Exception:  # noqa: BLE001
            return False

    def sessao_ativa(self) -> bool:
        """Abre uma tela que exige login (lista de tarefas, só leitura). Testado em 08/12/2026 sem sessão: o eGarra
        mostra o formulário de login no mesmo endereço; o download devolve arquivo vazio e vai para o login."""
        self.page.goto(_base(self.cfg) + CAMINHO_TESTE)
        with contextlib.suppress(Exception):
            self.page.wait_for_load_state("domcontentloaded", timeout=30000)
        return not self.tela_de_login()

    def entrar(self) -> bool:
        """Preenche o formulário de login com o e-mail e a senha das Configurações. Devolve se a sessão abriu."""
        self._login_liberado = True
        try:
            self.page.goto(_base(self.cfg) + CAMINHO_LOGIN)
            self.page.fill('input[name="login[email]"]', self.cfg.egarra_email.strip())
            self.page.fill('input[name="login[senha]"]', self.cfg.egarra_senha)
            self.page.click('button[name="login[admin]"]')
            with contextlib.suppress(Exception):
                self.page.wait_for_load_state("networkidle", timeout=30000)
        finally:
            self._login_liberado = False
        return self.sessao_ativa()

    def garantir_login(self, con=None, forcar: bool = False) -> None:
        """Com sessão aberta, segue. Sem sessão: com e-mail e senha nas Configurações, entra sozinho (no máximo
        `MAX_LOGIN_DIA` tentativas automáticas por dia); sem eles, `SessaoExpirada` (a pessoa entra pela janela)."""
        if self.sessao_ativa():
            return
        if not tem_senha(self.cfg):
            raise SessaoExpirada(MSG_SESSAO_EXPIRADA)
        if con is not None and not forcar:
            hoje = date.today().isoformat()
            dia, n = (estado.valor_ler(con, "login_tentativas", "") or "|0").split("|")
            n = int(n) if dia == hoje else 0
            if n >= MAX_LOGIN_DIA:
                raise SessaoExpirada(
                    f"O login automático no eGarra falhou {MAX_LOGIN_DIA} vezes hoje. Confira o e-mail e a senha nas "
                    "Configurações, ou clique em 'Entrar no eGarra'."
                )
            estado.valor_gravar(con, "login_tentativas", f"{hoje}|{n + 1}")
        if not self.entrar():
            raise SessaoExpirada(
                "O eGarra não aceitou o login (e-mail ou senha errados, ou pediu código de verificação). "
                "Clique em 'Entrar no eGarra' para entrar pela janela."
            )
        if con is not None:
            estado.valor_gravar(con, "login_tentativas", f"{date.today().isoformat()}|0")

    # --- download
    def baixar(self, tabela: str, arquivo: str, id_tarefa: int | None, destino: Path) -> Path:
        """Baixa o anexo. Sem sessão o eGarra devolve um arquivo vazio e vai para o login: `SessaoCaiu`."""
        url = url_do_anexo(self.cfg, tabela, arquivo, id_tarefa)
        destino.parent.mkdir(parents=True, exist_ok=True)
        try:
            with self.page.expect_download(timeout=30000) as info, contextlib.suppress(Exception):
                self.page.goto(url)  # a navegação é interrompida pelo próprio download (esperado)
            info.value.save_as(str(destino))
        except Exception as e:
            if self.tela_de_login():
                raise SessaoCaiu() from e
            raise ErroEgarra(f"O eGarra não entregou o arquivo ({type(e).__name__}).") from e
        if destino.stat().st_size == 0:
            destino.unlink(missing_ok=True)
            if self.tela_de_login():
                raise SessaoCaiu()
            raise ErroEgarra("O eGarra devolveu o arquivo vazio.")
        return destino


class SessaoCaiu(ErroEgarra):
    """A sessão caiu no meio da rodada (o download foi para a tela de login)."""


class SessaoExpirada(ErroEgarra):
    """Sem sessão e sem como entrar sozinho: alguém precisa clicar em 'Entrar no eGarra'."""


MSG_SESSAO_EXPIRADA = (
    "A sessão do eGarra expirou. Clique em 'Entrar no eGarra' e faça o login na janela que abrir "
    "(ou preencha a senha nas Configurações para o programa entrar sozinho)."
)


def tem_senha(cfg: config.Config) -> bool:
    return bool(cfg.egarra_email.strip() and cfg.egarra_senha)


def testar_egarra(cfg: config.Config) -> str:
    with Navegador(cfg) as nav:
        if nav.sessao_ativa():
            return "eGarra OK: a sessão está aberta."
        if not tem_senha(cfg):
            raise SessaoExpirada("Não há sessão aberta no eGarra. Clique em 'Entrar no eGarra' e faça o login.")
        if not nav.entrar():
            raise SessaoExpirada("O eGarra não aceitou o login (e-mail ou senha errados, ou pediu código).")
    return "eGarra OK: login aceito."


def entrar_com_janela(cfg: config.Config, esperar_segundos: int = 300) -> str:
    """Abre o Edge visível na tela de login para a pessoa entrar (uma vez; a sessão fica guardada no programa)."""
    import time

    with Navegador(cfg, visivel=True) as nav:
        nav.page.goto(_base(cfg) + CAMINHO_LOGIN)
        with contextlib.suppress(Exception):
            if cfg.egarra_email.strip():
                nav.page.fill('input[name="login[email]"]', cfg.egarra_email.strip())
        fim = time.monotonic() + esperar_segundos
        while time.monotonic() < fim:
            try:
                nav.page.wait_for_timeout(1500)
                if not nav.tela_de_login():
                    nav.page.wait_for_timeout(2000)  # deixa o perfil gravar a sessão
                    if nav.sessao_ativa():
                        return "Login feito. O programa guardou a sessão do eGarra."
                    nav.page.goto(_base(cfg) + CAMINHO_LOGIN)
            except Exception:  # noqa: BLE001 - a pessoa fechou a janela
                break
    raise ErroEgarra("O login não foi concluído na janela. Clique em 'Entrar no eGarra' para tentar de novo.")
