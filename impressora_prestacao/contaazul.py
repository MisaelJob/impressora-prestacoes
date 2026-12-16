"""Conta Azul, SÓ LEITURA: as contas a pagar, para o aviso das prestações a pagar (`aviso.py`). Cópia das travas de
`comuns/conta_azul` (14/12/2026, pedido do Misael: o programa tem o aviso sem depender do código principal).

Duas travas de só leitura, as mesmas do projeto:
- **Uma consulta só.** Não existe função que receba um endereço livre: a única chamada é `CONSULTA` (a busca de
  contas a pagar do serviço "reader"; o POST dela é uma BUSCA, o corpo leva só os filtros, nada é gravado). `validar`
  recusa qualquer outra antes de sair da máquina.
- **Filtro no navegador.** Escondido, o Edge aborta toda requisição de escrita para a Conta Azul (PUT, PATCH, DELETE
  e os POST que sabidamente gravam), venha do nosso código ou da própria página, e bloqueia service workers (que
  passariam por fora do filtro).

Sessão: o **Edge do programa com um perfil próprio da Conta Azul** (separado do eGarra e do Outlook). A pessoa entra
uma vez pela janela ("Entrar na Conta Azul": login e código de verificação, 2FA), e o perfil guarda a sessão. Ela
vence sozinha (no projeto, entre 6 e 9 dias) sem avisar: a primeira notícia é a consulta recusada (HTTP 401/403),
que vira `SessaoExpirada` com o que fazer. Todos usam a mesma conta da Conta Azul (Misael, 14/12/2026). Não há login
automático por senha: o login pede o 2FA.
"""

from __future__ import annotations

import contextlib
import json
import re
import threading
import time
from datetime import date, timedelta

from impressora_prestacao import config, egarra

URL_APP = "https://pro.contaazul.com/#/ca/financeiro/contas-a-pagar"
PREFIXO_LEITURA = "https://services.contaazul.com/finance-pro-reader/"
CONSULTA = ("POST", PREFIXO_LEITURA + "v1/installment-view")
METODOS_DE_ESCRITA = {"PUT", "PATCH", "DELETE"}
# POST que grava: criar/editar lançamento, editar parcela, cadastrar pessoa (os mesmos do projeto)
POST_QUE_GRAVA = ("/finance-pro/v1/financial-events", "/finance-pro/v1/installments", "/person-registration/")
STATUS_PAGO = "ACQUITTED"
TENTATIVAS = 6
LIMITE_CONSULTA_MS = 60_000
SEM_RESPOSTA = 0  # status devolvido pelo JS quando a consulta passa do limite
LIMITE_PAGINACAO = 2000  # a Conta Azul recusa página além disso; períodos maiores são divididos ao meio
TAMANHO_PAGINA = 100
ESPERA_LOGIN_S = 600  # login com 2FA: o código chega por e-mail ou aplicativo

JS = """
async ({url, metodo, corpo}) => {
  const abortar = new AbortController();
  const relogio = setTimeout(() => abortar.abort(), LIMITE_MS);
  const opcoes = {method: metodo, credentials: 'include', signal: abortar.signal,
                  headers: {'Content-Type': 'application/json', 'Accept': 'application/json'}};
  if (corpo !== null) { opcoes.body = JSON.stringify(corpo); }
  try {
    const r = await fetch(url, opcoes);
    return {status: r.status, body: await r.text()};
  } catch (e) {
    if (e.name === 'AbortError') { return {status: SEM_RESPOSTA, body: ''}; }
    throw e;
  } finally {
    clearTimeout(relogio);
  }
}
""".replace("LIMITE_MS", str(LIMITE_CONSULTA_MS)).replace("SEM_RESPOSTA", str(SEM_RESPOSTA))

trava = threading.Lock()  # um uso do perfil por vez (envio automático, prévia, teste e login)


class ErroContaAzul(egarra.ErroEgarra):
    """Falha prevista da Conta Azul, com uma mensagem para a tela."""


class SessaoExpirada(ErroContaAzul):
    """A Conta Azul recusou a sessão guardada: alguém precisa clicar em 'Entrar na Conta Azul'."""


class OperacaoProibida(ErroContaAzul):
    """Chamada que não é a consulta de leitura permitida."""


MSG_SESSAO_EXPIRADA = (
    "A sessão da Conta Azul venceu (ou o login nunca foi feito neste computador). Na aba Aviso a pagar, clique em "
    "'Entrar na Conta Azul' e faça o login e o código de verificação na janela que abrir."
)


def e_escrita(metodo: str, url: str) -> bool:
    """Requisição para a Conta Azul que altera dados."""
    if "contaazul.com" not in url:
        return False
    if metodo in METODOS_DE_ESCRITA:
        return True
    return metodo == "POST" and any(s in url for s in POST_QUE_GRAVA)


def validar(metodo: str, url: str) -> None:
    """Recusa, antes de sair da máquina, o que não for a consulta de leitura."""
    if (metodo, url.split("?", 1)[0]) != CONSULTA:
        raise OperacaoProibida(f"Chamada recusada: {metodo} {url.split('?', 1)[0]}.")


def corpo_da_busca(de: str, ate: str) -> dict:
    """Filtros da busca de contas a pagar com vencimento de `de` até `ate` (AAAA-MM-DD)."""
    return {
        "dueDateFrom": de,
        "dueDateTo": ate,
        "quickFilter": "ALL",
        "search": "",
        "type": "EXPENSE",
        "selectedColumns": ["DUE_DATE", "PAYMENT_DATE", "SUMMARY", "VALUE", "UNPAID", "STATUS"],
    }


def _filtro(route, request):
    if e_escrita(request.method, request.url):
        return route.abort()
    return route.continue_()


class Navegador:
    """Edge com o perfil da Conta Azul do programa, na tela de contas a pagar. Use com `with` (segura `trava`)."""

    def __init__(self, visivel: bool = False, esperar_s: float = 300):
        self.visivel, self.esperar_s = visivel, esperar_s
        self._pw = self._ctx = self.page = None

    def __enter__(self):
        if not trava.acquire(timeout=self.esperar_s):
            raise ErroContaAzul("A Conta Azul está em uso por outra ação do programa. Tente de novo daqui a pouco.")
        try:
            self._abrir()
        except BaseException:
            trava.release()
            raise
        return self

    def _abrir(self):
        from playwright.sync_api import sync_playwright

        self._pw = sync_playwright().start()
        try:
            self._ctx = self._pw.chromium.launch_persistent_context(
                user_data_dir=str(config.pasta("perfil_conta_azul")), channel="msedge", headless=not self.visivel,
                viewport={"width": 1400, "height": 900},
                # escondido, nada atendido por service worker (passaria por fora do filtro); no login, o site normal
                **({} if self.visivel else {"service_workers": "block"}),
            )  # fmt: skip
        except Exception as e:
            self._pw.stop()
            raise ErroContaAzul(
                f"Não consegui abrir o Microsoft Edge para a Conta Azul ({type(e).__name__}). Confira se o Edge está "
                "instalado e atualizado."
            ) from e
        if not self.visivel:
            self._ctx.route("**/*", _filtro)
        self.page = self._ctx.pages[0] if self._ctx.pages else self._ctx.new_page()
        with contextlib.suppress(Exception):
            self.page.goto(URL_APP)
        if not self.visivel:
            with contextlib.suppress(Exception):  # a página às vezes não "assenta"; quem diz se vale é a consulta
                self.page.wait_for_load_state("networkidle", timeout=20000)

    def __exit__(self, *_):
        try:
            with contextlib.suppress(Exception):
                self._ctx.close()
            with contextlib.suppress(Exception):
                self._pw.stop()
        finally:
            trava.release()

    def _avaliar(self, argumentos: dict, tentativas: int = 5) -> dict:
        """page.evaluate com nova tentativa quando a página navega sozinha no meio (troca de rota, renovação)."""
        for tentativa in range(1, tentativas + 1):
            try:
                return self.page.evaluate(JS, argumentos)
            except Exception as e:
                transitorio = "Execution context was destroyed" in str(e) or "navigation" in str(e)
                if not transitorio or tentativa == tentativas:
                    raise
                with contextlib.suppress(Exception):
                    self.page.wait_for_load_state("domcontentloaded")
                time.sleep(0.5 * tentativa)
        raise AssertionError("inalcançável")

    def buscar(self, de: str, ate: str, pagina: int = 1, tamanho: int = TAMANHO_PAGINA) -> dict:
        """Uma página da busca de contas a pagar com vencimento de `de` até `ate`."""
        metodo, endereco = CONSULTA
        url = f"{endereco}?page={int(pagina)}&page_size={int(tamanho)}"
        validar(metodo, url)
        espera = 2
        for _ in range(TENTATIVAS):
            r = self._avaliar({"url": url, "metodo": metodo, "corpo": corpo_da_busca(de, ate)})
            if r["status"] == 200:
                return json.loads(r["body"])
            if r["status"] in (401, 403):
                raise SessaoExpirada(MSG_SESSAO_EXPIRADA)
            if r["status"] == SEM_RESPOSTA:
                raise ErroContaAzul(f"A Conta Azul não respondeu em {LIMITE_CONSULTA_MS // 1000} s.")
            if r["status"] == 429:  # limite de requisições: espera e tenta de novo
                time.sleep(espera)
                espera = min(espera * 2, 30)
                continue
            raise ErroContaAzul(f"A Conta Azul respondeu HTTP {r['status']} na busca de contas a pagar.")
        raise ErroContaAzul("A Conta Azul recusou por excesso de requisições. Tente mais tarde.")

    def contas_a_pagar(self, de: str, ate: str) -> list[dict]:
        """Todas as contas a pagar com vencimento de `de` até `ate`, juntando as páginas. Resposta fora do formato
        ou incompleta é recusada (não vira lista vazia ou pela metade)."""
        primeira = self.buscar(de, ate, 1)
        if not isinstance(primeira, dict) or "items" not in primeira or not isinstance(primeira.get("totalItems"), int):
            raise ErroContaAzul(
                "A Conta Azul respondeu num formato inesperado (sem items/totalItems): ela pode ter mudado a consulta."
            )
        total = primeira["totalItems"]
        if total > LIMITE_PAGINACAO and de != ate:
            d0, d1 = date.fromisoformat(de).toordinal(), date.fromisoformat(ate).toordinal()
            meio = d0 + (d1 - d0) // 2
            return self.contas_a_pagar(de, date.fromordinal(meio).isoformat()) + self.contas_a_pagar(
                date.fromordinal(meio + 1).isoformat(), ate
            )
        itens, pagina = list(primeira.get("items") or []), 2
        while len(itens) < min(total, LIMITE_PAGINACAO):
            lote = self.buscar(de, ate, pagina).get("items") or []
            if not lote:
                break
            itens += lote
            pagina += 1
        if len(itens) < total:
            raise ErroContaAzul(f"Leitura incompleta das contas a pagar: vieram {len(itens)} de {total}.")
        return itens


def contas_a_pagar(de: date, ate: date) -> list[dict]:
    with Navegador() as nav:
        return nav.contas_a_pagar(de.isoformat(), ate.isoformat())


def testar() -> str:
    hoje = date.today()
    with Navegador() as nav:
        n = len(nav.contas_a_pagar(hoje.isoformat(), (hoje + timedelta(days=1)).isoformat()))
    return f"Conta Azul OK: a sessão está aberta ({n} conta(s) a pagar hoje e amanhã)."


def entrar_com_janela(esperar_s: int = ESPERA_LOGIN_S) -> str:
    """Abre o Edge visível na Conta Azul para a pessoa entrar (login e 2FA). A cada poucos segundos tenta a busca
    (só leitura); quando ela responde, a sessão está guardada e a janela fecha."""
    hoje = date.today().isoformat()
    with Navegador(visivel=True, esperar_s=30) as nav:
        fim = time.monotonic() + esperar_s
        while time.monotonic() < fim:
            try:
                nav.page.wait_for_timeout(3000)
                nav.buscar(hoje, hoje, 1, 1)
                nav.page.wait_for_timeout(2000)  # deixa o perfil gravar a sessão
                return "Login feito. O programa guardou a sessão da Conta Azul."
            except SessaoExpirada:
                continue
            except ErroContaAzul:
                continue
            except Exception as e:  # noqa: BLE001 - a pessoa fechou a janela
                if re.search(r"closed|destroyed|Target", str(e)):
                    break
                continue
    raise ErroContaAzul(
        "O login na Conta Azul não foi concluído. Clique em 'Entrar na Conta Azul' para tentar de novo."
    )
