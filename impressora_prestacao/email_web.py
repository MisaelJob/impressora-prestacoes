"""Envia um e-mail pelo Outlook na web (o mesmo do "novo Outlook"), com o Microsoft Edge do programa.

Testado em 09/12/2026: o login entra sozinho pela conta do Windows (a Microsoft redireciona para
`outlook.cloud.microsoft`); o link direto `/mail/deeplink/compose` abre o e-mail novo com destinatário e assunto; o
corpo em HTML (tabela, link e ícone) entra colado no campo "Corpo da mensagem"; o botão "Enviar" fecha a janela.

- Perfil do Edge **próprio do e-mail** (`perfil_outlook`), separado do eGarra: os dois podem rodar ao mesmo tempo.
- Escondido. Se a Microsoft pedir login, o envio falha com `PrecisaEntrar` e a pessoa clica em "Entrar no Outlook"
  (janela visível, uma vez; o perfil guarda a sessão).
- O corpo do e-mail novo é **apagado antes de colar** (a assinatura padrão da pessoa vem nele).
- Se a Microsoft mudar a tela do Outlook na web, o erro diz o que não foi achado; nada é enviado pela metade.
"""

from __future__ import annotations

import contextlib
import time
from urllib.parse import quote, urlsplit

from impressora_prestacao import config

URL_INICIO = "https://outlook.office.com/mail/"
HOSTS_OUTLOOK = ("outlook.cloud.microsoft", "outlook.office.com", "outlook.office365.com")
ESPERA_CAIXA = 60  # segundos para a caixa abrir, escondido
CORPO = (
    'div[contenteditable="true"][aria-label*="Corpo da mensagem"]',
    'div[contenteditable="true"][aria-label*="Message body"]',
    'div[contenteditable="true"][role="textbox"][aria-multiline="true"]',
)
BOTAO_ENVIAR = (
    'button[aria-label="Enviar"]',
    'button[aria-label="Send"]',
    'button[title^="Enviar"]',
    'button[title^="Send"]',
)


class EnvioWebFalhou(Exception):
    pass


class PrecisaEntrar(EnvioWebFalhou):
    pass


MSG_ENTRAR = (
    "o Outlook na web pediu login. Na aba E-mail, clique em 'Entrar no Outlook', entre com a sua conta e tente de novo"
)


def caixa_aberta(url: str) -> bool:
    partes = urlsplit(url or "")
    return partes.netloc in HOSTS_OUTLOOK and partes.path.startswith("/mail")


@contextlib.contextmanager
def _edge(visivel: bool):
    from playwright.sync_api import sync_playwright

    with sync_playwright() as pw:
        try:
            ctx = pw.chromium.launch_persistent_context(
                user_data_dir=str(config.pasta("perfil_outlook")), channel="msedge", headless=not visivel,
                viewport={"width": 1300, "height": 900},
            )  # fmt: skip
        except Exception as e:
            raise EnvioWebFalhou(
                f"não consegui abrir o Microsoft Edge ({type(e).__name__}); se a janela 'Entrar no Outlook' estiver "
                "aberta, feche-a e tente de novo"
            ) from e
        try:
            yield ctx.pages[0] if ctx.pages else ctx.new_page()
        finally:
            with contextlib.suppress(Exception):
                ctx.close()


def _esperar_caixa(page, segundos: int) -> str | None:
    """Espera a caixa de correio abrir. Devolve o endereço base (`https://host`) ou None."""
    fim = time.monotonic() + segundos
    while time.monotonic() < fim:
        if caixa_aberta(page.url):
            with contextlib.suppress(Exception):
                page.locator('[role="main"], [role="tree"]').first.wait_for(state="visible", timeout=2000)
                return "https://" + urlsplit(page.url).netloc
        page.wait_for_timeout(1500)
    return None


def _primeiro(page, seletores, espera_s: float):
    fim = time.monotonic() + espera_s
    while True:
        for s in seletores:
            loc = page.locator(s).first
            with contextlib.suppress(Exception):
                if loc.is_visible():
                    return loc
        if time.monotonic() >= fim:
            return None
        page.wait_for_timeout(500)


def _colar_html(page, corpo, html: str) -> None:
    corpo.click()
    corpo.press("Control+a")
    corpo.press("Delete")
    page.evaluate(
        """([el, html]) => { el.focus();
            const dt = new DataTransfer();
            dt.setData('text/html', html); dt.setData('text/plain', el.innerText || ' ');
            el.dispatchEvent(new ClipboardEvent('paste', {clipboardData: dt, bubbles: true, cancelable: true})); }""",
        [corpo.element_handle(), html],
    )
    page.wait_for_timeout(1500)


def enviar(para: list[str], assunto: str, html: str, so_montar: bool = False) -> None:
    """Abre o e-mail novo no Outlook na web, cola o corpo e clica em Enviar. `so_montar`: para antes de enviar
    (teste)."""
    with _edge(visivel=False) as page:
        page.goto(URL_INICIO)
        base = _esperar_caixa(page, ESPERA_CAIXA)
        if not base:
            if "login" in urlsplit(page.url).netloc:
                raise PrecisaEntrar(MSG_ENTRAR)
            raise EnvioWebFalhou(f"o Outlook na web não abriu em {ESPERA_CAIXA} s (sem internet?)")
        page.goto(f"{base}/mail/deeplink/compose?to={quote(','.join(para))}&subject={quote(assunto)}")
        corpo = _primeiro(page, CORPO, 30)
        if corpo is None:
            raise EnvioWebFalhou("o Outlook na web abriu, mas não achei o campo do texto do e-mail (a tela mudou?)")
        _colar_html(page, corpo, html)
        if "<table" in html.lower() and "<table" not in corpo.inner_html().lower():
            raise EnvioWebFalhou("o Outlook na web não aceitou o texto do e-mail colado; nada foi enviado")
        if so_montar:
            return
        botao = _primeiro(page, BOTAO_ENVIAR, 10)
        if botao is None:
            raise EnvioWebFalhou("não achei o botão Enviar do Outlook na web (a tela mudou?); nada foi enviado")
        botao.click()
        try:
            corpo.wait_for(state="detached", timeout=30000)
        except Exception as e:
            raise EnvioWebFalhou(
                "cliquei em Enviar, mas o Outlook na web não confirmou; confira em Itens Enviados antes de enviar "
                "de novo"
            ) from e
        page.wait_for_timeout(3000)  # deixa a mensagem sair da Caixa de Saída antes de fechar


def entrar_com_janela(esperar_segundos: int = 300) -> str:
    """Abre o Outlook na web visível para a pessoa entrar uma vez (o perfil do programa guarda a sessão)."""
    with _edge(visivel=True) as page:
        page.goto(URL_INICIO)
        try:
            base = _esperar_caixa(page, esperar_segundos)
        except Exception as e:  # noqa: BLE001 - a pessoa fechou a janela
            raise EnvioWebFalhou("a janela foi fechada antes do login terminar") from e
        if not base:
            raise EnvioWebFalhou("o login não foi concluído. Clique em 'Entrar no Outlook' para tentar de novo")
        page.wait_for_timeout(2000)  # deixa o perfil gravar a sessão
    return "Login feito. O programa guardou a sessão do Outlook."
