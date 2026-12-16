"""Aviso das prestações a pagar: a tabela do e-mail das 16h do projeto (`recebimentos/aviso_pagamentos.py`), montada
só com o que este programa tem (14/12/2026, pedido do Misael: "a funcionalidade da tabela por e-mail, sem depender do
código principal").

Quem entra (igual ao projeto): os repasses de prestação de contas lançados na Conta Azul ("<Nome> - Prestação de
Contas") e não pagos, com vencimento de amanhã até o próximo dia útil (na sexta: sábado, domingo e segunda). Lidos
da Conta Azul pelo Edge do programa, só leitura (`contaazul.py`).

De onde vem cada coluna:
- Nome e Repasse: o lançamento da Conta Azul.
- Valor do depósito e 📄: a prestação do mesmo cliente que este programa baixou do eGarra (o valor do processo
  escrito nela e o link do arquivo no eGarra). Sem prestação no programa, ficam vazios e a Observação diz.
- Data do depósito e Banco: **vazios**. No projeto vêm dos extratos dos bancos, que este programa não lê.
- Observação: prestação não encontrada no programa; repasse escrito na prestação diferente do lançado.

Diferenças do projeto, de propósito: dia útil é de segunda a sexta (sem o cadastro de feriados, que é do projeto);
sem a Conta Azul, o e-mail sai dizendo que não deu para montar a tabela (o projeto usa o que gravou antes; aqui não
há nada gravado).

Envio pelo Outlook de quem usa (`email_outlook.py`), à mão (com prévia) ou sozinho nos dias úteis, às 16:00 (sexta,
14:00; horários na aba). Uma tentativa por dia: envio que falha não é repetido sozinho (para não mandar em dobro).
"""

from __future__ import annotations

import re
from datetime import date, datetime, time, timedelta
from difflib import SequenceMatcher
from html import escape
from pathlib import Path

from impressora_prestacao import config, contaazul, documento, egarra, estado, tabela_prestacao

PARAGRAFO = 'style="margin:0 0 14pt 0;font-family:Calibri,Arial,sans-serif;font-size:11pt"'
INTRODUCAO = (
    f"<p {PARAGRAFO}>Dr. Artur.</p>"
    f"<p {PARAGRAFO}>Segue em anexo sua planilha da conta azul atualizada, para conferência e liberação dos "
    "pagamentos.</p>"
)
SEM_PRESTACAO = "prestação não encontrada neste programa"
SEMELHANCA_MINIMA = 0.88  # a mesma do projeto (recebimentos/contaazul.py)
_MARCAS_EMPRESA = frozenset({"LTDA", "EIRELI", "ME", "EPP", "ASSOCIACAO", "COOPERATIVA"})
_SA = re.compile(r"\bS\s*[/.]\s*A\b")
_TOKEN_SEPARADOR = re.compile(r"[^A-Z0-9]+")


# ------------------------------------------------------------------ dias
def dia_util(d: date) -> bool:
    return d.weekday() < 5


def proximo_dia_util(d: date) -> date:
    d += timedelta(days=1)
    while not dia_util(d):
        d += timedelta(days=1)
    return d


def janela(hoje: date) -> tuple[date, date]:
    """Vencimentos que o aviso de hoje cobre: de amanhã até o próximo dia útil (inclusive)."""
    return hoje + timedelta(days=1), proximo_dia_util(hoje)


def ler_data(texto: str) -> date:
    """dd/mm/aaaa (ou aaaa-mm-dd) digitado na tela."""
    texto = (texto or "").strip()
    for formato in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(texto, formato).date()
        except ValueError:
            pass
    raise ValueError("Data inválida. Use dia/mês/ano, por exemplo 07/01/2027.")


def hora_do_envio(texto: str) -> time:
    try:
        return datetime.strptime((texto or "").strip(), "%H:%M").time()
    except ValueError as e:
        raise ValueError("Horário do aviso: use hh:mm (ex.: 16:00).") from e


def hora_do_dia(cfg: config.Config, dia: date) -> time:
    """Sexta tem horário próprio (no projeto, 14:00; nos outros dias úteis, 16:00)."""
    return hora_do_envio(cfg.aviso_hora_sexta if dia.weekday() == 4 else cfg.aviso_hora)


def deve_enviar(cfg: config.Config, agora: datetime, ultimo_dia: str | None) -> bool:
    """Envio automático: ligado, com destinatário, dia útil, já passou do horário e ainda não tentou hoje."""
    if not cfg.aviso_auto or not cfg.aviso_para.strip() or not dia_util(agora.date()):
        return False
    try:
        if agora.time() < hora_do_dia(cfg, agora.date()):
            return False
    except ValueError:
        return False
    return ultimo_dia != agora.date().isoformat()


# ------------------------------------------ nomes (cópia de recebimentos/contaazul.py e texto.py)
def e_nome_de_empresa(nome: str) -> bool:
    n = documento.normalizar(nome)
    return bool(_MARCAS_EMPRESA & set(_TOKEN_SEPARADOR.split(n))) or bool(_SA.search(n))


def primeiro_token(nome: str) -> str | None:
    tokens = [t for t in _TOKEN_SEPARADOR.split(documento.normalizar(nome)) if t]
    return tokens[0] if tokens else None


def bate_nome(descricao: str, contratante: str) -> bool:
    """O lançamento é desta pessoa? (a mesma regra do projeto: nome inteiro, empresa pelo primeiro nome, nome escrito
    mais curto ou com erro de digitação)."""
    desc = " ".join(documento.normalizar(descricao or "").split())
    alvo = " ".join(documento.normalizar(contratante or "").split())
    if not alvo:
        return False
    if alvo in desc:
        return True
    if e_nome_de_empresa(contratante):
        token = primeiro_token(contratante)
        return bool(token and len(token) > 3 and token in desc)
    nome_desc = re.split(r"\s+[-–]", desc, maxsplit=1)[0].strip()
    if len(nome_desc.split()) >= 2 and (alvo + " ").startswith(nome_desc + " "):
        return True
    return SequenceMatcher(None, nome_desc, alvo).ratio() >= SEMELHANCA_MINIMA


def e_repasse_de_prestacao(descricao: str | None) -> bool:
    d = documento.normalizar(descricao or "")
    return "PRESTA" in d and "CONTA" in d


def nome_da_descricao(descricao: str | None) -> str:
    """'Fulano de Tal  - Prestação de Contas.' → 'Fulano de Tal'; também 'Prestação de contas Fulano X Adverso'."""
    texto = " ".join((descricao or "").split())
    posicao = documento.normalizar(texto).find("PRESTA")
    if posicao > 0:
        texto = texto[:posicao]
    elif posicao == 0:
        texto = re.sub(r"^presta\S*\s+de\s+contas?\s*", "", texto, flags=re.I)
        texto = re.split(r"\s+x\s+|\s+-\s+", texto, maxsplit=1, flags=re.I)[0]
    return texto.strip(" -–.") or " ".join((descricao or "").split())


def total(item: dict) -> float:
    """Valor do lançamento: pago + a pagar."""
    return round((item.get("paid") or 0) + (item.get("unpaid") or 0), 2)


# ------------------------------------------------------------------ itens
def a_pagar(lancamentos: list[dict], de: date, ate: date) -> list[dict]:
    """Os repasses de prestação não pagos com vencimento de `de` até `ate`."""
    return [
        i for i in lancamentos
        if i.get("status") != contaazul.STATUS_PAGO and e_repasse_de_prestacao(i.get("description"))
        and de.isoformat() <= str(i.get("dueDate") or "")[:10] <= ate.isoformat()
    ]  # fmt: skip


def _grupo_do_cliente(con, descricao: str) -> dict | None:
    """A prestação mais recente deste programa cujo cliente bate com o nome do lançamento."""
    grupos = con.execute(
        "SELECT * FROM grupos WHERE contratante IS NOT NULL AND (pdf IS NOT NULL OR word IS NOT NULL) "
        "ORDER BY criado_em DESC, id DESC"
    ).fetchall()
    for g in grupos:
        if bate_nome(descricao, g["contratante"]):
            return dict(g)
    return None


def _link_no_egarra(cfg: config.Config, con, grupo: dict) -> str | None:
    """Link do arquivo da prestação no eGarra (o PDF, se houver; senão o Word)."""
    for caminho in (grupo.get("pdf"), grupo.get("word")):
        if not caminho:
            continue
        a = con.execute(
            "SELECT arquivo, tabela, id_tarefa FROM anexos WHERE grupo=? AND caminho=? LIMIT 1", (grupo["id"], caminho)
        ).fetchone()
        if a:
            return egarra.url_do_anexo(cfg, a["tabela"], a["arquivo"], a["id_tarefa"])
    return None


def _repasse_da_prestacao(grupo: dict) -> float | None:
    for caminho in (grupo.get("word"), grupo.get("pdf")):  # o Word tem a tabela mais limpa
        if caminho and Path(caminho).is_file():
            valor = tabela_prestacao.ler(caminho).get("valor_repasse")
            if valor is not None:
                return valor
    return None


def itens(cfg: config.Config, con, lancamentos: list[dict], de: date, ate: date) -> list[dict]:
    """Uma linha da tabela por lançamento a pagar."""
    saida = []
    for lanc in a_pagar(lancamentos, de, ate):
        valor = total(lanc)
        item = {"nome": nome_da_descricao(lanc.get("description")), "vencimento": str(lanc.get("dueDate"))[:10],
                "valor": valor, "valor_deposito": None, "link": None, "avisos": []}  # fmt: skip
        grupo = _grupo_do_cliente(con, lanc.get("description") or "")
        if grupo is None:
            item["avisos"].append(SEM_PRESTACAO)
        else:
            item["valor_deposito"] = grupo.get("valor_processo")
            item["link"] = _link_no_egarra(cfg, con, grupo)
            repasse = _repasse_da_prestacao(grupo)
            if repasse is not None and not documento.mesmo_valor(repasse, valor):
                item["avisos"].append(f"repasse na prestação: {_reais(repasse)}")
        saida.append(item)
    return sorted(saida, key=lambda i: (i["vencimento"], i["nome"]))


# ------------------------------------------------------------------ e-mail (o mesmo desenho do projeto)
def _reais(v: float) -> str:
    return f"R$ {v:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")


def _data(d: date | str) -> str:
    d = date.fromisoformat(d[:10]) if isinstance(d, str) else d
    return d.strftime("%d/%m/%Y")


def _periodo(de: date, ate: date) -> str:
    return f"em {_data(de)}" if de == ate else f"de {_data(de)} a {_data(ate)}"


def _valor_deposito(v: float | None) -> str:
    """Em negrito, como no projeto; sem ele, vazio."""
    return f"<b>{_reais(v)}</b>" if v is not None else ""


def _icone(link: str | None) -> str:
    if not link:
        return ""
    return f'<a href="{escape(link)}" title="Abrir a prestação no eGarra" style="text-decoration:none">📄</a>'


def montar(lista: list[dict], de: date, ate: date, aviso: str | None = None) -> tuple[str, str]:
    """(assunto, html). `aviso`: problema para o rodapé (ex.: a Conta Azul não respondeu)."""
    periodo = _periodo(de, ate)
    rodape = f'<p style="color:#a15c00">⚠️ {escape(aviso)}</p>' if aviso else ""
    rodape += (f'<p style="color:#888;font-size:9pt">Data do depósito e banco não aparecem: este aviso sai da '
               f"{escape(config.NOME_PROGRAMA)}, que não lê os extratos dos bancos. Valor do depósito e 📄 vêm da "
               "prestação anexada no eGarra.</p>")  # fmt: skip
    if aviso and not lista:
        return f"Aviso das prestações a pagar {periodo}: não montado", f"<p>{escape(aviso)}</p>"
    if not lista:
        return f"Nenhuma prestação a pagar {periodo}", f"<p>Nenhuma prestação de contas a pagar {periodo}.</p>{rodape}"
    soma = round(sum(i["valor"] for i in lista), 2)
    plural = "lançamento" if len(lista) == 1 else "lançamentos"
    assunto = f"Prestações a pagar {periodo}: {len(lista)} {plural}, {_reais(soma)}"
    celula = 'style="border:1px solid #ccc;padding:4px 8px"'
    direita = 'style="border:1px solid #ccc;padding:4px 8px;text-align:right"'
    centro = 'style="border:1px solid #ccc;padding:4px 8px;text-align:center"'
    linhas = "".join(
        f"<tr><td {celula}>{escape(i['nome'])}</td><td {celula}></td>"
        f"<td {direita}>{_valor_deposito(i.get('valor_deposito'))}</td>"
        f"<td {celula}></td><td {direita}>{_reais(i['valor'])}</td><td {centro}>{_icone(i.get('link'))}</td>"
        f"<td {celula}>{escape('; '.join(i.get('avisos') or []))}</td></tr>"
        for i in lista
    )
    html = (
        f"{INTRODUCAO}<p {PARAGRAFO}>Prestações de contas a pagar {periodo} (lançadas na Conta Azul):</p>"
        '<table style="border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:11pt">'
        f"<tr><th {celula}>Nome</th><th {celula}>Data do depósito</th><th {celula}>Valor do depósito</th>"
        f"<th {celula}>Banco</th><th {celula}>Repasse</th><th {celula}>Prestação</th><th {celula}>Observação</th></tr>"
        f"{linhas}"
        f'<tr><td {celula} colspan="4"><b>Total</b></td><td {direita}><b>{_reais(soma)}</b></td>'
        f'<td {celula} colspan="2"></td></tr>'
        f"</table>{rodape}"
    )
    return assunto, html


def preparar(
    cfg: config.Config, hoje: date | None = None, vencimento: date | None = None
) -> tuple[str, str, str | None]:
    """(assunto, html, problema): lê a Conta Azul e monta. Sem a Conta Azul, o e-mail diz o problema.
    `vencimento`: data escolhida à mão (só esse dia); sem ela, a janela automática de `janela`."""
    de, ate = (vencimento, vencimento) if vencimento else janela(hoje or date.today())
    try:
        lancamentos = contaazul.contas_a_pagar(de, ate)
    except egarra.ErroEgarra as e:
        problema = f"Não consegui ler a Conta Azul: {e}"
        return (*montar([], de, ate, problema), problema)
    con = estado.conectar()
    try:
        lista = itens(cfg, con, lancamentos, de, ate)
    finally:
        con.close()
    return (*montar(lista, de, ate), None)


def enviar(cfg: config.Config, automatico: bool = False, vencimento: date | None = None) -> str:
    """Monta e envia o aviso pelo Outlook. O automático registra o dia (não tenta de novo no mesmo dia, nem com
    erro). Sem a Conta Azul, envia dizendo isso e devolve o erro para a tela."""
    from impressora_prestacao import email_outlook, resumo

    para = resumo.destinatarios(cfg.aviso_para)
    if not para:
        raise ValueError("Preencha para quem vai o aviso.")
    agora = datetime.now().replace(microsecond=0)
    con = estado.conectar()
    try:
        if automatico:
            estado.valor_gravar(con, "aviso_ultimo_dia", agora.date().isoformat())
        assunto, html, problema = preparar(cfg, agora.date(), vencimento)
        try:
            email_outlook.enviar(para, assunto, html, via=cfg.email_via)
        except Exception as e:
            estado.valor_gravar(con, "aviso_ultimo_resultado", f"{agora:%d/%m %H:%M}: erro: {e}")
            raise
        resultado = f"{agora:%d/%m %H:%M}: enviado para {', '.join(para)}"
        estado.valor_gravar(con, "aviso_ultimo_resultado", resultado + (f" ({problema})" if problema else ""))
    finally:
        con.close()
    if problema:
        raise contaazul.ErroContaAzul(f"Aviso enviado sem a tabela. {problema}")
    return f"Aviso das prestações a pagar enviado para {', '.join(para)}."
