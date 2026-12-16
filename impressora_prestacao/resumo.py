"""E-mail com o resumo do que o programa fez: o que pede atenção agora e o que foi impresso desde o último resumo.

Montado só com os dados do próprio programa (banco de controle local). Enviado pelo Outlook de quem usa
(`email_outlook.py`: Outlook na web ou clássico, escolhido na aba E-mail): à mão (botão "Enviar agora", com prévia) ou
sozinho nos dias úteis, no horário configurado, uma vez por dia. Envio que falha não é repetido sozinho (para não
mandar em dobro): o erro fica na tela.
"""

from __future__ import annotations

import re
from datetime import datetime, time
from html import escape

from impressora_prestacao import config, estado

EMAIL = re.compile(r"^[^@\s;,]+@[^@\s;,]+\.[^@\s;,]+$")


def destinatarios(texto: str) -> list[str]:
    """Os e-mails do campo (separados por vírgula, ponto e vírgula ou espaço). E-mail inválido: ValueError."""
    lista = [e.strip() for e in re.split(r"[;,\s]+", texto or "") if e.strip()]
    invalidos = [e for e in lista if not EMAIL.match(e)]
    if invalidos:
        raise ValueError(f"E-mail inválido: {', '.join(invalidos)}")
    return lista


def hora_do_envio(texto: str) -> time:
    try:
        return datetime.strptime((texto or "").strip(), "%H:%M").time()
    except ValueError as e:
        raise ValueError("Horário do e-mail: use hh:mm (ex.: 17:00).") from e


def deve_enviar(cfg: config.Config, agora: datetime, ultimo_dia: str | None) -> bool:
    """Envio automático: ligado, com destinatário, dia útil (segunda a sexta), já passou do horário e ainda não
    tentou hoje."""
    if not cfg.email_auto or not cfg.email_para.strip() or agora.weekday() >= 5:
        return False
    try:
        hora = hora_do_envio(cfg.email_hora)
    except ValueError:
        return False
    return agora.time() >= hora and ultimo_dia != agora.date().isoformat()


def _br(texto) -> str:
    if not texto:
        return ""
    try:
        return datetime.fromisoformat(str(texto)).strftime("%d/%m/%Y %H:%M")
    except ValueError:
        return str(texto)


ATENCAO_GRUPO = {
    estado.SINALIZADA: "Imprimir à mão",
    estado.CONFERIR: "Conferir a impressora",
    estado.NOVA_TENTATIVA: "Tentando de novo (Word)",
}
ATENCAO_ANEXO = {
    estado.DUVIDA: "É prestação? Decidir no programa",
    estado.DESISTIU: "Não baixou do eGarra",
}


def dados(con, desde: str) -> dict:
    atencao = [
        {
            "quando": r["decidido_em"] or r["criado_em"],
            "cliente": r["contratante"],
            "situacao": ATENCAO_GRUPO[r["estado"]],
            "detalhe": r["motivo"] or "",
        }
        for r in con.execute(
            f"SELECT * FROM grupos WHERE estado IN ({','.join('?' * len(ATENCAO_GRUPO))}) ORDER BY criado_em",
            tuple(ATENCAO_GRUPO),
        )
    ] + [
        {
            "quando": r["visto_em"],
            "cliente": r["contratante"],
            "situacao": ATENCAO_ANEXO[r["situacao"]],
            "detalhe": f"{r['nome_original'] or r['arquivo']}: {r['motivo'] or ''}",
        }
        for r in con.execute(
            f"SELECT * FROM anexos WHERE situacao IN ({','.join('?' * len(ATENCAO_ANEXO))}) ORDER BY visto_em",
            tuple(ATENCAO_ANEXO),
        )
    ]
    impressas = [
        dict(r) for r in con.execute("SELECT * FROM grupos WHERE impresso_em > ? ORDER BY impresso_em", (desde,))
    ]
    sem_imprimir = [
        dict(r)
        for r in con.execute(
            "SELECT * FROM grupos WHERE estado=? AND impresso_em IS NULL AND decidido_em > ? ORDER BY decidido_em",
            (estado.FEITA, desde),
        )
    ]
    return {
        "desde": desde,
        "atencao": atencao,
        "impressas": impressas,
        "sem_imprimir": sem_imprimir,
        "ultima_rodada": estado.valor_ler(con, "ultima_rodada"),
        "ultimo_erro": estado.valor_ler(con, "ultimo_erro"),
    }


def _tabela(cabecalho: list[str], linhas: list[list[str]]) -> str:
    th = "".join(
        f'<th style="text-align:left;padding:6px 10px;border-bottom:2px solid #ccc;background:#f4f4f4">{escape(c)}</th>'
        for c in cabecalho
    )
    corpo = "".join(
        "<tr>"
        + "".join(
            f'<td style="padding:6px 10px;border-bottom:1px solid #eee">{escape(str(c or ""))}</td>' for c in linha
        )
        + "</tr>"
        for linha in linhas
    )
    return f'<table style="border-collapse:collapse;font-size:13px;margin:6px 0 18px">{th}{corpo}</table>'


def montar(d: dict, ativo: bool, agora: datetime | None = None) -> tuple[str, str]:
    """(assunto, corpo em HTML)."""
    agora = agora or datetime.now()
    n_imp, n_at = len(d["impressas"]), len(d["atencao"])
    assunto = f"Prestações de contas: resumo de {agora:%d/%m/%Y} ({n_imp} impressa(s), {n_at} pedem atenção)"
    partes = [
        '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222">',
        f"<p>Resumo da {escape(config.NOME_PROGRAMA)}, de {escape(_br(d['desde']))} até {agora:%d/%m/%Y %H:%M}.</p>",
        f"<p>Programa: <b>{'ATIVO' if ativo else 'PAUSADO (não está imprimindo)'}</b>. "
        f"Última verificação: {escape(_br(d['ultima_rodada'])) or 'ainda não verificou'}.</p>",
    ]
    if d.get("ultimo_erro"):
        partes.append(f'<p style="color:#c5221f">Problema na última verificação: {escape(d["ultimo_erro"])}</p>')
    partes.append(f'<h3 style="margin:16px 0 4px;color:#d97706">Pedem atenção agora ({n_at})</h3>')
    if d["atencao"]:
        partes.append(
            _tabela(
                ["Desde", "Cliente", "Situação", "Detalhe"],
                [[_br(a["quando"]), a["cliente"], a["situacao"], a["detalhe"]] for a in d["atencao"]],
            )
        )
    else:
        partes.append("<p>Nada pendente.</p>")
    partes.append(f'<h3 style="margin:16px 0 4px;color:#1e8e3e">Impressas ({n_imp})</h3>')
    if d["impressas"]:
        partes.append(
            _tabela(
                ["Impressa em", "Cliente", "Páginas"],
                [[_br(g["impresso_em"]), g["contratante"], g["paginas"]] for g in d["impressas"]],
            )
        )
    else:
        partes.append("<p>Nenhuma prestação impressa no período.</p>")
    if d["sem_imprimir"]:
        partes.append(f'<h3 style="margin:16px 0 4px">Resolvidas sem imprimir ({len(d["sem_imprimir"])})</h3>')
        partes.append(
            _tabela(
                ["Quando", "Cliente", "Motivo"],
                [[_br(g["decidido_em"]), g["contratante"], g["motivo"]] for g in d["sem_imprimir"]],
            )
        )
    partes.append('<p style="color:#7a7a7a;font-size:12px">E-mail automático da Impressora de Prestações.</p></div>')
    return assunto, "".join(partes)


def inicio_do_periodo(con, agora: datetime | None = None) -> str:
    """Desde o último resumo enviado; sem nenhum, desde o começo do dia."""
    agora = agora or datetime.now()
    return estado.valor_ler(con, "email_ultimo_envio") or agora.replace(hour=0, minute=0, second=0).isoformat(sep=" ")


def previa(cfg: config.Config) -> tuple[str, str]:
    con = estado.conectar()
    try:
        return montar(dados(con, inicio_do_periodo(con)), cfg.ativo)
    finally:
        con.close()


def enviar(cfg: config.Config, automatico: bool = False) -> str:
    """Monta e envia o resumo pelo Outlook. Registra o dia (o automático não tenta de novo no mesmo dia, nem com
    erro) e, se saiu, o momento (o próximo resumo começa dele)."""
    from impressora_prestacao import email_outlook

    para = destinatarios(cfg.email_para)
    if not para:
        raise ValueError("Preencha o destinatário do e-mail.")
    agora = datetime.now().replace(microsecond=0)
    con = estado.conectar()
    try:
        assunto, html = montar(dados(con, inicio_do_periodo(con, agora)), cfg.ativo, agora)
        if automatico:
            estado.valor_gravar(con, "email_ultimo_dia", agora.date().isoformat())
        try:
            email_outlook.enviar(para, assunto, html, via=cfg.email_via)
        except Exception as e:
            estado.valor_gravar(con, "email_ultimo_resultado", f"{agora:%d/%m %H:%M}: erro: {e}")
            raise
        estado.valor_gravar(con, "email_ultimo_envio", agora.isoformat(sep=" "))
        estado.valor_gravar(con, "email_ultimo_resultado", f"{agora:%d/%m %H:%M}: enviado para {', '.join(para)}")
        return f"Resumo enviado para {', '.join(para)}."
    finally:
        con.close()
