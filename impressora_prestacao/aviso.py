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
- Data do depósito e Banco: extratos Excel da pasta BANCOS (a escrita na aba ou, com o campo vazio, a achada sozinha
  no OneDrive: `bancos.py`) > balão da parcela no eGarra > texto da tarefa no eGarra. Sem nenhuma, ficam vazios.
- Observação: prestação não encontrada no programa; repasse escrito na prestação diferente do lançado.

Diferenças do projeto, de propósito: dia útil é de segunda a sexta (sem o cadastro de feriados, que é do projeto);
sem a Conta Azul, o e-mail sai dizendo que não deu para montar a tabela (o projeto usa o que gravou antes; aqui não
há nada gravado).

Envio pelo Outlook de quem usa (`email_outlook.py`), à mão (com prévia) ou sozinho nos dias úteis, às 16:00 (sexta,
14:00; horários na aba). Uma tentativa por dia: envio que falha não é repetido sozinho (para não mandar em dobro).
"""

from __future__ import annotations

import logging
import re
import threading
from datetime import date, datetime, time, timedelta
from difflib import SequenceMatcher
from html import escape
from pathlib import Path
from time import monotonic

from impressora_prestacao import (
    bancos,
    config,
    contaazul,
    documento,
    egarra,
    estado,
    link_web,
    tabela_prestacao,
)

log = logging.getLogger("impressora")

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

# ------------------------------------------------------------------ dados do depósito (cascade: Excel > balão > andamento)
_MESES_PASTA = (
    "JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO",
    "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO",
)
_PASTA_PRESTACOES = Path("ADMINISTRATIVO FINANCEIRO") / "Prestações de contas"

_BANCOS_FRAG = (
    ("risul", "Banrisul"), ("banri", "Banrisul"), ("bnari", "Banrisul"),
    ("banco do brasil", "Banco do Brasil"), (" bb ", "Banco do Brasil"), (" bb-", "Banco do Brasil"),
    ("itau", "Itaú"), ("itahu", "Itaú"),
    ("caixa", "Caixa"), (" cef ", "Caixa"),
    ("brades", "Bradesco"),
    ("santan", "Santander"),
    ("sicre", "Sicredi/Sicoob"), ("sicoo", "Sicredi/Sicoob"),
)
_BANCO_DO_EXTRATO = {
    "BANRISUL": "Banrisul", "BB": "Banco do Brasil", "ITAU": "Itaú",
    "CAIXA": "Caixa", "BRADESCO": "Bradesco",
}
_MESES_PT = {
    "JANEIRO": 1, "FEVEREIRO": 2, "MARCO": 3, "ABRIL": 4,
    "MAIO": 5, "JUNHO": 6, "JULHO": 7, "AGOSTO": 8,
    "SETEMBRO": 9, "OUTUBRO": 10, "NOVEMBRO": 11, "DEZEMBRO": 12,
}
_DATA_DEP = re.compile(r"\b(\d{1,2})/(\d{2})(?:/(\d{4}|\d{2}))?\b")
_REAIS_CELULA = re.compile(r"(\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2})")
_DIAS_VIRADA_DEP = 31
_EMPRESA_EXT = frozenset({"LTDA", "EIRELI", "SA", "ME", "EPP"})


def _limpar_html_dep(texto: str) -> str:
    from html import unescape
    return re.sub(r"\s+", " ", unescape(re.sub(r"<[^>]+>", " ", texto or ""))).strip()


def _palavras_busca_dep(contratante: str) -> list[str]:
    partes = [p for p in documento.normalizar(contratante or "").split() if len(p) > 2 and p not in _EMPRESA_EXT]
    if not partes:
        return []
    if any(x in _EMPRESA_EXT for x in documento.normalizar(contratante).split()):
        return partes[:1]
    return [partes[0], partes[-1]] if len(partes) >= 2 else partes


def _valor_da_celula(raw) -> float | None:
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        return float(raw) if raw > 0 else None
    texto = str(raw or "").replace("+", "").strip()
    if not texto or any(c in texto for c in ("-", "–")):
        return None
    m = _REAIS_CELULA.search(texto.replace(" ", ""))
    if not m:
        return None
    return float(m.group(1).replace(".", "").replace(",", "."))


def _mes_do_arquivo(nome_arquivo: str, ano: int) -> date | None:
    n = documento.normalizar(nome_arquivo)
    for abrev, mes in _MESES_PT.items():
        if abrev in n:
            return date(ano, mes, 1)
    return None


def _data_ref_dep(valor) -> date | None:
    try:
        return date.fromisoformat(str(valor)[:10])
    except (ValueError, TypeError):
        return None


def _extrair_banco_data_dep(texto: str, referencia: date) -> tuple[str | None, str | None]:
    """(banco, 'AAAA-MM-DD') extraídos do texto livre; qualquer campo pode ser None."""
    limpo = _limpar_html_dep(texto)
    busca = f" {limpo.lower()} "
    banco = next((nome for frag, nome in _BANCOS_FRAG if frag in busca), None)
    m = _DATA_DEP.search(limpo)
    data_iso = None
    if m:
        ano = referencia.year
        if m.group(3):
            ano = int(m.group(3)) + (2000 if len(m.group(3)) == 2 else 0)
        try:
            dia = date(ano, int(m.group(2)), int(m.group(1)))
            if not m.group(3) and dia > referencia + timedelta(days=_DIAS_VIRADA_DEP):
                dia = dia.replace(year=dia.year - 1)
            data_iso = dia.isoformat()
        except ValueError:
            pass
    return banco, data_iso


def _andamento_do_grupo(cfg: config.Config, grupo: dict) -> tuple[str | None, str | None]:
    """(banco, data) lidos do texto da tarefa no eGarra; (None, None) em qualquer erro."""
    id_tarefa = grupo.get("id_tarefa")
    if not id_tarefa:
        return None, None
    try:
        rows = egarra.consultar(
            cfg,
            "SELECT descricao, dt_cadastro FROM gar_tarefa WHERE id = %s AND id_excluido = 0 LIMIT 1",
            (int(id_tarefa),),
        )
    except Exception as e:  # noqa: BLE001 - banco e data são complemento: sem eles o aviso sai assim mesmo
        log.warning("aviso: texto da tarefa não lido (%s: %s)", type(e).__name__, e)
        return None, None
    if not rows or not rows[0].get("descricao"):
        return None, None
    ref = _data_ref_dep(rows[0].get("dt_cadastro")) or date.today()
    return _extrair_banco_data_dep(rows[0]["descricao"], ref)


def _balao_do_grupo(cfg: config.Config, grupo: dict) -> tuple[str | None, str | None]:
    """(banco, data) lidos do balão da parcela mais recente do caso no eGarra; (None, None) em qualquer erro."""
    id_caso = grupo.get("id_caso")
    if not id_caso:
        return None, None
    try:
        rows = egarra.consultar(
            cfg,
            "SELECT fp.observacao, fp.dt_cadastro FROM gar_faturamento_parcelas fp "
            "WHERE fp.id_caso = %s AND fp.observacao IS NOT NULL AND fp.observacao <> '' "
            "ORDER BY fp.dt_cadastro DESC LIMIT 1",
            (int(id_caso),),
        )
    except Exception as e:  # noqa: BLE001 - banco e data são complemento: sem eles o aviso sai assim mesmo
        log.warning("aviso: balão da parcela não lido (%s: %s)", type(e).__name__, e)
        return None, None
    if not rows or not rows[0].get("observacao"):
        return None, None
    ref = _data_ref_dep(rows[0].get("dt_cadastro")) or date.today()
    return _extrair_banco_data_dep(rows[0]["observacao"], ref)


_ACHADA: dict = {"pasta": None, "tentou_em": 0.0}  # a busca automática da pasta BANCOS, uma vez por processo
_REPETIR_BUSCA_S = 600  # não achou: tenta de novo só depois de 10 minutos
_trava_busca = threading.Lock()


def pasta_bancos(cfg: config.Config) -> str:
    """A pasta BANCOS: a escrita na tela e, com o campo vazio, a achada sozinha no OneDrive ("" se nenhuma)."""
    escrita = (getattr(cfg, "pasta_bancos", "") or "").strip()
    if escrita and Path(escrita).is_dir():
        return escrita
    if escrita and _ACHADA.get("invalida") != escrita:  # caminho errado (ex.: de um arquivo): avisa uma vez e procura
        _ACHADA["invalida"] = escrita
        log.warning("aviso: a Pasta BANCOS escrita na aba não é uma pasta (%s): procurando sozinho", escrita)
    with _trava_busca:
        pasta = _ACHADA["pasta"]
        if pasta:
            if Path(pasta).is_dir():
                return pasta
            _ACHADA["pasta"], _ACHADA["tentou_em"] = None, 0.0  # a pasta achada sumiu: procura já, sem esperar
        agora = monotonic()
        if _ACHADA["tentou_em"] and agora - _ACHADA["tentou_em"] < _REPETIR_BUSCA_S:
            return ""
        _ACHADA["tentou_em"] = agora
        try:
            achada = bancos.achar()
        except Exception as e:  # noqa: BLE001 - a busca é um extra: sem ela, o aviso segue sem o extrato
            log.warning("aviso: busca da pasta BANCOS falhou (%s: %s)", type(e).__name__, e)
            achada = None
        _ACHADA["pasta"] = str(achada) if achada else None
        return _ACHADA["pasta"] or ""


def _deposito_do_excel(cfg: config.Config, grupo: dict) -> tuple[str | None, str | None, str | None, str | None]:
    """(banco, 'AAAA-MM-DD', caminho_xlsx, guia) do extrato Excel do BANCOS; (None, None, None, None) se não achar."""
    pasta_b = pasta_bancos(cfg)
    if not pasta_b:
        return None, None, None, None
    raiz = Path(pasta_b)
    if not raiz.is_dir():
        return None, None, None, None
    valor = grupo.get("valor_processo")
    contratante = grupo.get("contratante") or ""
    if not valor or not contratante:
        return None, None, None, None
    criado = _data_ref_dep(grupo.get("criado_em")) or date.today()
    de = criado - timedelta(days=90)
    palavras = _palavras_busca_dep(contratante)
    if not palavras:
        return None, None, None, None
    try:
        import openpyxl
    except ImportError:
        return None, None, None, None
    matches: list[tuple[str, str, str, str]] = []
    for banco_dir in raiz.iterdir():
        if not banco_dir.is_dir():
            continue
        banco_ext = banco_dir.name.upper()
        for ano_dir in banco_dir.iterdir():
            if not ano_dir.is_dir() or not ano_dir.name.isdigit():
                continue
            ano = int(ano_dir.name)
            for xlsx in ano_dir.glob("*.xlsx"):
                if xlsx.name.startswith("~"):
                    continue
                n = documento.normalizar(xlsx.stem)
                if any(x in n for x in ("COPIA", "BACKUP", "TESTE")):
                    continue
                data_arq = _mes_do_arquivo(xlsx.name, ano)
                if not data_arq:
                    continue
                fim_mes = date(data_arq.year, data_arq.month, 28)
                if data_arq > criado + timedelta(days=5) or fim_mes < de:
                    continue
                try:
                    wb = openpyxl.load_workbook(str(xlsx), read_only=True, data_only=True)
                except Exception:  # noqa: BLE001
                    continue
                for guia in wb.sheetnames:
                    if not guia.isdigit():
                        continue
                    try:
                        data_entrada = date(ano, data_arq.month, int(guia))
                    except ValueError:
                        continue
                    if not (de <= data_entrada <= criado + timedelta(days=5)):
                        continue
                    ws = wb[guia]
                    cab = None
                    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=6, values_only=True)):
                        if any("HIST" in str(c or "").upper() or "ENTR" in str(c or "").upper() for c in row):
                            cab = i + 2
                            break
                    if cab is None:
                        continue
                    for row in ws.iter_rows(min_row=cab, values_only=True):
                        hist = documento.normalizar(str(row[0] or ""))
                        if any(x in hist for x in ("APLIC AUTO", "SALDO", "TOTAL")):
                            continue
                        if not all(p in hist for p in palavras):
                            continue
                        entrada = _valor_da_celula(row[1] if len(row) > 1 else None)
                        if entrada is None or not documento.mesmo_valor(entrada, float(valor)):
                            continue
                        matches.append((_BANCO_DO_EXTRATO.get(banco_ext, banco_ext.capitalize()), data_entrada.isoformat(), str(xlsx), guia))
                wb.close()
    return matches[0] if len(matches) == 1 else (None, None, None, None)


def _link_por_data(cfg: config.Config, banco: str, data_iso: str) -> str | None:
    """Link para o extrato do mês sem varrer linhas; fallback quando a varredura não achou match.
    Encontra o xlsx real no BANCOS pelo banco e mês."""
    pasta_b = pasta_bancos(cfg)
    if not pasta_b:
        return None
    raiz = Path(pasta_b)
    try:
        dep = date.fromisoformat(data_iso[:10])
    except ValueError:
        return None
    for banco_dir in raiz.iterdir():
        if not banco_dir.is_dir():
            continue
        if _BANCO_DO_EXTRATO.get(banco_dir.name.upper()) != banco:
            continue
        ano_dir = banco_dir / str(dep.year)
        if not ano_dir.is_dir():
            continue
        for xlsx in sorted(ano_dir.glob("*.xlsx")):
            if xlsx.name.startswith("~"):
                continue
            data_arq = _mes_do_arquivo(xlsx.name, dep.year)
            if data_arq and data_arq.month == dep.month:
                return link_web.link_excel(str(xlsx), str(dep.day))
    return None


def _link_prestacao_onedrive(nome: str, data_ref) -> str | None:
    """Link SharePoint da prestação pelo nome do cliente; procura o arquivo real na pasta do mês."""
    if not nome:
        return None
    try:
        dep = date.fromisoformat(str(data_ref or "")[:10])
    except ValueError:
        dep = date.today()
    mes_nome = _MESES_PASTA[dep.month - 1]
    alvo = documento.normalizar(nome)
    for ponto, _ in link_web.montagens():
        base = Path(ponto) / _PASTA_PRESTACOES
        if not base.is_dir():
            continue
        pasta_mes = base / f"PRESTAÇÕES {dep.year}" / mes_nome
        if not pasta_mes.is_dir():
            continue
        for arq in sorted(pasta_mes.iterdir()):
            if not arq.is_file() or arq.name.startswith("~"):
                continue
            if alvo in documento.normalizar(arq.stem):
                url = link_web.link_web(str(arq))
                if url:
                    return url
    return None


def _deposito_do_grupo(cfg: config.Config, grupo: dict) -> dict:
    """Banco e data do depósito desta prestação pelo cascade: Excel > balão > andamento."""
    try:
        banco_e, data_e, caminho_e, guia_e = _deposito_do_excel(cfg, grupo)
    except Exception as e:  # noqa: BLE001 - banco e data são complemento: sem eles o aviso sai assim mesmo
        log.warning("aviso: extrato Excel não lido (%s: %s)", type(e).__name__, e)
        banco_e, data_e, caminho_e, guia_e = None, None, None, None
    if banco_e and data_e:
        link_e = link_web.link_excel(caminho_e, guia_e) if (caminho_e and guia_e) else None
        return {"banco": banco_e, "data_deposito": data_e, "link_banco": link_e}
    banco_b, data_b = _balao_do_grupo(cfg, grupo)
    banco_a, data_a = _andamento_do_grupo(cfg, grupo)
    banco = banco_b or banco_a
    data = data_b or data_a
    link = _link_por_data(cfg, banco, data) if (banco and data) else None
    return {"banco": banco, "data_deposito": data, "link_banco": link}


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
                "valor": valor, "valor_deposito": None, "banco": None, "data_deposito": None,
                "link": None, "avisos": []}  # fmt: skip
        grupo = _grupo_do_cliente(con, lanc.get("description") or "")
        if grupo is None:
            item["avisos"].append(SEM_PRESTACAO)
        else:
            item["valor_deposito"] = grupo.get("valor_processo")
            item["link"] = _link_no_egarra(cfg, con, grupo)
            if not item["link"]:
                item["link"] = _link_prestacao_onedrive(
                    grupo.get("contratante") or item["nome"],
                    grupo.get("criado_em"),
                )
            repasse = _repasse_da_prestacao(grupo)
            if repasse is not None and not documento.mesmo_valor(repasse, valor):
                item["avisos"].append(f"repasse na prestação: {_reais(repasse)}")
            dep = _deposito_do_grupo(cfg, grupo)
            item["banco"] = dep.get("banco")
            item["data_deposito"] = dep.get("data_deposito")
            item["link_banco"] = dep.get("link_banco")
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


def _data_celula(d: str | None) -> str:
    if not d:
        return ""
    try:
        return date.fromisoformat(d[:10]).strftime("%d/%m/%Y")
    except ValueError:
        return d


def _banco(item: dict) -> str:
    """O nome do banco; com o depósito achado no extrato, link para a planilha (a aba do dia)."""
    nome = escape(item.get("banco") or "")
    if not (nome and item.get("link_banco")):
        return nome
    return f'<a href="{escape(item["link_banco"])}" title="Abrir a planilha do extrato onde está o depósito">{nome}</a>'


def _icone(link: str | None) -> str:
    if not link:
        return ""
    return f'<a href="{escape(link)}" title="Abrir a prestação no eGarra" style="text-decoration:none">📄</a>'


def montar(lista: list[dict], de: date, ate: date, aviso: str | None = None) -> tuple[str, str]:
    """(assunto, html). `aviso`: problema para o rodapé (ex.: a Conta Azul não respondeu)."""
    periodo = _periodo(de, ate)
    rodape = f'<p style="color:#a15c00">⚠️ {escape(aviso)}</p>' if aviso else ""
    rodape += ('<p style="color:#888;font-size:9pt">Valor do depósito e 📄 vêm da prestação anexada no eGarra. '
               "Banco e data: do extrato Excel (pasta BANCOS) quando configurado; "
               "senão do balão da parcela ou do texto da tarefa no eGarra.</p>")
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
        f"<tr><td {celula}>{escape(i['nome'])}</td>"
        f"<td {celula}>{escape(_data_celula(i.get('data_deposito')))}</td>"
        f"<td {direita}>{_valor_deposito(i.get('valor_deposito'))}</td>"
        f"<td {celula}>{_banco(i)}</td>"
        f"<td {direita}>{_reais(i['valor'])}</td><td {centro}>{_icone(i.get('link'))}</td>"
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
