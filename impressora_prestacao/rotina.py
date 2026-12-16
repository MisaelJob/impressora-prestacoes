"""Uma rodada da impressão automática. As regras são as do projeto (`recebimentos/rotina.py`, 08/12/2026):

1. Procura no banco os anexos novos (encerramento e andamento das tarefas de prestação, parcelas), desde o cursor de
   cada fonte, nunca antes da data de início da configuração.
2. Baixa cada anexo novo pelo Edge. O que não baixa tenta de novo com espera crescente; depois de 7 dias, desiste e
   aparece na tela.
3. Decide pelo CONTEÚDO se é prestação de contas (`classificador`). Dúvida aparece na tela, para a pessoa decidir.
4. A prestação entra no grupo da tarefa (anexo de parcela: no grupo do mesmo caso) e a impressão é decidida:
   - PDF anexado tem preferência; se ele falhar ANTES de chegar à impressora (ou não houver PDF), converte o Word e
     imprime. Conversão que falha tenta de novo nas próximas rodadas (até 3 vezes).
   - Só imprime até o limite de páginas (4): acima disso pode ser o arquivo errado.
   - Não imprime de novo: grupo já impresso não reabre; a mesma prestação (mesmo caso e mesmo valor do processo)
     impressa nos últimos 30 dias em outro grupo não sai de novo.
   - Envio que falhou no meio não é repetido (pode ter saído papel): fica para conferir.
5. 10/12/2026: a prestação vale em qualquer lugar do eGarra (andamento do caso ou do processo sem tarefa, tarefa de
   outra classificação, documentos da tarefa, anexo do caso), em lotes de 30 por rodada. Dali, a dúvida só aparece
   na tela quando o nome diz prestação; o que não é prestação é apagado; a cópia de uma prestação que já tem item no
   caso (mesmo valor do processo, em qualquer data) não imprime.
"""

from __future__ import annotations

import logging
import re
import threading
from datetime import datetime, timedelta
from pathlib import Path

from impressora_prestacao import classificador, config, conversao, documento, egarra, estado, impressao

log = logging.getLogger("impressora")
trava = threading.Lock()  # uma coisa por vez: a rodada e as ações da tela não se cruzam

FONTES = (
    ("encerramento", egarra.anexos_de_encerramento, egarra.TABELA_TAREFA),
    ("andamento", egarra.anexos_de_andamento, egarra.TABELA_TAREFA),
    ("parcela", egarra.anexos_de_parcela, egarra.TABELA_PARCELA),
    ("outro_lugar", egarra.anexos_em_outro_lugar, egarra.TABELA_TAREFA),  # 10/12/2026
)
OUTRO_LUGAR = "outro_lugar"
COPIA = "copia"
# extensões que nunca são a prestação (foto de comprovante, e-mail salvo)
NUNCA_PRESTACAO = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".heic", ".tif", ".tiff", ".eml", ".msg",
                   ".html", ".htm"}  # fmt: skip
DIAS_MESMA_PRESTACAO = 30
DIAS_ATE_DESISTIR = 7
ESPERA_MAXIMA_MIN = 12 * 60


def _agora_dt() -> datetime:
    return datetime.now().replace(microsecond=0)


def _txt(dt: datetime) -> str:
    return dt.isoformat(sep=" ")


def _pasta_baixados() -> Path:
    return config.pasta("baixados")


# ------------------------------------------------------------------ rodada
def rodar(cfg: config.Config, con=None, imprimir: bool = True, navegador=egarra.Navegador) -> dict:
    """Uma rodada completa. `imprimir=False`: decide tudo, mas não manda nada para a impressora (teste)."""
    faltando = cfg.faltando()
    if faltando:
        raise egarra.ErroEgarra("Falta preencher nas Configurações: " + ", ".join(faltando) + ".")
    with trava:
        dono = con is None
        con = con or estado.conectar()
        try:
            return _rodar(cfg, con, imprimir, navegador)
        finally:
            if dono:
                con.close()


def _rodar(cfg, con, imprimir: bool, navegador) -> dict:
    resumo = {"anexos_novos": 0, "baixados": 0, "prestacoes": 0, "impressas": 0, "erros": []}
    lotes = []
    for fonte, buscar, tabela in FONTES:
        candidatos = buscar(cfg, estado.cursor_ler(con, fonte, cfg.inicio))
        for c in candidatos:
            c.update(fonte=fonte, tabela=tabela)
        lotes.append((fonte, candidatos))
    # anexo sem situação: a rodada caiu no meio dele; volta como novo. 'no_caso' (até 10/12/2026: aviso para imprimir
    # à mão, sem download) também volta: agora ele baixa
    vistos = {r["arquivo"] for r in con.execute(
        "SELECT arquivo FROM anexos WHERE situacao IS NOT NULL AND situacao <> 'no_caso'"
    )}  # fmt: skip
    novos = [c for _, cands in lotes for c in cands if c["arquivo"] not in vistos]
    resumo["anexos_novos"] = len(novos)
    a_baixar = novos + _retentativas(con)

    impressas_antes = _contar_impressas(con)
    _envios_interrompidos(con)
    # Word que não converteu numa rodada anterior: uma tentativa por rodada (antes dos novos, que já tentam agora).
    # 11/12/2026: grupo sem decisão (a rotina caiu entre criar o grupo e decidir) também é decidido aqui
    for r in con.execute(
        "SELECT id FROM grupos WHERE estado=? OR estado IS NULL", (estado.NOVA_TENTATIVA,)
    ).fetchall():  # fmt: skip
        decidir(con, cfg, r["id"], imprimir)
    if a_baixar:
        with navegador(cfg) as nav:
            nav.garantir_login(con)
            for c in a_baixar:
                try:
                    _tratar_anexo(con, cfg, nav, c, imprimir, resumo)
                except egarra.ErroEgarra:
                    raise  # login recusado: para a rodada (os cursores não avançam)
                except Exception as e:  # noqa: BLE001 - um anexo não trava os outros
                    log.exception("anexo %s", c["arquivo"])
                    _falha_no_download(con, c, f"{type(e).__name__}: {e}")
                    resumo["erros"].append(f"{c['arquivo']}: {type(e).__name__}: {e}")
    for fonte, candidatos in lotes:
        datas = [str(c["dt_cadastro"]) for c in candidatos if c.get("dt_cadastro")]
        if datas:
            estado.cursor_avancar(con, fonte, max(datas))

    resumo["impressas"] = _contar_impressas(con) - impressas_antes
    return resumo


def _envios_interrompidos(con) -> None:
    """Grupo que ficou em ENVIANDO: a rotina caiu durante o envio. Pode ter saído papel: vai para CONFERIR."""
    for r in con.execute("SELECT id FROM grupos WHERE estado=?", (estado.ENVIANDO,)).fetchall():
        _marcar(con, r["id"], estado.CONFERIR, "a rotina parou durante o envio: confira na impressora o que saiu")


def _contar_impressas(con) -> int:
    return con.execute("SELECT COUNT(*) FROM grupos WHERE impresso_em IS NOT NULL").fetchone()[0]


def _retentativas(con) -> list[dict]:
    """Anexos que não baixaram e cuja espera já passou."""
    linhas = con.execute(
        "SELECT * FROM anexos WHERE situacao=? AND COALESCE(proxima_em, '') <= ?",
        (estado.BAIXANDO_ERRO, estado.agora()),
    ).fetchall()
    return [{"arquivo": r["arquivo"], "fonte": r["fonte"], "tabela": r["tabela"], "id_tarefa": r["id_tarefa"],
             "id_parcela": r["id_parcela"], "id_caso": r["id_caso"], "contratante": r["contratante"],
             "nome_arquivo": r["nome_original"], "dt_cadastro": r["dt_cadastro"], "_retentativa": True}
            for r in linhas]  # fmt: skip


def _registrar_anexo(con, c: dict) -> None:
    con.execute(
        "INSERT OR IGNORE INTO anexos (arquivo, fonte, tabela, id_tarefa, id_parcela, id_caso, contratante, "
        "nome_original, dt_cadastro, visto_em) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (c["arquivo"], c["fonte"], c["tabela"], c.get("id_tarefa"), c.get("id_parcela"), c.get("id_caso"),
         c.get("contratante"), c.get("nome_arquivo"), str(c.get("dt_cadastro") or ""), estado.agora()),
    )  # fmt: skip
    con.commit()


def _falha_no_download(con, c: dict, erro: str) -> None:
    r = con.execute("SELECT tentativas, primeira_falha FROM anexos WHERE arquivo=?", (c["arquivo"],)).fetchone()
    tentativas = (r["tentativas"] if r else 0) + 1
    agora = _agora_dt()
    primeira = r["primeira_falha"] if r and r["primeira_falha"] else _txt(agora)
    desistiu = agora - datetime.fromisoformat(primeira) >= timedelta(days=DIAS_ATE_DESISTIR)
    espera = min(2**tentativas, ESPERA_MAXIMA_MIN)
    con.execute(
        "UPDATE anexos SET situacao=?, motivo=?, tentativas=?, primeira_falha=?, proxima_em=? WHERE arquivo=?",
        (estado.DESISTIU if desistiu else estado.BAIXANDO_ERRO,
         f"não baixou ({tentativas} tentativas): {erro}" + (" — confira o anexo no eGarra" if desistiu else ""),
         tentativas, primeira, _txt(agora + timedelta(minutes=espera)), c["arquivo"]),
    )  # fmt: skip
    con.commit()


def _tratar_anexo(con, cfg, nav, c: dict, imprimir: bool, resumo: dict) -> None:
    _registrar_anexo(con, c)
    destino = _pasta_baixados() / egarra.nome_seguro(c["arquivo"])
    caminho = None
    for tentativa in (1, 2):
        try:
            caminho = nav.baixar(c["tabela"], c["arquivo"], c.get("id_tarefa"), destino)
            break
        except egarra.SessaoCaiu as e:
            # a sessão caiu no meio da rodada: entra de novo uma vez; não voltou, para a rodada inteira. Não conta
            # como falha do anexo: ele fica sem situação e volta como novo na próxima rodada
            if tentativa == 2:
                raise egarra.SessaoExpirada(egarra.MSG_SESSAO_EXPIRADA) from e
            nav.garantir_login(con)
        except Exception as e:  # noqa: BLE001 - este anexo não baixou: tenta de novo mais tarde
            _falha_no_download(con, c, str(e))
            resumo["erros"].append(f"{c['arquivo']}: {e}")
            return
    resumo["baixados"] += 1
    con.execute(
        "UPDATE anexos SET caminho=?, tentativas=0, proxima_em=NULL WHERE arquivo=?", (str(caminho), c["arquivo"])
    )
    veredito, motivo = classificar(con, c, caminho)
    con.execute("UPDATE anexos SET situacao=?, motivo=? WHERE arquivo=?", (veredito, motivo, c["arquivo"]))
    con.commit()
    if veredito == estado.NAO_E and c.get("fonte") == OUTRO_LUGAR:  # petições, laudos... não ficam na máquina
        Path(caminho).unlink(missing_ok=True)
        con.execute("UPDATE anexos SET caminho=NULL WHERE arquivo=?", (c["arquivo"],))
        con.commit()
    if veredito == estado.PRESTACAO:
        resumo["prestacoes"] += 1
        gravar_prestacao(con, cfg, c, caminho, imprimir)


def classificar(con, c: dict, caminho: Path) -> tuple[str, str]:
    """(situação, motivo). Dúvida sem texto vira 'não é' quando vem da parcela (lá eram comprovantes de Pix
    escaneados) ou de uma tarefa que já tem a prestação."""
    if caminho.suffix.lower() in NUNCA_PRESTACAO:
        return estado.NAO_E, "imagem ou e-mail (nunca é a prestação)"
    r = classificador.classificar(documento.extrair(caminho))
    if r.veredito == classificador.PRESTACAO:
        return estado.PRESTACAO, r.motivo
    if r.veredito == classificador.NAO_E:
        return estado.NAO_E, r.motivo
    if c.get("fonte") == OUTRO_LUGAR and "PRESTA" not in classificador.plano(c.get("nome_arquivo") or ""):
        return estado.NAO_E, r.motivo  # 10/12/2026: fora das tarefas de prestação, dúvida só com nome de prestação
    grupo = _grupo_da_tarefa(con, c.get("id_tarefa")) if c.get("id_tarefa") else None
    if r.sem_texto and (c["tabela"] != egarra.TABELA_TAREFA or (grupo and (grupo["pdf"] or grupo["word"]))):
        return estado.NAO_E, r.motivo
    return estado.DUVIDA, r.motivo


# ------------------------------------------------------------------ grupos e decisão
def _grupo_da_tarefa(con, id_tarefa) -> dict | None:
    r = con.execute("SELECT * FROM grupos WHERE id_tarefa=? ORDER BY id DESC LIMIT 1", (id_tarefa,)).fetchone()
    return dict(r) if r else None


AMBIGUO = "ambiguo"


def _grupo_do_caso(con, id_caso, caminho: Path) -> dict | str | None:
    """Anexo de parcela: o grupo recente do mesmo caso. Com mais de um, o de mesmo valor do processo; sem como
    escolher, `AMBIGUO` (não imprime sozinho: pode ser a mesma prestação de um deles).

    Um só grupo, já decidido (impresso ou a conferir), também compara o valor (11/12/2026; antes era sempre o mesmo
    grupo, e uma segunda prestação do caso em 30 dias não era impressa nem sinalizada): mesmo valor, é ele; valor
    diferente, grupo novo (imprime); sem como comparar, `AMBIGUO`. Ainda em decisão, é ele (o PDF da mesma
    prestação reabre a decisão)."""
    if not id_caso:
        return None
    limite = _txt(_agora_dt() - timedelta(days=DIAS_MESMA_PRESTACAO))
    recentes = [dict(r) for r in con.execute(
        "SELECT * FROM grupos WHERE id_caso=? AND criado_em >= ? ORDER BY id", (id_caso, limite)
    )]  # fmt: skip
    if not recentes:
        return None
    if len(recentes) == 1:
        unico = recentes[0]
        if unico.get("estado") in estado.REDECIDIR:
            return unico
        valor = documento.valor_do_processo(caminho)
        if documento.mesmo_valor(unico.get("valor_processo"), valor):
            return unico
        return None if valor is not None and unico.get("valor_processo") is not None else AMBIGUO
    valor = documento.valor_do_processo(caminho)
    certos = [g for g in recentes if documento.mesmo_valor(g["valor_processo"], valor)]
    return certos[0] if len(certos) == 1 else AMBIGUO


_VALOR = re.compile(r"\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2}")
_DATA = re.compile(r"\b\d{1,2}/\d{1,2}/\d{2,4}\b")
SEMELHANCA_MESMA_PRESTACAO = 0.8  # as regras do projeto (recebimentos/rotina.py, 10/12/2026)


def digital(caminho: Path) -> set[str]:
    """Os valores em reais e as datas escritos no documento."""
    try:
        t = classificador.plano(documento.extrair(Path(caminho)))
    except Exception:  # noqa: BLE001 - documento ilegível: sem digital
        return set()
    return {"v:" + v.replace(".", "") for v in _VALOR.findall(t)} | {"d:" + d for d in _DATA.findall(t)}


def semelhanca(a: set[str], b: set[str]) -> float:
    return len(a & b) / len(a | b) if len(a) >= 3 and len(b) >= 3 else 0.0


def _copia_no_caso(con, id_caso, caminho: Path) -> bool:
    """Um item do caso, de qualquer data, já tem esta prestação: os mesmos valores e datas no documento (cópia em
    outro lugar, PDF do Word, versão corrigida) ou, sem documento na máquina, o mesmo valor do processo."""
    novo, valor = digital(caminho), None
    for g in con.execute("SELECT * FROM grupos WHERE id_caso=?", (id_caso,)):
        docs = [Path(p) for p in (g["pdf"], g["word"]) if p and Path(p).is_file() and Path(p) != Path(caminho)]
        if any(semelhanca(novo, digital(p)) >= SEMELHANCA_MESMA_PRESTACAO for p in docs):
            return True
        if not docs and g["valor_processo"]:
            valor = valor if valor is not None else documento.valor_do_processo(caminho)
            if documento.mesmo_valor(g["valor_processo"], valor):
                return True
    return False


def _grupo_do_outro_lugar(con, c: dict, caminho: Path) -> dict | str | None:
    """10/12/2026: o grupo da prestação achada fora das tarefas de prestação: o do aviso antigo deste arquivo
    ('no_caso'), o da tarefa dele, `COPIA` (um grupo do caso, de qualquer data, com o mesmo valor do processo) ou o do
    caso pela regra da parcela, salvo se ele já tem a sua prestação (aí é outra: grupo novo)."""
    r = con.execute("SELECT grupo FROM anexos WHERE arquivo=? AND grupo IS NOT NULL", (c["arquivo"],)).fetchone()
    if r and (g := estado.ler_grupo(con, r["grupo"])):
        return dict(g)
    if c.get("id_tarefa") and (g := _grupo_da_tarefa(con, c["id_tarefa"])):
        return g
    if c.get("id_caso") and _copia_no_caso(con, c["id_caso"], caminho):
        return COPIA
    g = _grupo_do_caso(con, c.get("id_caso"), caminho)
    if isinstance(g, dict) and (g["pdf"] or g["word"]):
        return None
    return g


def gravar_prestacao(con, cfg, c: dict, caminho: Path, imprimir: bool) -> int | None:
    """Põe o anexo (já baixado) no grupo dele, ou cria o grupo, e decide a impressão."""
    if c.get("fonte") == OUTRO_LUGAR:
        grupo = _grupo_do_outro_lugar(con, c, caminho)
        if grupo == COPIA:
            con.execute("UPDATE anexos SET situacao='copia_no_caso' WHERE arquivo=?", (c["arquivo"],))
            con.commit()
            return None
    elif c["tabela"] == egarra.TABELA_TAREFA:
        grupo = _grupo_da_tarefa(con, c.get("id_tarefa"))
    else:
        grupo = _grupo_do_caso(con, c.get("id_caso"), caminho)
    campo = "pdf" if caminho.suffix.lower() == ".pdf" else "word"
    if isinstance(grupo, dict):
        id_grupo = grupo["id"]
        # 11/12/2026: o arquivo de um grupo já decidido (impresso) não é trocado; fica o que foi impresso
        novo = None if grupo.get("estado") not in estado.REDECIDIR and grupo.get(campo) else str(caminho)
        con.execute(f"UPDATE grupos SET {campo}=COALESCE(?, {campo}), contratante=COALESCE(contratante, ?) WHERE id=?",
                    (novo, c.get("contratante"), id_grupo))  # fmt: skip
    else:
        cur = con.execute(
            f"INSERT INTO grupos (id_tarefa, id_caso, contratante, {campo}, criado_em) VALUES (?, ?, ?, ?, ?)",
            (c.get("id_tarefa"), c.get("id_caso"), c.get("contratante"), str(caminho), estado.agora()),
        )
        id_grupo = cur.lastrowid
    con.execute("UPDATE anexos SET grupo=? WHERE arquivo=?", (id_grupo, c["arquivo"]))
    con.commit()
    if grupo == AMBIGUO:
        motivo = "anexo de parcela num caso com várias prestações recentes: confira se esta já foi impressa"
        _marcar(con, id_grupo, estado.SINALIZADA, motivo)
    elif not isinstance(grupo, dict) or grupo.get("estado") in estado.REDECIDIR:
        decidir(con, cfg, id_grupo, imprimir)
    return id_grupo


def _marcar(con, id_grupo: int, situacao: str, motivo: str | None, **extra) -> None:
    campos = {"estado": situacao, "motivo": motivo, "decidido_em": estado.agora(), **extra}
    con.execute(f"UPDATE grupos SET {', '.join(f'{k}=?' for k in campos)} WHERE id=?", (*campos.values(), id_grupo))
    con.commit()


def _ja_impressa(con, grupo: dict, valor: float | None) -> int | None:
    """Outro grupo do mesmo caso, impresso nos últimos 30 dias, com o mesmo valor do processo: é a mesma prestação
    anexada em mais de uma tarefa (Word numa, PDF na outra). Devolve o id dele.

    11/12/2026: "impresso" inclui o grupo marcado como resolvido na tela (impresso à mão): ele fica FEITA sem
    `impresso_em`, e antes não segurava a cópia anexada noutra tarefa."""
    if not grupo.get("id_caso") or not valor:
        return None
    limite = _txt(_agora_dt() - timedelta(days=DIAS_MESMA_PRESTACAO))
    for outro in con.execute(
        "SELECT id, valor_processo FROM grupos WHERE id_caso=? AND id<>? AND estado=? "
        "AND COALESCE(impresso_em, decidido_em) >= ?",
        (grupo["id_caso"], grupo["id"], estado.FEITA, limite),
    ):
        if documento.mesmo_valor(outro["valor_processo"], valor):
            return outro["id"]
    return None


def decidir(con, cfg, id_grupo: int, imprimir: bool) -> dict:
    grupo = estado.ler_grupo(con, id_grupo)
    pdf = Path(grupo["pdf"]) if grupo["pdf"] else None
    word = Path(grupo["word"]) if grupo["word"] else None
    tentativas = grupo["tentativas_word"] or 0
    valor = grupo["valor_processo"]
    if valor is None and (pdf or word):
        valor = documento.valor_do_processo(pdf or word)
        con.execute("UPDATE grupos SET valor_processo=? WHERE id=?", (valor, id_grupo))
    if (outro := _ja_impressa(con, grupo, valor)) is not None:
        motivo = f"a mesma prestação já foi impressa (item {outro}); não imprimi de novo"
        _marcar(con, id_grupo, estado.FEITA, motivo)
        return {"estado": estado.FEITA, "motivo": motivo}

    motivos: list[str] = []
    situacao = motivo_final = arquivo_impressao = paginas = None
    word_falhou = False
    for origem, arquivo in (("PDF", pdf), ("Word", word)):
        if not arquivo:
            continue
        if origem == "Word":
            try:
                arquivo = conversao.word_para_pdf(arquivo)
            except conversao.ConversaoFalhou as e:
                tentativas += 1
                word_falhou = True
                motivos.append(f"Word (tentativa {tentativas} de {conversao.TENTATIVAS_WORD}): {e}")
                continue
        try:
            n = documento.numero_de_paginas(arquivo)
        except Exception as e:  # noqa: BLE001 - PDF ilegível: tenta o outro arquivo
            motivos.append(f"{origem}: não deu para ler o PDF ({type(e).__name__})")
            continue
        pode, motivo = impressao.regra_de_paginas(n, cfg.limite_paginas)
        if not pode:
            motivos.append(f"{origem}: {motivo}")
            continue
        arquivo_impressao, paginas = arquivo, n
        if not imprimir:
            situacao, motivo_final = "pronta", f"teste: não enviei à impressora ({origem})"
            break
        # 11/12/2026: marcado antes do envio; se a rotina cair entre o envio e a marcação final, a próxima rodada
        # passa o grupo para CONFERIR (`_envios_interrompidos`) em vez de imprimir de novo
        _marcar(con, id_grupo, estado.ENVIANDO, f"enviando à impressora ({origem})")
        try:
            impressao.imprimir(arquivo, cfg.impressora or None)
        except impressao.ImpressaoIncerta as e:
            situacao, motivo_final = estado.CONFERIR, f"{origem}: {e}"
            break
        except impressao.ImpressoraIndisponivel as e:  # nada chegou à impressora: pode tentar o outro arquivo
            motivos.append(f"{origem}: {e}")
            arquivo_impressao = paginas = None
            continue
        except Exception as e:  # noqa: BLE001 - erro inesperado no envio: pode ter saído papel, nunca repete sozinho
            log.exception("envio do grupo %s", id_grupo)
            situacao, motivo_final = (
                estado.CONFERIR,
                f"{origem}: erro no envio ({type(e).__name__}): confira a impressora",
            )
            break
        situacao, motivo_final = estado.FEITA, None
        break

    if situacao is None:
        if not pdf and not word:
            situacao, motivo_final = estado.SINALIZADA, "sem arquivo PDF ou Word para imprimir"
        elif word_falhou and tentativas < conversao.TENTATIVAS_WORD:
            situacao, motivo_final = estado.NOVA_TENTATIVA, "; ".join(motivos) + " — tento de novo na próxima rodada"
        else:
            situacao, motivo_final = estado.SINALIZADA, "; ".join(motivos)
    extra = {"tentativas_word": tentativas}
    if arquivo_impressao:
        extra.update(arquivo_impressao=str(arquivo_impressao), paginas=paginas)
    if situacao == estado.FEITA:
        extra["impresso_em"] = estado.agora()
        log.info("impressa: grupo %s (%s, %s páginas)", id_grupo, grupo["contratante"], paginas)
    _marcar(con, id_grupo, situacao, motivo_final, **extra)
    return {"estado": situacao, "motivo": motivo_final, "paginas": paginas}


def imprimir_grupo(cfg, id_grupo: int, forcar_paginas: bool = False) -> str:
    """Reimprime (ou imprime à mão) a prestação de um grupo. Sem `forcar_paginas`, respeita o limite de páginas."""
    with trava, _conexao() as con:
        grupo = estado.ler_grupo(con, id_grupo)
        if not grupo:
            raise egarra.ErroEgarra("Item não encontrado.")
        arquivo = _arquivo_para_imprimir(grupo)
        n = documento.numero_de_paginas(arquivo)
        if not forcar_paginas:
            pode, motivo = impressao.regra_de_paginas(n, cfg.limite_paginas)
            if not pode:
                raise PaginasDemais(motivo)
        impressao.imprimir(arquivo, cfg.impressora or None)
        _marcar(con, id_grupo, estado.FEITA, "impressa pela tela", arquivo_impressao=str(arquivo), paginas=n,
                impresso_em=estado.agora())  # fmt: skip
        return f"Enviada para a impressora ({n} página(s))."


class PaginasDemais(Exception):
    pass


def _arquivo_para_imprimir(grupo: dict) -> Path:
    for campo in ("arquivo_impressao", "pdf"):
        if grupo.get(campo) and Path(grupo[campo]).is_file():
            return Path(grupo[campo])
    if grupo.get("word") and Path(grupo["word"]).is_file():
        try:
            return conversao.word_para_pdf(Path(grupo["word"]))
        except conversao.ConversaoFalhou as e:
            raise egarra.ErroEgarra(f"Não consegui converter o Word: {e}. Abra o arquivo e imprima pelo Word.") from e
    raise egarra.ErroEgarra("Este item não tem arquivo baixado para imprimir (veja o motivo na lista).")


def arquivo_do_item(item: dict) -> Path | None:
    for campo in ("arquivo_impressao", "pdf", "word", "caminho"):
        if item.get(campo) and Path(item[campo]).is_file():
            return Path(item[campo])
    return None


def anexo_e_prestacao(cfg, arquivo: str) -> str:
    """A pessoa confirmou que o anexo em dúvida é prestação: segue como qualquer prestação achada."""
    with trava, _conexao() as con:
        r = con.execute("SELECT * FROM anexos WHERE arquivo=?", (arquivo,)).fetchone()
        if not r or not r["caminho"] or not Path(r["caminho"]).is_file():
            raise egarra.ErroEgarra("O arquivo deste anexo não está mais na pasta de baixados.")
        c = {"arquivo": r["arquivo"], "fonte": r["fonte"], "tabela": r["tabela"], "id_tarefa": r["id_tarefa"],
             "id_parcela": r["id_parcela"], "id_caso": r["id_caso"], "contratante": r["contratante"],
             "nome_arquivo": r["nome_original"]}  # fmt: skip
        con.execute("UPDATE anexos SET situacao=?, motivo=? WHERE arquivo=?",
                    (estado.PRESTACAO, "confirmada pela pessoa na tela", arquivo))  # fmt: skip
        con.commit()
        id_grupo = gravar_prestacao(con, cfg, c, Path(r["caminho"]), imprimir=True)
        if id_grupo is None:
            return "Não imprimiu: é cópia de uma prestação que já está na lista (mesmo caso e mesmo valor)."
        g = estado.ler_grupo(con, id_grupo)
        return {"feita": "Prestação impressa."}.get(g["estado"], f"Não imprimiu: {g['motivo']}")


def anexo_nao_e_prestacao(arquivo: str) -> None:
    with trava, _conexao() as con:
        con.execute("UPDATE anexos SET situacao=?, motivo=? WHERE arquivo=?",
                    (estado.NAO_E, "marcado pela pessoa na tela: não é prestação", arquivo))  # fmt: skip
        con.commit()


def tentar_download_de_novo(arquivo: str) -> None:
    with trava, _conexao() as con:
        con.execute("UPDATE anexos SET situacao=?, proxima_em=NULL, primeira_falha=NULL, tentativas=0 WHERE arquivo=?",
                    (estado.BAIXANDO_ERRO, arquivo))  # fmt: skip
        con.commit()


def marcar_resolvido(id_grupo: int) -> None:
    with trava, _conexao() as con:
        _marcar(con, id_grupo, estado.FEITA, "marcado como resolvido na tela (impresso à mão)")


class _conexao:
    def __enter__(self):
        self.con = estado.conectar()
        return self.con

    def __exit__(self, *_):
        self.con.close()
