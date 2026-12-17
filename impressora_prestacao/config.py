"""Configuração do programa: um JSON simples na pasta do usuário, editado pela tela de Configurações.

Tudo fica em `%LOCALAPPDATA%\\ImpressoraPrestacoes` (configuração, banco de controle, arquivos baixados, perfil do
navegador e registro). Desinstalar é apagar essa pasta e a pasta do programa.

Senhas (11/12/2026, decisão do Misael): no `config.json` elas ficam cifradas pelo Windows (DPAPI, escopo do usuário),
como `dpapi:<base64>`; só o mesmo usuário do Windows, na mesma máquina, decifra. Config antigo com senha em texto puro
é lido e regravado cifrado. Senha que não decifra (outro usuário ou máquina) volta vazia: preencher de novo na tela.
"""

from __future__ import annotations

import base64
import json
import logging
import os
import threading
from dataclasses import asdict, dataclass, fields
from datetime import datetime
from pathlib import Path

NOME_PROGRAMA = "Impressora de Prestações"
VERSAO = "1.0.0"


def pasta_dados() -> Path:
    base = os.environ.get("IMPRESSORA_PRESTACOES_DADOS") or os.path.join(
        os.environ.get("LOCALAPPDATA") or str(Path.home()), "ImpressoraPrestacoes"
    )
    pasta = Path(base)
    pasta.mkdir(parents=True, exist_ok=True)
    return pasta


def pasta(nome: str) -> Path:
    p = pasta_dados() / nome
    p.mkdir(parents=True, exist_ok=True)
    return p


@dataclass
class Config:
    ativo: bool = False
    impressora: str = ""  # vazio = impressora padrão do Windows
    intervalo_min: int = 1
    inicio: str = ""  # só imprime anexos cadastrados depois deste momento (AAAA-MM-DD HH:MM:SS)
    limite_paginas: int = 4
    egarra_url: str = "https://egarra.garrastazu.adv.br"
    egarra_email: str = ""
    egarra_senha: str = ""
    db_host: str = ""
    db_porta: int = 3306
    db_usuario: str = ""
    db_senha: str = ""
    db_nome: str = ""
    email_para: str = ""  # destinatários do resumo (separados por vírgula)
    email_auto: bool = False  # envia sozinho nos dias úteis
    email_hora: str = "17:00"
    email_via: str = "web"  # "web" (Outlook na web / novo Outlook) ou "classico" (Outlook clássico instalado)
    aviso_para: str = ""  # destinatários do aviso das prestações a pagar (14/12/2026)
    aviso_auto: bool = False  # envia sozinho nos dias úteis
    aviso_hora: str = "16:00"  # como no projeto: 16:00 nos dias úteis
    aviso_hora_sexta: str = "14:00"  # e 14:00 na sexta
    pasta_bancos: str = ""  # pasta raiz dos extratos Excel (BANCOS\<BANCO>\<ANO>\<Banco> <Mês> <ANO>.xlsx)

    def faltando(self) -> list[str]:
        """O que falta preencher para a rotina rodar. O login do eGarra é opcional: sem ele, vale a sessão aberta
        pelo botão 'Entrar no eGarra'."""
        nomes = {
            "db_host": "endereço do banco", "db_usuario": "usuário do banco", "db_senha": "senha do banco",
            "db_nome": "nome do banco",
        }  # fmt: skip
        return [rotulo for campo, rotulo in nomes.items() if not str(getattr(self, campo)).strip()]


_trava = threading.Lock()
log = logging.getLogger("impressora")
SENHAS = ("egarra_senha", "db_senha")
PREFIXO_CIFRADO = "dpapi:"


def _proteger(dados: bytes) -> bytes:
    import win32crypt

    return win32crypt.CryptProtectData(dados, "Impressora de Prestações", None, None, None, 0x1)  # UI_FORBIDDEN


def _desproteger(dados: bytes) -> bytes:
    import win32crypt

    return win32crypt.CryptUnprotectData(dados, None, None, None, 0x1)[1]


def cifrar(senha: str) -> str:
    if not senha:
        return ""
    return PREFIXO_CIFRADO + base64.b64encode(_proteger(senha.encode("utf-8"))).decode("ascii")


def decifrar(valor: str) -> tuple[str, bool]:
    """(senha, estava_cifrada). Texto sem o prefixo é senha antiga em texto puro."""
    if not valor or not str(valor).startswith(PREFIXO_CIFRADO):
        return valor or "", False
    try:
        return _desproteger(base64.b64decode(valor[len(PREFIXO_CIFRADO) :])).decode("utf-8"), True
    except Exception:  # noqa: BLE001 - outro usuário/máquina ou valor estragado
        log.warning("senha do config.json não decifrou nesta conta do Windows: preencha de novo")
        return "", True


def padrao_banco() -> dict:
    """Dados do banco embutidos no .exe pelo `montar.ps1` (lidos do .env da máquina que monta, no módulo gerado
    `impressora_padrao_banco`, que nunca vai ao git). Rodando pelo código, sem ele: vazio."""
    try:
        import impressora_padrao_banco  # type: ignore[import-not-found]
    except ImportError:
        return {}
    return dict(impressora_padrao_banco.BANCO)


def arquivo() -> Path:
    return pasta_dados() / "config.json"


def carregar() -> Config:
    with _trava:
        try:
            dados = json.loads(arquivo().read_text(encoding="utf-8"))
        except (OSError, ValueError):
            dados = {}
    regravar = False
    for campo in SENHAS:
        if dados.get(campo):
            dados[campo], cifrada = decifrar(dados[campo])
            regravar = regravar or not cifrada  # senha antiga em texto puro: regrava cifrada
    validos = {f.name for f in fields(Config)}
    for campo, valor in padrao_banco().items():  # banco embutido na montagem: vale enquanto o campo estiver vazio
        if campo in validos and not dados.get(campo):
            dados[campo] = valor
    cfg = Config(**{k: v for k, v in dados.items() if k in validos})
    if not cfg.inicio:
        # primeira vez: começa agora, para não imprimir o histórico inteiro
        cfg.inicio = datetime.now().replace(microsecond=0).isoformat(sep=" ")
        regravar = True
    if regravar:
        salvar(cfg)
    return cfg


def salvar(cfg: Config) -> None:
    with _trava:
        destino = arquivo()
        temporario = destino.with_suffix(".tmp")
        dados = asdict(cfg)
        for campo in SENHAS:
            dados[campo] = cifrar(dados.get(campo) or "")
        temporario.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(temporario, destino)
