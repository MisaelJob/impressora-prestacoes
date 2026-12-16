"""O arquivo é uma prestação de contas? Cópia de `recebimentos/classificador.py` (08/12/2026).

Três vereditos: PRESTACAO (título no começo e pelo menos dois dos três elementos: o que entrou, o que o escritório
retém, o que sobra para o cliente), NAO_E (contrato, e-mail impresso, documento sem o título nem o conceito) e DUVIDA
(sem texto legível, título sem o conceito, conceito sem o título, título depois de outro tipo de documento).
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass

PRESTACAO, NAO_E, DUVIDA = "prestacao", "nao_e", "duvida"

# o título tem de estar no começo: medido em 24/11/2026, o título está até o caractere 94 nas prestações; o
# contrato de honorários cita "prestação de contas" numa cláusula, no caractere 4.864
LIMITE_TITULO = 500
TITULO = re.compile(r"PRESTACAO\s+D[AEO]S?\s+CONTAS?")

# o que vem antes do título e diz que o documento é outra coisa (nunca prestação)
MARCAS_CONTRATO = ("CONTRATO",)
MARCAS_EMAIL = ("OUTLOOK", "ITENS ENVIADOS", "CAIXA DE ENTRADA", "ASSUNTO:", "ENVIADO:", "ENVIADA:", "DE:", "PARA:")

# o que no começo do documento (antes do título, ou no começo quando não há título) aponta outro tipo de documento;
# antes do título não condena sozinho (a Gala tem o cabeçalho do processo antes do título): vira dúvida
MARCAS_OUTRO_DOCUMENTO = (
    "COMPROVANTE", "RECIBO", "EXTRATO", "ALVARA ELETRONICO", "ALVARA DE LEVANTAMENTO", "MANDADO DE LEVANTAMENTO",
    "PODER JUDICIARIO", "EXCELENTISSIMO", "EXMO", "MERITISSIMO", "PROCURACAO", "DECLARACAO DE HIPOSSUFICIENCIA",
    "NOTA FISCAL", "BOLETO", "GUIA DE", "MEMORIA DE CALCULO", "PLANILHA DE CALCULO", "CALCULO DE LIQUIDACAO",
    "SENTENCA", "DESPACHO", "INTIMACAO", "PETICAO", "RATEIO DE HONORARIOS", "TERMO DE",
)  # fmt: skip

# os três elementos do conceito (procurados no texto todo, até `LIMITE_CONCEITO`)
LIMITE_CONCEITO = 12_000
ELEMENTOS = {
    "recebido": (
        "ALVARA", "LEVANTAMENTO", "LEVANTADO", "DEPOSITO", "DEPOSITADO", "VALOR RECEBIDO", "VALORES RECEBIDOS",
        "RECEBIDO NA CONTA", "CREDITO EM CONTA", "CREDITADO", "RPV", "REQUISICAO DE PEQUENO VALOR", "PRECATORIO",
        "ORIGEM DOS VALORES", "VALOR BRUTO", "VALOR TOTAL",
    ),
    "retido": ("HONORARIO", "DESPESAS", "CUSTAS", "NAO INCIDEM", "SEM RETENCAO", "NAO HA RETENCAO"),
    "repasse": (
        "REPASS", "VALOR LIQUIDO", "LIQUIDO A", "LIQUIDO AO", "PAGAMENTO A(O) CLIENTE", "PAGAMENTO AO CLIENTE",
        "PAGAMENTO A CLIENTE", "CLIENTE BENEFICIARI", "A RECEBER PELO", "VALOR DEVIDO AO CLIENTE",
        "VALOR DEVIDO A CONTRATANTE", "VALOR DEVIDO AO CONTRATANTE", "QUITACAO",
    ),
}  # fmt: skip
VALOR = re.compile(r"\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2}")


@dataclass(frozen=True)
class Classificacao:
    veredito: str  # PRESTACAO | NAO_E | DUVIDA
    motivo: str  # frase curta, para o log e para a pendência
    elementos: tuple[str, ...] = ()  # quais dos três elementos do conceito o documento tem
    sem_texto: bool = False  # o arquivo não tem texto legível: a dúvida é de leitura, não de conteúdo

    @property
    def e_prestacao(self) -> bool:
        return self.veredito == PRESTACAO

    def como_dict(self) -> dict:
        return {"veredito": self.veredito, "motivo": self.motivo, "elementos": list(self.elementos),
                "sem_texto": self.sem_texto}  # fmt: skip


def plano(texto: str) -> str:
    """Maiúsculo, sem acento, espaços juntados (o PDF quebra linha no meio das frases)."""
    sem_acento = unicodedata.normalize("NFKD", texto or "").encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", sem_acento.upper()).strip()


def _tem(trecho: str, marcas) -> list[str]:
    achadas = []
    for m in marcas:
        # marca curta (EXMO, RPV, DE:) só vale como palavra inteira
        padrao = rf"(?<![A-Z]){re.escape(m)}" + (r"(?![A-Z])" if m[-1].isalpha() and len(m) <= 5 else "")
        if re.search(padrao, trecho):
            achadas.append(m)
    return achadas


def elementos_do_conceito(texto_plano: str) -> tuple[str, ...]:
    corpo = texto_plano[:LIMITE_CONCEITO]
    return tuple(nome for nome, marcas in ELEMENTOS.items() if _tem(corpo, marcas))


def classificar(texto: str) -> Classificacao:
    t = plano(texto)
    if len(t) < 40:
        return Classificacao(
            DUVIDA, "arquivo sem texto legível (escaneado, imagem ou formato que o código não lê)", sem_texto=True
        )
    elementos = elementos_do_conceito(t)
    # um valor basta: há prestação legítima de valor único ("NÃO HÁ HONORÁRIOS. VALOR TOTAL DO CLIENTE")
    tem_valores = bool(VALOR.search(t[:LIMITE_CONCEITO]))
    conceito_completo = len(elementos) == 3 and tem_valores
    inicio = t[:LIMITE_TITULO]
    titulo = TITULO.search(inicio)
    if not titulo:
        if conceito_completo and not _tem(t[:200], MARCAS_OUTRO_DOCUMENTO + MARCAS_CONTRATO):
            return Classificacao(
                DUVIDA, "tem recebido, retenção e repasse ao cliente, mas não o título PRESTAÇÃO DE CONTAS", elementos
            )
        return Classificacao(NAO_E, "sem o título PRESTAÇÃO DE CONTAS no começo", elementos)
    antes = inicio[: titulo.start()]
    if _tem(antes, MARCAS_CONTRATO):
        return Classificacao(NAO_E, "contrato (CONTRATO antes do título)", elementos)
    email = _tem(antes, MARCAS_EMAIL)
    if email:
        return Classificacao(NAO_E, f"e-mail impresso ({email[0]} antes do título)", elementos)
    outro = _tem(antes, MARCAS_OUTRO_DOCUMENTO)
    if outro:
        return Classificacao(DUVIDA, f"título depois de {outro[0]} (pode ser outro tipo de documento)", elementos)
    if len(elementos) >= 2 and tem_valores:
        return Classificacao(PRESTACAO, "título e conteúdo de prestação de contas", elementos)
    faltam = [e for e in ELEMENTOS if e not in elementos] + ([] if tem_valores else ["valores"])
    return Classificacao(DUVIDA, f"tem o título, mas falta conteúdo de prestação ({', '.join(faltam)})", elementos)
