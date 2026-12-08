"""Leitura e comparação de GCPJ, num lugar só.

A base usa dois formatos:

    2600612514      dez dígitos, o caso comum (438 dos 440 processos)
    125955.0-6      com ponto e traço, de processos mais antigos
    240092158J0     onze posições com uma letra no meio

Uma célula ou um assunto pode trazer mais de um GCPJ, separados por
barra. O texto original é sempre preservado — é o que a equipe lê na
planilha. A comparação é que ignora pontuação, para que '125955.0-6'
no assunto encontre '1259550-6' ou '12595506' na planilha.
"""

import re

# Os formatos aceitos, em ordem: o pontuado primeiro, senão '125955'
# sozinho (6 posições) ficaria de fora por ser curto demais.
TOKEN = r"\d{1,9}\.\d{1,3}-\d{1,3}|[0-9A-Z]{8,12}"

PADRAO_TOKEN = re.compile(TOKEN, re.IGNORECASE)

# "GCPJ: 125955.0-6" ou "GCPJ 2201037508 / 2300174163"
PADRAO_ROTULADO = re.compile(
    rf"GCPJ:?\s*((?:{TOKEN})(?:\s*/\s*(?:{TOKEN}))*)", re.IGNORECASE
)

SEPARADORES = re.compile(r"[/;,\n]+")

VAZIOS = {"", "-", "–", "—", "nan", "none", "<na>"}


def normalizar(valor):
    """Chave de comparação: só letras e dígitos, em maiúsculas.

    '125955.0-6' e '1259550-6' viram '12595506'. Serve para comparar,
    nunca para gravar: o que vai para a planilha é o texto original.
    """
    return re.sub(r"[^0-9A-Z]", "", str(valor or "").upper())


def separar(valor):
    """Devolve os GCPJs de uma célula ou de um texto, como vieram.

    Aceita o que o openpyxl e o pandas entregam: int, float, None, str.
    """
    if valor is None:
        return []

    # O pandas devolve float para célula numérica vazia ou com NaN.
    if isinstance(valor, float):
        if valor != valor:  # NaN
            return []
        if valor.is_integer():
            valor = int(valor)

    texto = str(valor).strip()
    if texto.lower() in VAZIOS:
        return []

    partes = [p.strip() for p in SEPARADORES.split(texto) if p.strip()]
    return [p for p in partes if p.lower() not in VAZIOS]


def chaves(valor):
    """As formas normalizadas dos GCPJs de um valor, para comparar."""
    return {normalizar(p) for p in separar(valor) if normalizar(p)}


def coincide(a, b):
    """True se os dois valores têm algum GCPJ em comum."""
    return bool(chaves(a) & chaves(b))


def extrair_do_assunto(assunto):
    """Os GCPJs citados num assunto de e-mail, como vieram escritos."""
    achado = PADRAO_ROTULADO.search(str(assunto or ""))
    if not achado:
        return []
    return [g.upper() for g in PADRAO_TOKEN.findall(achado.group(1))]
