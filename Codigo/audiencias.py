"""Lê a planilha de audiências trabalhistas e devolve um DataFrame organizado."""

import re
import warnings
from datetime import date, datetime

import pandas as pd

import gcpj

# A planilha tem uma validação de lista estendida (R346:R347) que o openpyxl
# não conhece e descarta ao ler. É esperado e não afeta a leitura.
warnings.filterwarnings(
    "ignore", message="Data Validation extension is not supported"
)

PADRAO_DATA_TEXTO = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{2,4})$")

ABA = "Acompanhamento_Audiências"
LINHA_DADOS = 10  # os dados começam na linha 11 do Excel (0-indexed)

# Mapa posicional: índice da coluna no Excel (0-indexed) -> nome limpo.
# Usa posição porque o cabeçalho é mesclado em duas linhas (8 e 9).
COLUNAS = {
    1: "data_solicitacao_dejur",    # B
    3: "codigo_funcional",          # D
    4: "nome",                      # E
    5: "area",                      # F
    6: "saida",                     # G
    7: "gcpj",                      # H
    40: "historico",                # AO
    41: "status",                   # AP
    42: "data_ultima_atualizacao",  # AQ
}

# Blocos de audiência: K, P, U, Z, AE, AJ -> Data, Horário, Status, Prévia
for _base, _n in {10: 1, 15: 2, 20: 3, 25: 4, 30: 5, 35: 6}.items():
    COLUNAS[_base] = f"aud{_n}_data"
    COLUNAS[_base + 1] = f"aud{_n}_horario"
    COLUNAS[_base + 2] = f"aud{_n}_status"
    COLUNAS[_base + 3] = f"aud{_n}_previa"

COLUNAS_DATA = ["data_solicitacao_dejur", "data_ultima_atualizacao"]
COLUNAS_DATA += [f"aud{n}_data" for n in range(1, 7)]

# 'saida' fica como texto: em ~100 linhas o valor é 'Ativo', 'S/I' ou '-',
# que é informação de verdade e não uma data faltando.
COLUNAS_TEXTO = ["nome", "area", "status", "historico", "saida"]
COLUNAS_TEXTO += [f"aud{n}_{c}" for n in range(1, 7) for c in ("status", "previa")]

ORDEM = [
    "gcpj", "codigo_funcional", "nome", "area", "saida",
    "data_solicitacao_dejur", "status", "data_ultima_atualizacao",
    *[f"aud{n}_{c}" for n in range(1, 7) for c in ("data", "horario", "status", "previa")],
    "historico",
]


def separar_gcpjs(valor):
    """'2201037508 / 2300174163' -> ['2201037508', '2300174163']."""
    return gcpj.separar(valor)


def _para_data(serie):
    """Converte para data sem deixar o dateutil adivinhar formato.

    As colunas de data têm texto solto no meio ('-', 'CONCILIAÇÃO',
    'PRESENCIAL'). Jogar isso no pd.to_datetime dispara o fallback do
    dateutil, que além do warning pode inventar uma data a partir de
    texto. Aqui só passa o que já é data ou o que casa com dd/mm/aaaa.
    """

    def converter(valor):
        if isinstance(valor, (pd.Timestamp, datetime, date)):
            return pd.Timestamp(valor)

        if isinstance(valor, str):
            achado = PADRAO_DATA_TEXTO.match(valor.strip())
            if achado:
                dia, mes, ano = (int(p) for p in achado.groups())
                ano += 2000 if ano < 100 else 0
                try:
                    return pd.Timestamp(year=ano, month=mes, day=dia)
                except ValueError:
                    return pd.NaT

        return pd.NaT

    return serie.map(converter).astype("datetime64[ns]")


def carregar(caminho):
    df = pd.read_excel(caminho, sheet_name=ABA, header=None, skiprows=LINHA_DADOS)
    df = df[list(COLUNAS)].rename(columns=COLUNAS)
    df = df.dropna(how="all")

    # GCPJ sempre como string limpa (o pandas lê como int e quebra o filtro)
    df["gcpj"] = (
        df["gcpj"]
        .apply(lambda v: str(int(v)) if isinstance(v, float) and v.is_integer() else v)
        .astype("string")
        .str.replace(r"\s+", " ", regex=True)
        .str.strip()
        .replace({"-": pd.NA, "": pd.NA, "nan": pd.NA})
    )

    for coluna in COLUNAS_DATA:
        df[coluna] = _para_data(df[coluna])

    for coluna in COLUNAS_TEXTO:
        df[coluna] = df[coluna].astype("string").str.strip()

    return df[ORDEM].reset_index(drop=True)


def to_registros(df):
    """Converte o DataFrame numa lista de dicts, com os GCPJs já separados.

    A busca acontece em Python puro sobre essa lista. Indexar o DataFrame
    com máscara booleana (df[mascara]) passa pelo take_nd do pandas, que
    com colunas de dtypes misturados chega a derrubar o processo inteiro
    com access violation no Windows. São 434 linhas: não compensa o risco.
    """
    registros = df.to_dict("records")
    for registro in registros:
        registro["gcpj_lista"] = separar_gcpjs(registro.get("gcpj"))
        registro["gcpj_chaves"] = gcpj.chaves(registro.get("gcpj"))
    return registros


def buscar_gcpj(dados, procurado):
    """Devolve todos os processos que contêm esse GCPJ (lista de dicts).

    Aceita o DataFrame ou a lista já pronta de to_registros(). Uma célula
    pode ter mais de um GCPJ e um GCPJ pode estar em mais de uma linha
    (cadastro duplicado), então o retorno é sempre uma lista.
    """
    alvos = gcpj.chaves(procurado)
    if not alvos:
        return []

    registros = dados if isinstance(dados, list) else to_registros(dados)

    return [
        registro
        for registro in registros
        if alvos & (registro.get("gcpj_chaves") or gcpj.chaves(registro.get("gcpj")))
    ]


def listar_audiencias(processo):
    """Todas as audiências já registradas no processo, em ordem de bloco."""
    audiencias = []
    for numero in range(1, 7):
        data = processo.get(f"aud{numero}_data")
        if data is None or pd.isna(data):
            continue
        audiencias.append({
            "numero": numero,
            "data": data,
            "horario": processo.get(f"aud{numero}_horario"),
            "status": processo.get(f"aud{numero}_status"),
            "previa": processo.get(f"aud{numero}_previa"),
        })
    return audiencias


def obter_proxima_audiencia(processo, referencia=None):
    """Próxima audiência a partir de hoje; senão, a última preenchida."""
    referencia = referencia or datetime.now()

    preenchidas = []
    futuras = []

    for numero in range(1, 7):
        data = processo.get(f"aud{numero}_data")
        if data is None or pd.isna(data):
            continue

        audiencia = {
            "numero": numero,
            "data": data,
            "horario": processo.get(f"aud{numero}_horario"),
            "status": processo.get(f"aud{numero}_status"),
            "previa": processo.get(f"aud{numero}_previa"),
        }

        preenchidas.append(audiencia)
        if data >= referencia:
            futuras.append(audiencia)

    if futuras:
        return min(futuras, key=lambda a: a["data"])
    if preenchidas:
        return max(preenchidas, key=lambda a: a["data"])
    return None
