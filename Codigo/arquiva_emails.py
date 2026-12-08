"""Arquiva os e-mails processados como Item do Outlook (.msg).

Estrutura criada:

    Historico de emails por funcionario/
        NOME DO FUNCIONARIO/
            2600498796/
                2026-09-23 14h32 - RE GCPJ 2600498796 [a1b2c3d4].msg

O nome do funcionário vem da planilha (coluna E), localizado pelo GCPJ
que o extracao.py tirou do assunto.
"""

import hashlib
import re
from datetime import datetime
from pathlib import Path

import gcpj

OL_MSG_UNICODE = 9  # preserva acentuação; o formato .msg comum (3) é ANSI

PASTA_SEM_CADASTRO = "_GCPJ nao localizado"
PASTA_SEM_GCPJ = "_Sem GCPJ no assunto"

LIMITE_NOME_ARQUIVO = 120
try:
    from config import LIMITE_CAMINHO
except ImportError:  # uso isolado, fora do projeto
    LIMITE_CAMINHO = 250

_INVALIDOS = r'[<>:"/\\|?*\x00-\x1f]'

# A marca do EntryID, entre colchetes no fim do nome do arquivo.
PADRAO_MARCA = re.compile(r"\[([0-9a-f]{8})\]")


# ----------------------------------------------------------------------
# Nomes e caminhos
# ----------------------------------------------------------------------

def sanitizar(texto, limite=LIMITE_NOME_ARQUIVO):
    """Deixa o texto válido como nome de pasta/arquivo no Windows."""
    texto = re.sub(_INVALIDOS, " ", str(texto or ""))
    texto = re.sub(r"\s+", " ", texto).strip()
    texto = texto[:limite].strip()
    texto = texto.rstrip(". ")  # Windows não aceita ponto/espaço no fim
    return texto or "sem titulo"


def separar_gcpjs(valor):
    """'2201037508 / 2300174163' -> ['2201037508', '2300174163']."""
    return gcpj.separar(valor)


def mapear_nomes(df):
    """Monta {gcpj: nome} a partir do DataFrame da planilha."""
    mapa = {}
    for _, linha in df.iterrows():
        nome = linha.get("nome")
        if nome is None or str(nome).strip() in ("", "nan", "<NA>"):
            continue
        for numero in separar_gcpjs(linha.get("gcpj")):
            mapa.setdefault(numero, str(nome).strip())
    return mapa


def _data_do_email(recebido):
    """O extracao.py guarda 'recebido' como str; aceita datetime também."""
    if isinstance(recebido, datetime):
        return recebido

    texto = str(recebido).strip()

    try:  # formato que o extracao.py gera: '2026-09-21 14:07:54.244000+00:00'
        return datetime.fromisoformat(texto)
    except ValueError:
        pass

    for formato in ("%Y-%m-%d %H:%M:%S", "%d/%m/%Y %H:%M:%S", "%m/%d/%y %H:%M:%S"):
        try:
            return datetime.strptime(texto[:19], formato)
        except ValueError:
            continue
    return None


def marca_do_email(entry_id):
    """Identidade do e-mail no nome do arquivo, entre colchetes.

    Vem do EntryID do Outlook, então não muda se o assunto for editado
    nem se a pasta de destino mudar de nome.
    """
    return hashlib.md5(str(entry_id).encode()).hexdigest()[:8]


def nome_arquivo(assunto, recebido, entry_id):
    """Nome estável: rodar de novo gera exatamente o mesmo arquivo."""
    data = _data_do_email(recebido)
    prefixo = data.strftime("%Y-%m-%d %Hh%M") if data else "sem data"

    assunto_limpo = sanitizar(assunto, limite=90)
    return f"{prefixo} - {assunto_limpo} [{marca_do_email(entry_id)}].msg"


def pastas_destino(raiz, gcpjs, mapa_nomes):
    """Uma pasta por GCPJ do assunto: raiz/NOME/GCPJ."""
    raiz = Path(raiz)

    if not gcpjs:
        return [raiz / PASTA_SEM_GCPJ]

    destinos = []
    for numero in gcpjs:
        nome = mapa_nomes.get(numero)
        pasta_nome = sanitizar(nome) if nome else PASTA_SEM_CADASTRO
        destinos.append(raiz / pasta_nome / sanitizar(numero, limite=40))
    return destinos


def _encurtar(caminho):
    """Corta o assunto no nome do arquivo, preservando data e marca.

    A marca entre colchetes fica no fim do nome e é o que identifica a
    mensagem nas execuções seguintes. Cortar o fim do nome — que é o que
    a versão anterior fazia — levava a marca junto, e o mesmo e-mail
    seria arquivado de novo a cada execução. Com a raiz na pasta de rede
    ocupando 111 caracteres, esse corte deixou de ser exceção.
    """
    caminho = Path(caminho)
    excesso = len(str(caminho)) - LIMITE_CAMINHO
    if excesso <= 0:
        return caminho

    haste = caminho.stem
    achado = PADRAO_MARCA.search(haste)
    corte = achado.start() if achado else len(haste)
    sufixo = haste[corte:]           # "[4c3197da]"
    miolo = haste[:corte]            # "2026-10-09 10h20 - assunto "

    novo = miolo[: max(19, len(miolo) - excesso - 1)].rstrip(". ")
    final = caminho.with_name(f"{novo} {sufixo}{caminho.suffix}".strip())

    if len(str(final)) > 260:
        raise ValueError(
            f"caminho de {len(str(final))} caracteres passa do limite do "
            f"Windows mesmo após encurtar. Encurte o nome da pasta de "
            f"rede ou do funcionário: {final}"
        )

    return final


# ----------------------------------------------------------------------
# Índice do que já foi arquivado
# ----------------------------------------------------------------------

# Sem a marcação automática de lido, a mesma mensagem volta em toda
# execução. Comparar só o caminho de destino não basta, porque a pasta
# muda de nome quando o funcionário é cadastrado depois ou quando alguém
# corrige o nome na planilha. A identidade real é o par
# (marca do EntryID, GCPJ da pasta), e os dois são estáveis.

_indices = {}


def _indexar(raiz, pasta_nome):
    """Mapeia {marca: caminho} dos .msg daquele GCPJ, em qualquer funcionário.

    Varre só as pastas do GCPJ em questão, não a árvore inteira: numa
    pasta de rede cada listagem de diretório é uma ida ao servidor, e a
    base já tem mais de 400 funcionários.
    """
    raiz = Path(raiz)
    chave = (str(raiz), pasta_nome)

    if chave not in _indices:
        indice = {}

        if raiz.exists():
            # raiz/<FUNCIONÁRIO>/<GCPJ>/*.msg — pega mesmo se o nome do
            # funcionário tiver mudado entre uma execução e outra.
            caminhos = list(raiz.glob(f"*/{pasta_nome}/*.msg"))
            # raiz/<pasta especial>/*.msg (sem GCPJ, GCPJ não localizado)
            caminhos += list((raiz / pasta_nome).glob("*.msg"))

            for caminho in caminhos:
                achado = PADRAO_MARCA.search(caminho.stem)
                if achado:
                    indice.setdefault(achado.group(1), caminho)

        _indices[chave] = indice

    return _indices[chave]


def limpar_indice():
    """Esquece o que foi varrido. Útil em teste e entre execuções longas."""
    _indices.clear()


# ----------------------------------------------------------------------
# Gravação
# ----------------------------------------------------------------------

def arquivar_email(namespace, email, mapa_nomes, raiz):
    """Salva um e-mail como .msg em cada pasta de GCPJ. Devolve relatório."""
    gcpjs = email.get("gcpjs") or separar_gcpjs(email.get("gcpj"))
    arquivo = nome_arquivo(email.get("assunto"), email.get("recebido"),
                           email.get("entry_id"))

    relatorio = {
        "entry_id": email.get("entry_id"),
        "gcpj": email.get("gcpj"),
        "salvos": [],
        "ja_existiam": [],
        "erros": [],
    }

    marca = marca_do_email(email.get("entry_id"))
    item = None

    for pasta in pastas_destino(raiz, gcpjs, mapa_nomes):
        destino = _encurtar(pasta / arquivo)
        indice = _indexar(raiz, pasta.name)

        # Procura por identidade, não por caminho: pega o arquivo mesmo
        # que ele tenha ficado sob outro nome de funcionário.
        anterior = indice.get(marca)
        if anterior is not None:
            relatorio["ja_existiam"].append(str(anterior))
            continue

        if destino.exists():
            relatorio["ja_existiam"].append(str(destino))
            indice[marca] = destino
            continue

        try:
            pasta.mkdir(parents=True, exist_ok=True)

            if item is None:  # só busca no Outlook se for realmente gravar
                item = namespace.GetItemFromID(email["entry_id"])

            item.SaveAs(str(destino), OL_MSG_UNICODE)
            relatorio["salvos"].append(str(destino))
            indice[marca] = destino

        except Exception as erro:
            relatorio["erros"].append(f"{destino}: {erro}")

    return relatorio


def arquivar_emails(emails, df, raiz, namespace=None):
    """Arquiva uma lista de e-mails (o formato que o extracao.py devolve)."""
    if namespace is None:
        from extracao import obter_namespace
        namespace = obter_namespace()

    mapa = mapear_nomes(df)

    return [arquivar_email(namespace, email, mapa, raiz) for email in emails]


if __name__ == "__main__":
    import json

    from audiencias import carregar

    ARQUIVO_EXCEL = r"C:\Automacao\Audiencia\AudiênciasTrabalhistas.xlsx"
    PASTA_RAIZ = r"C:\Automacao\Audiencia\Historico de emails por funcionario"

    with open("emails.json", encoding="utf-8") as f:
        emails = json.load(f)

    relatorios = arquivar_emails(emails, carregar(ARQUIVO_EXCEL), PASTA_RAIZ)

    for relatorio in relatorios:
        for caminho in relatorio["salvos"]:
            print(f"ok       {caminho}")
        for caminho in relatorio["ja_existiam"]:
            print(f"existia  {caminho}")
        for erro in relatorio["erros"]:
            print(f"ERRO     {erro}")
