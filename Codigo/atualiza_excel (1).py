"""Aplica na planilha as respostas em JSON devolvidas pelo agente.

Usa openpyxl (não pandas) para gravar: preserva formatação, mesclagens,
validações de lista e o resto da aba intactos, escrevendo só nas células
dos processos que mudaram.
"""

import json
import os
import re
import shutil
import unicodedata
from copy import copy
from datetime import date, datetime, time
from pathlib import Path
from time import sleep

import openpyxl

import gcpj

ABA_STATUS = "Lista de Status"

ABA = "Acompanhamento_Audiências"
PRIMEIRA_LINHA = 11  # os dados começam na linha 11

COL_GCPJ = 8    # H
COL_SOLICITACAO = 2  # B
COL_NOME = 5         # E
COL_HISTORICO = 41  # AO
COL_STATUS = 42     # AP
COL_ATUALIZACAO = 43  # AQ

# Colunas-base de cada bloco de audiência: K, P, U, Z, AE, AJ
BLOCOS = {1: 11, 2: 16, 3: 21, 4: 26, 5: 31, 6: 36}
MAX_BLOCOS = len({1: 11, 2: 16, 3: 21, 4: 26, 5: 31, 6: 36})

OFFSET_DATA = 0
OFFSET_HORARIO = 1
OFFSET_STATUS = 2
OFFSET_PREVIA = 3

# Fallback caso a aba "Lista de Status" suma. O certo é ler da planilha,
# porque a lista muda sem ninguém avisar o código.
STATUS_PADRAO = {
    "processo": {
        "Audiência Realizada", "Fluxo Finalizado", "Prévia Realizada",
        "Aguardando retorno do DEJUR", "Aguardando retorno do escritório",
        "Aguardando retorno do Gestor", "Pendente IPC", "Cancelado",
        "GCPJ não atendido pelo IPC", "Indicações Realizadas", "Prévia Agendada",
    },
    "audiencia": {"Agendada", "Cancelada", "Realizada"},
    "previa": {"Aguardando agendamento", "Agendada", "Realizada", "Cancelada"},
}

# Colunas da aba "Lista de Status": A = processo, C = audiência, D = prévia.
COLUNAS_LISTA_STATUS = {"processo": 1, "audiencia": 3, "previa": 4}

# Sinônimos que a planilha e o agente escrevem de formas diferentes.
SINONIMOS = {"cancelado": "cancelada", "cancelada": "cancelado"}

VAZIOS = {"-", "–", "—", "n/a", "na", ""}


class ErroAtualizacao(Exception):
    pass


# ----------------------------------------------------------------------
# Localização
# ----------------------------------------------------------------------

def _gcpjs_da_celula(valor):
    """Uma célula pode ter mais de um GCPJ: '2201037508 / 2300174163'."""
    return gcpj.separar(valor)


def localizar_linhas(ws, procurado):
    """Linhas que contêm qualquer um dos GCPJs procurados.

    Aceita consulta com mais de um GCPJ ('2201037508 / 2300174163') e
    também encontra células que guardam mais de um.
    """
    alvos = gcpj.chaves(procurado)
    if not alvos:
        return []

    return [
        linha
        for linha in range(PRIMEIRA_LINHA, ws.max_row + 1)
        if alvos & gcpj.chaves(ws.cell(linha, COL_GCPJ).value)
    ]


def _para_data(valor):
    """Aceita 'DD/MM/AAAA' (o que o agente devolve) ou datetime."""
    if isinstance(valor, datetime):
        return valor
    if isinstance(valor, date):
        return datetime.combine(valor, datetime.min.time())

    texto = str(valor or "").strip()
    for formato in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(texto, formato)
        except ValueError:
            continue
    return None


def _para_horario(valor):
    """Aceita 'HH:MM' ou 'HH:MM:SS'. A coluna tem texto com tabulação."""
    if isinstance(valor, time):
        return valor
    if isinstance(valor, datetime):
        return valor.time()

    texto = str(valor or "").strip().lstrip("\t").strip()
    for formato in ("%H:%M", "%H:%M:%S", "%Hh%M"):
        try:
            return datetime.strptime(texto, formato).time()
        except ValueError:
            continue
    return None


def blocos_preenchidos(ws, linha):
    return [n for n, base in BLOCOS.items()
            if ws.cell(linha, base + OFFSET_DATA).value is not None]


def bloco_com_data(ws, linha, data):
    """Bloco que já tem essa data, se houver. É o que evita duplicar."""
    if data is None:
        return None
    for numero, base in BLOCOS.items():
        atual = _para_data(ws.cell(linha, base + OFFSET_DATA).value)
        if atual and atual.date() == data.date():
            return numero
    return None


def primeiro_bloco_livre(ws, linha):
    for numero, base in BLOCOS.items():
        if ws.cell(linha, base + OFFSET_DATA).value is None:
            return numero
    return None


def registrar_audiencia(ws, linha, resposta, avisos, permitidos=None):
    """Grava uma audiência nova no primeiro bloco livre da linha.

    Devolve o número do bloco usado, ou None quando não gravou. Se a data
    já estiver em algum bloco, devolve esse bloco sem escrever de novo:
    é isso que impede uma segunda execução de criar audiência duplicada.
    """
    permitidos = permitidos or _padrao_como_indice()

    data = _para_data(resposta.get("data_audiencia"))
    if data is None:
        avisos.append(
            f"nova_audiencia=true mas data_audiencia "
            f"{resposta.get('data_audiencia')!r} não é uma data válida — ignorada"
        )
        return None

    existente = bloco_com_data(ws, linha, data)
    if existente:
        avisos.append(
            f"audiência de {data:%d/%m/%Y} já está na {existente}ª posição — "
            f"nada duplicado"
        )
        return existente

    numero = primeiro_bloco_livre(ws, linha)
    if numero is None:
        avisos.append(
            f"linha {linha}: os {MAX_BLOCOS} blocos de audiência estão ocupados — "
            f"audiência de {data:%d/%m/%Y} precisa ser registrada manualmente"
        )
        return None

    base = BLOCOS[numero]

    celula = ws.cell(linha, base + OFFSET_DATA)
    celula.value = data
    celula.number_format = "DD/MM/YYYY"

    horario = _para_horario(resposta.get("horario_audiencia"))
    if horario:
        celula = ws.cell(linha, base + OFFSET_HORARIO)
        celula.value = horario
        celula.number_format = "HH:MM"

    status = _validar(
        resposta.get("status_audiencia") or "Agendada",
        permitidos["audiencia"], "status_audiencia", avisos,
    ) or "Agendada"
    ws.cell(linha, base + OFFSET_STATUS).value = status

    # A prévia fica em branco de propósito: só é marcada depois que o
    # gestor indica preposto e testemunhas.

    return numero


def localizar_bloco(ws, linha, referencia=None):
    """Escolhe qual bloco de audiência (1 a 6) a resposta deve atualizar.

    Regra: a próxima audiência a partir de hoje; se não houver futura,
    o último bloco preenchido; se nenhum estiver preenchido, o bloco 1.
    """
    referencia = referencia or datetime.now()

    preenchidos = []
    futuros = []

    for numero, base in BLOCOS.items():
        data = ws.cell(linha, base + OFFSET_DATA).value
        if data is None:
            continue
        preenchidos.append(numero)
        if isinstance(data, datetime) and data >= referencia:
            futuros.append((data, numero))

    if futuros:
        return min(futuros)[1]
    if preenchidos:
        return max(preenchidos)
    return 1


# ----------------------------------------------------------------------
# Cadastro de processo novo
# ----------------------------------------------------------------------

def ultima_linha_preenchida(ws):
    linhas = [
        linha
        for linha in range(PRIMEIRA_LINHA, ws.max_row + 1)
        if ws.cell(linha, COL_GCPJ).value is not None
    ]
    return max(linhas) if linhas else PRIMEIRA_LINHA - 1


def _copiar_formatacao(ws, origem, destino):
    """A linha nova precisa parecer com as outras, não com uma célula crua."""
    for coluna in range(1, COL_ATUALIZACAO + 1):
        ws.cell(destino, coluna)._style = copy(ws.cell(origem, coluna)._style)

    altura = ws.row_dimensions[origem].height
    if altura:
        ws.row_dimensions[destino].height = altura


def _estender_validacoes(ws, linha):
    """Leva os dropdowns de status para a linha nova.

    As faixas de validação de audiência e prévia são fragmentadas e podem
    parar antes do fim da base. Sem isso, a linha nova fica sem dropdown.

    Cada validação é reconhecida pelas colunas que já cobre, não pelo texto
    da lista: as três listas compartilham a palavra "Agendada".
    """
    alvos = {
        "processo": [COL_STATUS],
        "audiencia": [base + OFFSET_STATUS for base in BLOCOS.values()],
        "previa": [base + OFFSET_PREVIA for base in BLOCOS.values()],
    }

    for dv in ws.data_validations.dataValidation:
        if not str(dv.formula1 or "").startswith('"'):
            continue

        cobertas = _colunas_da_validacao(dv)
        campo = max(alvos, key=lambda c: len(cobertas & set(alvos[c])))
        if not cobertas & set(alvos[campo]):
            continue

        for coluna in alvos[campo]:
            dv.add(ws.cell(linha, coluna))


def criar_processo(ws, numero, resposta, data_ref=None, permitidos=None):
    """Cadastra um processo que ainda não existe na planilha."""
    data_ref = data_ref or date.today()
    permitidos = permitidos or _padrao_como_indice()

    gcpjs = _gcpjs_da_celula(numero)
    if not gcpjs:
        raise ErroAtualizacao("não há GCPJ para cadastrar")

    if localizar_linhas(ws, numero):
        raise ErroAtualizacao(f"GCPJ {numero} já existe na planilha")

    nome = str(resposta.get("nome_processo") or "").strip()
    if not nome:
        raise ErroAtualizacao("sem nome do reclamante, cadastro não criado")

    origem = ultima_linha_preenchida(ws)
    linha = origem + 1

    _copiar_formatacao(ws, origem, linha)
    _estender_validacoes(ws, linha)

    relatorio = {
        "gcpj": str(numero), "linhas": [linha],
        "alteracoes": [f"linha {linha}: processo cadastrado ({nome})"],
        "avisos": [], "criado": True,
    }

    ws.cell(linha, COL_GCPJ).value = " / ".join(gcpjs)
    ws.cell(linha, COL_NOME).value = nome

    celula = ws.cell(linha, COL_SOLICITACAO)
    celula.value = datetime.combine(data_ref, datetime.min.time())
    celula.number_format = "DD/MM/YYYY"

    historico = _formatar_entrada(resposta.get("novo_historico") or "", data_ref)
    marca = f"- Em {data_ref.strftime('%d/%m/%y')} cadastro criado automaticamente."
    ws.cell(linha, COL_HISTORICO).value = (
        f"{historico}\n{marca}" if historico else marca
    )

    if resposta.get("status_processo"):
        valor = _validar(
            resposta["status_processo"], permitidos["processo"],
            "status_processo", relatorio["avisos"],
        )
        if valor:
            ws.cell(linha, COL_STATUS).value = valor
            relatorio["alteracoes"].append(f"linha {linha}: status = {valor}")

    # O e-mail que abre um processo costuma já trazer a data da audiência,
    # no próprio assunto. Sem isto ela só entraria na execução seguinte —
    # e se o e-mail já tivesse sido marcado como lido, nunca.
    if resposta.get("nova_audiencia"):
        bloco = registrar_audiencia(
            ws, linha, resposta, relatorio["avisos"], permitidos
        )
        if bloco:
            data = _para_data(resposta.get("data_audiencia"))
            relatorio["alteracoes"].append(
                f"linha {linha}: {bloco}ª audiência registrada ({data:%d/%m/%Y})"
            )

    celula = ws.cell(linha, COL_ATUALIZACAO)
    celula.value = datetime.combine(data_ref, datetime.min.time())
    celula.number_format = "DD/MM/YYYY"

    return relatorio


# ----------------------------------------------------------------------
# Escrita
# ----------------------------------------------------------------------

def _formatar_entrada(texto, data_ref):
    """Deixa a entrada no padrão da planilha: '- Em DD/MM/AA ...'."""
    texto = re.sub(r"\s*\n\s*", " ", str(texto).strip())
    texto = texto.lstrip("-").strip()
    if not texto:
        return ""
    if not re.match(r"Em \d{2}/\d{2}/\d{2,4}", texto, re.IGNORECASE):
        texto = f"Em {data_ref.strftime('%d/%m/%y')} {texto}"
    return f"- {texto}"


def _ja_registrado(historico, entrada):
    """Evita duplicar a mesma entrada se o script rodar duas vezes."""
    normaliza = lambda t: re.sub(r"\W+", "", str(t)).lower()
    return normaliza(entrada) in normaliza(historico or "")


def _padrao_como_indice():
    return {
        chave: {_normalizar(v): v for v in valores}
        for chave, valores in STATUS_PADRAO.items()
    }


def _normalizar(texto):
    """Compara status ignorando acento, caixa e espaço.

    Resolve, por exemplo, 'Aguardandoretorno do escritório' (como está
    digitado na aba Lista de Status) contra 'Aguardando retorno do
    escritório' (como está gravado nos dados e na validação).
    """
    texto = unicodedata.normalize("NFKD", str(texto or "").strip().lower())
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"[^a-z0-9]", "", texto)


def _colunas_da_validacao(dv):
    """Colunas (índices) que a validação cobre, a partir do seu sqref."""
    colunas = set()
    for intervalo in dv.sqref.ranges:
        colunas.update(range(intervalo.min_col, intervalo.max_col + 1))
    return colunas


def _validacoes_por_campo(ws):
    """Classifica cada validação de lista pela coluna que ela cobre.

    Classificar pelo texto da fórmula não funciona: a lista do processo
    contém "Prévia Agendada" e a da prévia passou a conter "Agendada",
    então o mesmo marcador casa com três listas diferentes. A coluna é
    inequívoca.
    """
    alvos = {
        "processo": {COL_STATUS},
        "audiencia": {base + OFFSET_STATUS for base in BLOCOS.values()},
        "previa": {base + OFFSET_PREVIA for base in BLOCOS.values()},
    }

    encontradas = {}

    for dv in ws.data_validations.dataValidation:
        formula = str(dv.formula1 or "")
        if not formula.startswith('"'):
            continue  # validação que aponta para outra aba, não para lista

        colunas = _colunas_da_validacao(dv)
        campo = max(alvos, key=lambda c: len(colunas & alvos[c]))
        if not colunas & alvos[campo]:
            continue

        valores = [v.strip() for v in formula.strip('"').split(",") if v.strip()]
        encontradas.setdefault(campo, []).extend(valores)

    return encontradas


def _valores_da_aba(wb, coluna):
    """Lê uma coluna da aba 'Lista de Status' até a primeira linha vazia.

    Parar no primeiro vazio é o que impede anotações soltas mais abaixo
    (ex.: 'DE: Rafaela (DEJUR)') de virarem status válidos.
    """
    if ABA_STATUS not in wb.sheetnames:
        return []

    aba = wb[ABA_STATUS]
    valores = []
    comecou = False

    for linha in range(1, aba.max_row + 1):
        valor = aba.cell(linha, coluna).value
        if valor is None or not str(valor).strip():
            if comecou:
                break
            continue
        comecou = True
        valores.append(str(valor).strip())

    return valores


def carregar_status_permitidos(wb):
    """Monta {normalizado: grafia oficial} para cada campo de status.

    A validação de lista da própria célula é a fonte da verdade, porque é
    ela que o Excel cobra de quem edita à mão. A aba 'Lista de Status' só
    serve de reserva: ela está desatualizada (não traz 'Audiência
    Realizada', usada em 74 linhas) e tem erro de digitação
    ('Aguardandoretorno do escritório').
    """
    ws = wb[ABA]
    por_campo = _validacoes_por_campo(ws)

    ignorar = {_normalizar(v) for v in VAZIOS | {"Status", "Prévia", "Audiência"}}
    permitidos = {}

    for chave, coluna_aba in COLUNAS_LISTA_STATUS.items():
        valores = por_campo.get(chave, [])
        if not valores:
            valores = _valores_da_aba(wb, coluna_aba)
        if not valores:
            valores = sorted(STATUS_PADRAO[chave])

        indice = {}
        for valor in valores:
            chave_norm = _normalizar(valor)
            if chave_norm and chave_norm not in ignorar:
                indice.setdefault(chave_norm, valor)

        permitidos[chave] = indice

    return permitidos


def _validar(valor, permitidos, campo, avisos):
    valor = str(valor).strip()

    if _normalizar(valor) in {_normalizar(v) for v in VAZIOS}:
        return None  # o agente disse "sem valor", não é erro

    indice = permitidos if isinstance(permitidos, dict) else {
        _normalizar(p): p for p in permitidos
    }

    escolhido = indice.get(_normalizar(valor))
    if escolhido:
        return escolhido

    # 'Cancelado' x 'Cancelada': mesma ideia, gênero diferente.
    sinonimo = SINONIMOS.get(_normalizar(valor))
    if sinonimo and indice.get(sinonimo):
        escolhido = indice[sinonimo]
        avisos.append(f"{campo}: '{valor}' ajustado para '{escolhido}'")
        return escolhido

    aceitos = ", ".join(sorted(indice.values()))
    avisos.append(
        f"{campo}: '{valor}' não é aceito pela planilha — ignorado. "
        f"Aceitos: {aceitos}"
    )
    return None


def aplicar_resposta(ws, numero, resposta, data_ref=None, bloco=None, permitidos=None):
    """Aplica uma resposta JSON na linha do GCPJ. Devolve um relatório."""
    data_ref = data_ref or date.today()
    permitidos = permitidos or _padrao_como_indice()

    linhas = localizar_linhas(ws, numero)
    if not linhas:
        raise ErroAtualizacao(f"GCPJ {numero} não encontrado na planilha")

    relatorio = {
        "gcpj": str(numero),
        "linhas": linhas,
        "alteracoes": [],
        "avisos": [],
    }

    if len(linhas) > 1:
        relatorio["avisos"].append(
            f"GCPJ em {len(linhas)} linhas ({linhas}) — todas foram atualizadas"
        )

    for linha in linhas:
        alvo = bloco or localizar_bloco(
            ws, linha, datetime.combine(data_ref, datetime.min.time())
        )
        mudou = False

        # Audiência nova entra antes de tudo: se entrar, é ela que passa a
        # ser o alvo dos status de audiência e prévia deste e-mail.
        if resposta.get("nova_audiencia"):
            antes = blocos_preenchidos(ws, linha)
            novo_bloco = registrar_audiencia(
                ws, linha, resposta, relatorio["avisos"], permitidos
            )
            if novo_bloco:
                alvo = novo_bloco
                if novo_bloco not in antes:
                    data = _para_data(resposta.get("data_audiencia"))
                    relatorio["alteracoes"].append(
                        f"linha {linha}: {novo_bloco}ª audiência registrada "
                        f"({data:%d/%m/%Y})"
                    )
                    mudou = True

        base = BLOCOS[alvo]

        # Histórico (acrescenta ao final, que é a ordem cronológica da planilha)
        if resposta.get("atualizar_historico") and resposta.get("novo_historico"):
            entrada = _formatar_entrada(resposta["novo_historico"], data_ref)
            atual = ws.cell(linha, COL_HISTORICO).value

            if _ja_registrado(atual, entrada):
                relatorio["avisos"].append(
                    f"linha {linha}: histórico já continha essa entrada — não duplicado"
                )
            elif entrada:
                ws.cell(linha, COL_HISTORICO).value = (
                    f"{str(atual).strip()}\n{entrada}" if atual else entrada
                )
                relatorio["alteracoes"].append(f"linha {linha}: histórico")
                mudou = True

        # Status do processo (AP)
        if resposta.get("alterar_status_processo") and resposta.get("status_processo"):
            valor = _validar(
                resposta["status_processo"], permitidos["processo"],
                "status_processo", relatorio["avisos"],
            )
            if valor:
                ws.cell(linha, COL_STATUS).value = valor
                relatorio["alteracoes"].append(f"linha {linha}: status = {valor}")
                mudou = True

        # Status da audiência (coluna Status do bloco)
        if (not resposta.get("nova_audiencia")
                and resposta.get("alterar_status_audiencia")
                and resposta.get("status_audiencia")):
            valor = _validar(
                resposta["status_audiencia"], permitidos["audiencia"],
                "status_audiencia", relatorio["avisos"],
            )
            if valor:
                ws.cell(linha, base + OFFSET_STATUS).value = valor
                relatorio["alteracoes"].append(
                    f"linha {linha}: {alvo}ª audiência = {valor}"
                )
                mudou = True

        # Status da prévia (coluna Prévia do bloco)
        if resposta.get("alterar_status_previa") and resposta.get("status_previa"):
            valor = _validar(
                resposta["status_previa"], permitidos["previa"],
                "status_previa", relatorio["avisos"],
            )
            if valor:
                ws.cell(linha, base + OFFSET_PREVIA).value = valor
                relatorio["alteracoes"].append(
                    f"linha {linha}: prévia da {alvo}ª audiência = {valor}"
                )
                mudou = True

        # Data da última atualização (AQ) só muda se algo mudou
        if mudou:
            celula = ws.cell(linha, COL_ATUALIZACAO)
            celula.value = datetime.combine(data_ref, datetime.min.time())
            celula.number_format = "DD/MM/YYYY"

    return relatorio


def verificar_gravavel(caminho):
    """Falha cedo se alguém estiver com a planilha aberta no Excel."""
    caminho = Path(caminho)
    if not caminho.exists():
        raise ErroAtualizacao(f"planilha não encontrada: {caminho}")
    if caminho.with_name(f"~${caminho.name}").exists():
        raise ErroAtualizacao(f"planilha aberta no Excel por alguém: {caminho}")
    try:
        with open(caminho, "r+b"):
            pass
    except OSError as erro:
        raise ErroAtualizacao(f"planilha bloqueada: {erro}") from erro


def fazer_backup(caminho, pasta=None):
    caminho = Path(caminho)
    pasta = Path(pasta) if pasta else caminho.parent
    pasta.mkdir(parents=True, exist_ok=True)

    destino = pasta / f"{caminho.stem}_{datetime.now():%Y%m%d_%H%M%S}{caminho.suffix}"
    shutil.copy2(caminho, destino)
    return destino


def abrir_planilha(caminho):
    wb = openpyxl.load_workbook(caminho)
    return wb, wb[ABA]


TENTATIVAS_GRAVACAO = 3
ESPERA_ENTRE_TENTATIVAS = 4  # segundos


def salvar_planilha(wb, caminho):
    """Grava num arquivo temporário e só então substitui o original.

    Se o save falhar no meio, o arquivo bom continua intacto — sem isso,
    uma falha de gravação deixa a planilha truncada e ilegível. O
    temporário fica na mesma pasta de propósito: a troca só é atômica
    dentro do mesmo volume.

    Numa pasta de rede a gravação falha por dois motivos corriqueiros:
    alguém abriu a planilha no Excel no meio da execução, ou o
    compartilhamento oscilou. Os dois são tentados de novo.
    """
    caminho = Path(caminho)
    temporario = caminho.with_name(f"~tmp_{caminho.name}")
    ultimo_erro = None

    for tentativa in range(1, TENTATIVAS_GRAVACAO + 1):
        try:
            wb.save(temporario)
            os.replace(temporario, caminho)
            return

        except PermissionError as erro:
            ultimo_erro = erro
            motivo = ("alguém abriu a planilha no Excel"
                      if caminho.with_name(f"~${caminho.name}").exists()
                      else "sem permissão de escrita")

        except OSError as erro:
            ultimo_erro = erro
            motivo = "falha de acesso à pasta de rede"

        finally:
            if temporario.exists():
                temporario.unlink(missing_ok=True)

        if tentativa < TENTATIVAS_GRAVACAO:
            print(f"   gravação falhou ({motivo}), tentando de novo em "
                  f"{ESPERA_ENTRE_TENTATIVAS}s "
                  f"[{tentativa}/{TENTATIVAS_GRAVACAO}]", flush=True)
            sleep(ESPERA_ENTRE_TENTATIVAS)

    raise ErroAtualizacao(
        f"não foi possível gravar a planilha após {TENTATIVAS_GRAVACAO} "
        f"tentativas ({motivo}): {ultimo_erro}"
    )


def aplicar_respostas(caminho_excel, respostas, data_ref=None, backup=True):
    """Aplica várias respostas de uma vez: abre e salva a planilha uma só vez.

    respostas: dict {gcpj: resposta_json} ou lista de (gcpj, resposta_json).
    """
    caminho = Path(caminho_excel)

    if isinstance(respostas, dict):
        itens = list(respostas.items())
    else:
        itens = list(respostas)

    if backup:
        destino = caminho.with_name(
            f"{caminho.stem}_backup_{datetime.now():%Y%m%d_%H%M%S}{caminho.suffix}"
        )
        shutil.copy2(caminho, destino)

    wb = openpyxl.load_workbook(caminho)
    ws = wb[ABA]

    relatorios = []
    houve_alteracao = False

    for numero, resposta in itens:
        try:
            relatorio = aplicar_resposta(ws, numero, resposta, data_ref=data_ref)
        except ErroAtualizacao as erro:
            relatorios.append({
                "gcpj": str(numero), "linhas": [], "alteracoes": [],
                "avisos": [str(erro)],
            })
            continue

        relatorios.append(relatorio)
        houve_alteracao = houve_alteracao or bool(relatorio["alteracoes"])

    if houve_alteracao:
        wb.save(caminho)

    wb.close()
    return relatorios


def carregar_respostas(pasta="."):
    """Lê os arquivos resposta_<GCPJ>.json de uma pasta."""
    respostas = {}
    for arquivo in sorted(Path(pasta).glob("resposta_*.json")):
        numero = arquivo.stem.replace("resposta_", "")
        with open(arquivo, encoding="utf-8") as f:
            conteudo = json.load(f)
        if conteudo:
            respostas[numero] = conteudo
    return respostas


if __name__ == "__main__":
    ARQUIVO_EXCEL = r"C:\Automacao\Audiencia\AudiênciasTrabalhistas.xlsx"
    PASTA_RESPOSTAS = r"C:\Automacao\Audiencia"

    respostas = carregar_respostas(PASTA_RESPOSTAS)
    relatorios = aplicar_respostas(ARQUIVO_EXCEL, respostas)

    for relatorio in relatorios:
        print(f"\nGCPJ {relatorio['gcpj']}")
        for alteracao in relatorio["alteracoes"] or ["nenhuma alteração"]:
            print(f"  ok  {alteracao}")
        for aviso in relatorio["avisos"]:
            print(f"  !   {aviso}")
