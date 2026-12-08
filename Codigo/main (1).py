"""Orquestra a automação de audiências trabalhistas.

Ordem por processo, do mais reversível para o menos:

    1. consulta o agente
    2. grava a planilha
    3. arquiva os e-mails como .msg
    4. marca os e-mails como lidos

Se qualquer passo falhar, os seguintes não rodam e os e-mails continuam
não lidos, então a próxima execução tenta de novo. Uma falha num processo
não derruba os outros.
"""

import faulthandler
import json
import sys
import traceback
from datetime import datetime

import config
from arquiva_emails import arquivar_email, mapear_nomes
from atualiza_excel import (
    ErroAtualizacao,
    abrir_planilha,
    aplicar_resposta,
    carregar_status_permitidos,
    criar_processo,
    fazer_backup,
    salvar_planilha,
    verificar_gravavel,
)
from audiencias import carregar
from copilot import consultar, iniciar_driver
from extracao import extrair_emails, marcar_como_lido, obter_namespace
from prepara_contexto import preparar_contextos


_arquivo_log = None


def preparar_console():
    """Evita que um acento derrube o print no console do Windows."""
    for fluxo in (sys.stdout, sys.stderr):
        try:
            fluxo.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


def abrir_log():
    global _arquivo_log
    config.criar_pastas()
    caminho = config.PASTA_LOGS / f"execucao_{datetime.now():%Y%m%d_%H%M%S}.log"
    _arquivo_log = open(caminho, "w", encoding="utf-8")
    return caminho


def log(mensagem, nivel="INFO"):
    linha = f"{datetime.now():%H:%M:%S} [{nivel}] {mensagem}"
    try:
        print(linha, flush=True)
    except Exception:  # console sem suporte ao caractere
        print(linha.encode("ascii", "replace").decode("ascii"), flush=True)
    if _arquivo_log:
        _arquivo_log.write(linha + "\n")
        _arquivo_log.flush()


def log_detalhe(texto):
    if _arquivo_log:
        _arquivo_log.write(texto + "\n")
        _arquivo_log.flush()


def salvar_resposta(chave, resposta):
    caminho = config.PASTA_RESPOSTAS / f"resposta_{chave}.json"
    caminho.write_text(
        json.dumps(resposta, ensure_ascii=False, indent=4), encoding="utf-8"
    )
    return caminho


def processar(item, driver, namespace, mapa_nomes, permitidos):
    """Roda os quatro passos de um processo. Devolve o resumo do que houve."""
    resumo = {
        "chave": item["chave"], "etapa": None, "alteracoes": [],
        "avisos": [], "criado": False, "pendencias": [],
        "aguardando_leitura": 0,
    }

    # 1. Agente ------------------------------------------------------
    resumo["etapa"] = "agente"
    resposta = consultar(driver, item["arquivo"])
    salvar_resposta(item["chave"], resposta)
    log(f"   agente respondeu: {resposta.get('resumo', '')[:100]}")

    # 2. Planilha ----------------------------------------------------
    resumo["etapa"] = "planilha"

    # A planilha é aberta e fechada a cada processo: o openpyxl não aceita
    # salvar o mesmo workbook duas vezes (a segunda gravação corrompe o
    # arquivo), e assim cada processo é gravado de forma independente.
    wb, ws = abrir_planilha(config.ARQUIVO_EXCEL)
    try:
        relatorio = _atualizar_planilha(ws, item, resposta, permitidos)

        if relatorio["alteracoes"]:
            salvar_planilha(wb, config.ARQUIVO_EXCEL)
    finally:
        wb.close()

    resumo["alteracoes"] = relatorio["alteracoes"]
    resumo["avisos"] += relatorio["avisos"]
    resumo["criado"] = relatorio.get("criado", False)

    # O mapa de nomes foi montado antes do cadastro: sem isso o e-mail do
    # processo novo seria arquivado em "_GCPJ nao localizado".
    if resumo["criado"]:
        nome = str(resposta.get("nome_processo") or "").strip()
        for numero in item["gcpjs"]:
            mapa_nomes.setdefault(numero, nome)

    for alteracao in relatorio["alteracoes"] or ["nada a alterar"]:
        log(f"   planilha: {alteracao}")
    for aviso in relatorio["avisos"]:
        log(f"   {aviso}", "AVISO")

    _registrar_listas(resposta, resumo)

    # 3. Arquivo dos e-mails -----------------------------------------
    resumo["etapa"] = "arquivo"
    if config.ARQUIVAR_EMAILS:
        for email in item["emails"]:
            relatorio_arquivo = arquivar_email(
                namespace, email, mapa_nomes, config.PASTA_ARQUIVO_EMAILS
            )
            if relatorio_arquivo["erros"]:
                raise RuntimeError("; ".join(relatorio_arquivo["erros"]))
            for caminho in relatorio_arquivo["salvos"]:
                log(f"   arquivado: {caminho}")
            for caminho in relatorio_arquivo["ja_existiam"]:
                log(f"   já arquivado antes: {caminho}")

    # 4. Marcar como lido --------------------------------------------
    resumo["etapa"] = "marcar_lido"
    if config.MARCAR_COMO_LIDO:
        for email in item["emails"]:
            marcar_como_lido(namespace, email["entry_id"])
        log(f"   {len(item['emails'])} e-mail(s) marcado(s) como lido(s)")
    else:
        resumo["aguardando_leitura"] = len(item["emails"])
        log(f"   {len(item['emails'])} e-mail(s) continuam não lidos "
            f"(marcação manual)")

    resumo["etapa"] = "concluido"
    return resumo


def _atualizar_planilha(ws, item, resposta, permitidos):
    if item["encontrado"]:
        return aplicar_resposta(ws, item["gcpj"], resposta, permitidos=permitidos)

    if resposta.get("novo_processo"):
        log("   GCPJ não cadastrado: o agente indicou processo novo")
        relatorio = criar_processo(ws, item["gcpj"], resposta, permitidos=permitidos)
        relatorio["criado"] = True
        return relatorio

    return {"alteracoes": [], "avisos": [
        "GCPJ não cadastrado e sem dados suficientes para abrir cadastro "
        "— precisa de tratamento manual"
    ]}


def _registrar_listas(resposta, resumo):
    """testemunhas, prepostos e pendências não têm coluna na planilha."""
    for campo in ("testemunhas", "prepostos", "pendencias"):
        valores = [
            str(v).strip() for v in (resposta.get(campo) or []) if str(v).strip()
        ]
        if valores:
            log(f"   {campo}: {', '.join(valores)}")
            if campo == "pendencias":
                resumo["pendencias"] = valores


def executar():
    config.criar_pastas()

    log("=" * 60)
    log("Início da execução")
    log(f"Planilha: {config.ARQUIVO_EXCEL}")
    log("Arquivamento de e-mails: "
        + ("ligado" if config.ARQUIVAR_EMAILS else "desligado"))

    verificar_gravavel(config.ARQUIVO_EXCEL)
    backup = fazer_backup(config.ARQUIVO_EXCEL, config.PASTA_BACKUPS)
    log(f"Backup: {backup.name}")

    namespace = obter_namespace()

    emails = extrair_emails(namespace)
    log(f"{len(emails)} e-mail(s) não lido(s)")

    sem_gcpj = [e for e in emails if not e["gcpjs"]]
    for email in sem_gcpj:
        log(f"sem GCPJ no assunto, ignorado: {email['assunto'][:70]}", "AVISO")

    if not emails or len(sem_gcpj) == len(emails):
        log("Nada a processar")
        return 0

    log("Lendo a planilha...")
    df = carregar(config.ARQUIVO_EXCEL)
    log(f"   {len(df)} processo(s) na planilha")

    # O mapa de nomes só serve para montar as pastas do arquivamento.
    mapa_nomes = mapear_nomes(df) if config.ARQUIVAR_EMAILS else {}

    log("Montando contextos...")
    contextos = preparar_contextos(emails, df)
    log(f"{len(contextos)} processo(s) a tratar")

    if not contextos:
        log("Nenhum contexto gerado, nada a fazer")
        return 0

    wb, _ = abrir_planilha(config.ARQUIVO_EXCEL)
    permitidos = carregar_status_permitidos(wb)
    wb.close()

    driver = iniciar_driver()

    sucessos, falhas = [], []

    try:
        for indice, item in enumerate(contextos, start=1):
            log(f"[{indice}/{len(contextos)}] GCPJ {item['gcpj']}")
            try:
                sucessos.append(processar(
                    item, driver, namespace, mapa_nomes, permitidos
                ))
            except Exception as erro:
                falhas.append({"chave": item["chave"], "erro": str(erro)})
                log(f"   FALHOU: {erro}", "ERRO")
                log_detalhe(traceback.format_exc())
    finally:
        driver.quit()

    log("-" * 60)

    criados = [s for s in sucessos if s["criado"]]
    if criados:
        log(f"Processos cadastrados como novos: {len(criados)}")
        for item in criados:
            log(f"  {item['chave']}: {item['alteracoes'][0]}")

    com_pendencia = [s for s in sucessos if s["pendencias"]]
    if com_pendencia:
        log(f"Pendências para a equipe tratar: {len(com_pendencia)} processo(s)")
        for item in com_pendencia:
            for pendencia in item["pendencias"]:
                log(f"  {item['chave']}: {pendencia}")

    manuais = [s for s in sucessos
               if any("tratamento manual" in a for a in s["avisos"])]
    if manuais:
        log(f"Sem cadastro e sem dados para abrir: {len(manuais)} processo(s)", "AVISO")
        for item in manuais:
            log(f"  {item['chave']}", "AVISO")

    log(f"Concluídos: {len(sucessos)} | Falhas: {len(falhas)}")
    for falha in falhas:
        log(f"  {falha['chave']}: {falha['erro']}", "ERRO")

    if config.MARCAR_COMO_LIDO:
        log("Os e-mails dos processos que falharam continuam não lidos")
    else:
        total = sum(s["aguardando_leitura"] for s in sucessos)
        log("")
        log(f"ATENÇÃO: os {total} e-mail(s) processados continuam NÃO LIDOS.", "AVISO")
        log("Confira o que foi gravado e marque-os como lidos no Outlook.", "AVISO")
        nao_duplica = ("o histórico e os arquivos .msg não duplicam"
                       if config.ARQUIVAR_EMAILS else "o histórico não duplica")
        log(f"Enquanto não forem marcados, a próxima execução vai processá-los "
            f"de novo: {nao_duplica}, mas o agente é consultado outra vez e a "
            f"data da última atualização é reescrita.", "AVISO")

    return 1 if falhas else 0


if __name__ == "__main__":
    preparar_console()
    caminho_log = abrir_log()

    # Se o Python morrer no nível nativo, ainda sai um traceback.
    faulthandler.enable(file=sys.stderr)

    try:
        codigo = executar()

    except ErroAtualizacao as erro:
        log(f"Interrompido: {erro}", "ERRO")
        codigo = 2

    except KeyboardInterrupt:
        log("Interrompido pelo usuário (Ctrl+C)", "ERRO")
        codigo = 130

    except BaseException as erro:  # nada pode sair daqui em silêncio
        detalhe = traceback.format_exc()
        log(f"Erro inesperado: {type(erro).__name__}: {erro}", "ERRO")
        log_detalhe(detalhe)
        print(detalhe, file=sys.stderr, flush=True)
        codigo = 3

    finally:
        log(f"Log completo em: {caminho_log}")
        if _arquivo_log:
            _arquivo_log.close()

    sys.exit(codigo)
