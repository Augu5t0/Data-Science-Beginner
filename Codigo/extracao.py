"""Lê os e-mails não lidos da pasta _Audiências do Outlook."""

import re

import config
import gcpj

# Cortes de histórico. Ancorados no início da linha e exigindo o que vem
# depois, para não truncar um parágrafo que comece com "Em 23/09 o DEJUR...".
MARCADORES_HISTORICO = [
    re.compile(r"^\s*De:\s", re.MULTILINE),
    re.compile(r"^\s*-+\s*Mensagem original\s*-+", re.MULTILINE | re.IGNORECASE),
    re.compile(r"^\s*Enviada?\s+em:\s", re.MULTILINE | re.IGNORECASE),
    re.compile(r"^\s*Em\s.{0,120}escreveu:\s*$", re.MULTILINE | re.IGNORECASE),
    re.compile(r"^\s*_{10,}\s*$", re.MULTILINE),
]

MARCADORES_ASSINATURA = [
    re.compile(r"^\s*Atenciosamente,", re.MULTILINE | re.IGNORECASE),
    re.compile(r"^\s*At\.?te,", re.MULTILINE | re.IGNORECASE),
    re.compile(r"^\s*\u00c0\s+disposi\u00e7\u00e3o", re.MULTILINE | re.IGNORECASE),
    re.compile(r"^\s*Abra\u00e7os?,", re.MULTILINE | re.IGNORECASE),
]

# Os formatos de GCPJ e como compará-los vivem em gcpj.py.


def limpar_email(texto):
    """Mantém apenas a mensagem mais recente e remove a assinatura."""
    texto = str(texto or "")

    corte = len(texto)
    for padrao in MARCADORES_HISTORICO:
        achado = padrao.search(texto)
        if achado:
            corte = min(corte, achado.start())
    texto = texto[:corte]

    for padrao in MARCADORES_ASSINATURA:
        achado = padrao.search(texto)
        if achado:
            texto = texto[: achado.start()]
            break

    return re.sub(r"\n\s*\n+", "\n\n", texto).strip()


def extrair_gcpjs(assunto):
    """Devolve a lista de GCPJs do assunto. Pode ter mais de um."""
    return gcpj.extrair_do_assunto(assunto)


# ----------------------------------------------------------------------
# Outlook
# ----------------------------------------------------------------------

def obter_namespace():
    import win32com.client

    return win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")


def obter_pasta(namespace):
    pasta = namespace.Folders[config.CAIXA_POSTAL]
    for nome in config.CAMINHO_PASTA_EMAIL:
        pasta = pasta.Folders[nome]
    return pasta


def extrair_emails(namespace=None):
    namespace = namespace or obter_namespace()

    itens = obter_pasta(namespace).Items
    itens.Sort("[ReceivedTime]", True)
    itens = itens.Restrict("[Unread] = True")  # filtra no Outlook, não em Python

    emails = []

    for item in itens:
        try:
            if getattr(item, "Class", 43) != 43:  # 43 = MailItem
                continue

            assunto = item.Subject or ""
            corpo = limpar_email(item.Body)
            gcpjs = extrair_gcpjs(assunto)

            emails.append({
                "entry_id": item.EntryID,
                "gcpjs": gcpjs,
                "gcpj": " / ".join(gcpjs),
                "assunto": assunto,
                "recebido": str(item.ReceivedTime),
                "email_externo": "Mensagem vinda de um remetente EXTERNO" in corpo,
                "texto": corpo,
            })

        except Exception as erro:
            print(f"Erro ao ler e-mail: {erro}")

    return emails


def marcar_como_lido(namespace, entry_id):
    """Chamar só depois que a planilha foi salva e o .msg arquivado."""
    item = namespace.GetItemFromID(entry_id)
    item.UnRead = False
    item.Save()


if __name__ == "__main__":
    import json

    print(json.dumps(extrair_emails(), ensure_ascii=False, indent=4))
