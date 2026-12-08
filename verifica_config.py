"""Confere se o config.py tem tudo que o código atual usa.

Rode na mesma pasta do projeto, com a planilha fechada:

    python verifica_config.py
"""

import sys
from pathlib import Path

# Constante -> linha sugerida quando estiver faltando.
ESPERADAS = {
    "BASE": 'BASE = Path(r"C:\\Automacao\\Audiencias_Automatizadas_Final_GCPJ")',
    "ARQUIVO_EXCEL": 'ARQUIVO_EXCEL = BASE / "AudiênciasTrabalhistas.xlsx"',
    "PASTA_CONTEXTOS": 'PASTA_CONTEXTOS = BASE / "Contextos"',
    "PASTA_RESPOSTAS": 'PASTA_RESPOSTAS = BASE / "Respostas"',
    "PASTA_BACKUPS": 'PASTA_BACKUPS = BASE / "Backups"',
    "PASTA_LOGS": 'PASTA_LOGS = BASE / "Logs"',
    "PASTA_ARQUIVO_EMAILS":
        'PASTA_ARQUIVO_EMAILS = BASE / "Historico de emails por funcionario"',
    "CAIXA_POSTAL": 'CAIXA_POSTAL = "IPC - ESTRATÉGIA E PERFORMANCE"',
    "CAMINHO_PASTA_EMAIL":
        'CAMINHO_PASTA_EMAIL = ["Caixa de entrada", "Arquivar", "_Audiências"]',
    "MARCAR_COMO_LIDO": "MARCAR_COMO_LIDO = False",
    "ARQUIVAR_EMAILS": "ARQUIVAR_EMAILS = True",
    "PERFIL_CHROME": 'PERFIL_CHROME = r"C:\\ChromeAutomacao"',
    "URL_AGENTE": "URL_AGENTE = (...)   # copie do config antigo",
    "TENTATIVAS_POR_GCPJ": "TENTATIVAS_POR_GCPJ = 2",
}

# Esta tem valor de reserva no código: só muda algo se você quiser outro
# limite de caminho.
OPCIONAIS = {"LIMITE_CAMINHO": "LIMITE_CAMINHO = 250"}

MODULOS = ["gcpj", "config", "extracao", "audiencias", "prepara_contexto",
           "captura_resposta", "atualiza_excel", "arquiva_emails", "main"]


def main():
    print(f"Pasta: {Path.cwd()}\n")

    print("--- arquivos do projeto ---")
    faltando_arquivo = []
    for nome in MODULOS:
        existe = Path(f"{nome}.py").exists()
        print(f"  {'ok ' if existe else 'FALTA'} {nome}.py")
        if not existe:
            faltando_arquivo.append(nome)

    if "config" in faltando_arquivo:
        sys.exit("\nconfig.py não está nesta pasta.")

    import config

    print("\n--- constantes do config.py ---")
    faltando = []
    for nome, sugestao in ESPERADAS.items():
        if hasattr(config, nome):
            valor = getattr(config, nome)
            print(f"  ok    {nome} = {str(valor)[:60]}")
        else:
            print(f"  FALTA {nome}")
            faltando.append((nome, sugestao))

    for nome, sugestao in OPCIONAIS.items():
        if hasattr(config, nome):
            print(f"  ok    {nome} = {getattr(config, nome)}")
        else:
            print(f"  --    {nome} ausente (opcional, o código usa 250)")

    if not hasattr(config, "criar_pastas"):
        print("  FALTA criar_pastas()")

    print()
    if faltando:
        print("Acrescente ao config.py:\n")
        for nome, sugestao in faltando:
            print(f"    {sugestao}")
        print("\nConfira os valores antes de salvar: os caminhos e a caixa "
              "postal\nprecisam ser os seus, não os do exemplo.")
    else:
        print("O config.py tem tudo que o código usa.")

    if faltando_arquivo:
        print(f"\nAinda faltam arquivos: "
              f"{', '.join(n + '.py' for n in faltando_arquivo)}")


if __name__ == "__main__":
    main()
