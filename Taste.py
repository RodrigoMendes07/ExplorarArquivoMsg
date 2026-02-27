"""
Script para extrair informações de arquivos .msg de uma pasta.
Suporta dois formatos:
  - OLE2/MSG real (Outlook)      → usa a lib extract-msg
  - EML disfarçado de .msg       → usa email (biblioteca nativa do Python)

Dependência opcional: pip install extract-msg  (só para MSGs reais do Outlook)

Uso: python extrair_msg.py
     (altere a variável PASTA_MSG abaixo com o caminho da sua pasta)
"""

import os
import csv
import email
from email import policy


# =============================================
# CONFIGURE O CAMINHO DA PASTA AQUI
PASTA_MSG = r"C:\Teste"
# =============================================


def detectar_formato(caminho):
    """Detecta se o arquivo é OLE2 (MSG real) ou EML disfarçado."""
    with open(caminho, "rb") as f:
        header = f.read(8)
    if header[:8] == bytes.fromhex("d0cf11e0a1b11ae1"):
        return "ole2"
    return "eml"


def extrair_ole2(caminho):
    """Extrai informações de um MSG real do Outlook usando extract-msg."""
    import extract_msg
    with extract_msg.Message(caminho) as msg:
        return {
            "nome_arquivo": os.path.basename(caminho),
            "data_envio":   str(msg.date) if msg.date else "Não disponível",
            "assunto":      msg.subject or "Sem assunto",
            "remetente":    msg.sender or "Remetente desconhecido",
            "destinatario": msg.contacts or "Destinatario desconhecido",
            "formato":      "MSG (Outlook)",
        }


def extrair_eml(caminho):
    """Extrai informações de um EML (mesmo que salvo com extensão .msg)."""
    with open(caminho, "rb") as f:
        msg = email.message_from_binary_file(f, policy=policy.default)

    remetente = msg.get("From", "Remetente desconhecido")
    destinatario = msg.get("To","Destinatario desconhecido")
    assunto   = msg.get("Subject", "Sem assunto")
    data      = msg.get("Date", "Não disponível")

    return {
        "nome_arquivo": os.path.basename(caminho),
        "data_envio":   data,
        "assunto":      assunto,
        "remetente":    remetente,
        "destinatario": destinatario,
        "formato":      "EML (texto puro)",
    }


def extrair_info(caminho):
    """Detecta o formato e extrai as informações corretamente."""
    fmt = detectar_formato(caminho)
    if fmt == "ole2":
        return extrair_ole2(caminho)
    else:
        return extrair_eml(caminho)


def processar_pasta(pasta):
    """Percorre a pasta e processa todos os arquivos .msg encontrados."""
    arquivos = [
        os.path.join(pasta, f)
        for f in os.listdir(pasta)
        if f.lower().endswith('.msg')
    ]

    if not arquivos:
        print(f"Nenhum arquivo .msg encontrado em: {pasta}")
        return []

    print(f"{len(arquivos)} arquivo(s) .msg encontrado(s) em: {pasta}\n")

    resultados = []
    for caminho in arquivos:
        try:
            info = extrair_info(caminho)
            resultados.append(info)
            print(f"✔ {info['nome_arquivo']} [{info['formato']}]")
            print(f"   Data     : {info['data_envio']}")
            print(f"   Assunto  : {info['assunto']}")
            print(f"   Remetente: {info['remetente']}")
            print(f"   Destinatario: {info['destinatario']}")
            print()
        except Exception as e:
            print(f"✘ Erro ao processar '{os.path.basename(caminho)}': {e}\n")

    return resultados


def salvar_csv(resultados, pasta):
    """Salva os resultados em um arquivo CSV dentro da mesma pasta."""
    if not resultados:
        return

    caminho_csv = os.path.join(pasta, "resultado_emails.csv")
    campos = ["nome_arquivo","formato","data_envio","assunto","remetente","destinatario"]

    with open(caminho_csv, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=campos)
        writer.writeheader()
        writer.writerows(resultados)

    print(f"Resultados salvos em: {caminho_csv}")


def main():
    if not os.path.isdir(PASTA_MSG):
        print(f"Erro: Pasta não encontrada: {PASTA_MSG}")
        return

    resultados = processar_pasta(PASTA_MSG)

    if resultados:
        print("=" * 50)
        print(f"Total processado: {len(resultados)} arquivo(s)")
        print("=" * 50)
        salvar_csv(resultados, PASTA_MSG)

if __name__ == "__main__":
    main()
