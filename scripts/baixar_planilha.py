#!/usr/bin/env python3
"""Baixa a planilha de metas do Google Drive usando uma conta de serviço.

Variáveis de ambiente:
    GDRIVE_SA_JSON   conteúdo do JSON da conta de serviço (Google Cloud)
    GDRIVE_FILE_ID   id do arquivo no Drive (o trecho entre /d/ e /edit do link)

Uso:
    python scripts/baixar_planilha.py DESTINO.xlsx ARQUIVO_ULTIMA_VERSAO [--forcar]

Compara a data de modificação do arquivo no Drive com a guardada em
ARQUIVO_ULTIMA_VERSAO. Se não mudou (e sem --forcar), não baixa nada.
Escreve "mudou=true|false" e "modificado=..." em $GITHUB_OUTPUT.
"""
import json
import os
import sys

from google.auth.transport.requests import AuthorizedSession
from google.oauth2 import service_account

API = "https://www.googleapis.com/drive/v3/files/"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def saida(chave, valor):
    print(f"{chave}={valor}")
    if os.environ.get("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"], "a") as f:
            f.write(f"{chave}={valor}\n")


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    forcar = "--forcar" in sys.argv
    if len(args) != 2:
        sys.exit(__doc__)
    destino, arq_versao = args
    file_id = os.environ["GDRIVE_FILE_ID"].strip()
    cred = service_account.Credentials.from_service_account_info(
        json.loads(os.environ["GDRIVE_SA_JSON"]),
        scopes=["https://www.googleapis.com/auth/drive.readonly"])
    s = AuthorizedSession(cred)

    meta = s.get(API + file_id, params={"fields": "name,mimeType,modifiedTime",
                                         "supportsAllDrives": "true"})
    if meta.status_code == 404:
        sys.exit("Planilha não encontrada: confira GDRIVE_FILE_ID e se ela foi "
                 "compartilhada com o e-mail da conta de serviço.")
    meta.raise_for_status()
    meta = meta.json()
    modificado = meta["modifiedTime"]
    anterior = open(arq_versao).read().strip() if os.path.exists(arq_versao) else ""
    print(f"Planilha: {meta['name']} | modificada em {modificado} | última processada: {anterior or '—'}")
    saida("modificado", modificado)
    if modificado == anterior and not forcar:
        saida("mudou", "false")
        return

    if meta["mimeType"] == "application/vnd.google-apps.spreadsheet":
        r = s.get(API + file_id + "/export", params={"mimeType": XLSX})
    else:
        r = s.get(API + file_id, params={"alt": "media", "supportsAllDrives": "true"})
    r.raise_for_status()
    with open(destino, "wb") as f:
        f.write(r.content)
    print(f"Baixado: {len(r.content):,} bytes")
    saida("mudou", "true")


if __name__ == "__main__":
    main()
