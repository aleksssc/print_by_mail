import os
import subprocess
import time
import yaml
import requests
import tempfile
import traceback
import base64
import logging
import sys
from logging.handlers import RotatingFileHandler
from msal import ConfidentialClientApplication

#Identificação de variaveis, com ficheiro de configuração e api a ser usada
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_FILE = os.path.join(BASE_DIR, "config.yaml")
LOG_FILE = os.path.join(BASE_DIR, "logs", "print_mail.txt")

os.makedirs(os.path.dirname(LOG_FILE), exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        RotatingFileHandler(LOG_FILE, maxBytes=5*1024*1024, backupCount=3, encoding="utf-8"),
        logging.StreamHandler(sys.stdout)
    ]
)

GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]

# ----------------------------
# Informação de ficheiro config
# ----------------------------
def load_config():
    with open(CONFIG_FILE, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)

# ----------------------------
# Autenticação Graph API
# ----------------------------
def get_token(config):
    app = ConfidentialClientApplication(
        config["client_id"],
        authority=f"https://login.microsoftonline.com/{config['tenant_id']}",
        client_credential=config["client_secret"]
    )

    result = app.acquire_token_for_client(scopes=GRAPH_SCOPE)

    if "access_token" not in result:
        raise Exception(f"Erro autenticação: {result}")

    return result["access_token"]

# ----------------------------
# Imprimir ficheiro através de leitor pdf para automatização sumatra
# ----------------------------
def print_file(filepath, printer_name=None):
    try:
        sumatra = r"C:\Users\Administrator.OLISIPO\AppData\Local\SumatraPDF\SumatraPDF.exe"

        if filepath.lower().endswith(".pdf"):
            if printer_name:
                subprocess.run([
                    sumatra,
                    "-print-to",
                    printer_name,
                    filepath
                ], check=True)
            else:
                subprocess.run([
                    sumatra,
                    "-print-to-default",
                    filepath
                ], check=True)

    except Exception as e:
        print(f"[ERRO] Erro ao imprimir: {e}")

# ----------------------------
# Get unread emails
# ----------------------------
def get_unread_emails(token, user_email):
    url = f"https://graph.microsoft.com/v1.0/users/{user_email}/mailFolders/inbox/messages?$filter=isRead eq false"
    headers = {"Authorization": f"Bearer {token}"}

    r = requests.get(url, headers=headers)
    r.raise_for_status()

    return r.json().get("value", [])

# ----------------------------
# Com toda a informação o email é processado e feitas todas as validações necessárias após validar marca como lido
# ----------------------------
def process_email(msg, config, token):

    whitelist = config["whitelist"]

    sender = msg.get("from", {}).get("emailAddress", {}).get("address", "").lower()
    msg_id = msg["id"]
    headers = {"Authorization": f"Bearer {token}"}

    printer = None
    valid_sender = sender in whitelist

    # ----------------------------
    # CASO 1: NÃO AUTORIZADO
    # ----------------------------
    if not valid_sender:
        logging.error(f"[ERRO] Sem autorização (whitelist) | {sender}")

        url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}"
        requests.patch(url, headers=headers, json={"isRead": True})
        return

    printer = whitelist[sender]["printer"]

    # ----------------------------
    # GET ANEXOS
    # ----------------------------
    url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}/attachments"
    r = requests.get(url, headers=headers)
    r.raise_for_status()

    attachments = r.json().get("value", [])
    # ----------------------------
    # Valida .pdf e .docx para evitar que sejam impressas assinaturas e anexos indesejados
    # ----------------------------
    allowed_extensions = [".pdf", ".docx"]

    # ----------------------------
    # CASO 2: SEM ANEXOS
    # ----------------------------
    if not attachments:
        logging.warning(f"[IGNORADO] Sem anexos | {sender}")

        url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}"
        requests.patch(url, headers=headers, json={"isRead": True})
        return

    # ----------------------------
    # CASO 3: COM ANEXOS
    # ----------------------------
    valid_found = False

    for att in attachments:

        if att.get("@odata.type") != "#microsoft.graph.fileAttachment":
            continue

        filename = att["name"]
        lower_name = filename.lower()

        if not any(lower_name.endswith(ext) for ext in allowed_extensions):
            logging.warning(f"[IGNORADO] Tipo não suportado | {filename} | {sender}")
            continue

        valid_found = True

        filepath = os.path.join(tempfile.gettempdir(), filename)

        with open(filepath, "wb") as f:
            f.write(base64.b64decode(att["contentBytes"]))

        logging.info(f"[ANEXO] {filename} | {sender}")

        try:
            print_file(filepath, printer)
            logging.info(f"[PRINT OK] {filename} | {sender}")
        except Exception as e:
            logging.error(f"[ERRO PRINT] {filename} | {e}")

    # ----------------------------
    # CASO 4: só inválidos
    # ----------------------------
    if attachments and not valid_found:
        logging.warning(f"[0 IMPRESSÕES] Apenas anexos inválidos | {sender}")

    # ----------------------------
    # MARCAR COMO LIDO
    # ----------------------------
    try:
        url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}"
        requests.patch(url, headers=headers, json={"isRead": True})
    except Exception as e:
        logging.error(f"[ERRO] Falha ao marcar como lido | {e}")

    whitelist = config["whitelist"]
    sender = msg.get("from", {}).get("emailAddress", {}).get("address", "").lower()
    msg_id = msg["id"]
    headers = {"Authorization": f"Bearer {token}"}

    mark_as_read = True

    if sender not in whitelist:
        logging.warning(f"[IGNORADO] {sender}")

    else:
        logging.info(f"[REMETENTE] {sender}")

        printer = whitelist[sender]["printer"]

        url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}/attachments"
        r = requests.get(url, headers=headers)
        r.raise_for_status()

        attachments = r.json().get("value", [])

        if attachments:
            allowed_extensions = [".pdf", ".docx"]

            for att in attachments:

                if att.get("@odata.type") != "#microsoft.graph.fileAttachment":
                    continue

                filename = att["name"].lower()

                if not any(filename.endswith(ext) for ext in allowed_extensions):
                    continue

                filepath = os.path.join(tempfile.gettempdir(), filename)

                with open(filepath, "wb") as f:
                    f.write(base64.b64decode(att["contentBytes"]))

                logging.info(f"[ANEXO] {filename}")

                print_file(filepath, printer)

        else:
            logging.info("[EMAIL] Sem anexos")

    # ----------------------------
    # MARCAR COMO LIDO (sempre!)
    # ----------------------------
    try:
        url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}"
        requests.patch(url, headers=headers, json={"isRead": True})
    except Exception as e:
        logging.error(f"[ERRO] Falha ao marcar como lido: {e}")

    whitelist = config["whitelist"]
    sender = msg.get("from", {}).get("emailAddress", {}).get("address", "").lower()
    msg_id = msg["id"]
    headers = {"Authorization": f"Bearer {token}"}

    if sender not in whitelist:
        logging.warning(f"[IGNORADO] {sender}")

        url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}"
        requests.patch(url, headers=headers, json={"isRead": True})
        return

    printer = whitelist[sender]["printer"]

    url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}/attachments"
    r = requests.get(url, headers=headers)
    r.raise_for_status()

    attachments = r.json().get("value", [])

    if not attachments:
        return

    allowed_extensions = [".pdf", ".docx"]
    printed_any = False

    for att in attachments:

        if att.get("@odata.type") != "#microsoft.graph.fileAttachment":
            continue

        filename = att["name"].lower()

        if not any(filename.endswith(ext) for ext in allowed_extensions):
            continue

        filepath = os.path.join(tempfile.gettempdir(), filename)

        with open(filepath, "wb") as f:
            f.write(base64.b64decode(att["contentBytes"]))

        logging.info(f"[ANEXO] {filename}")

        print_file(filepath, printer)
        printed_any = True

    if printed_any:
        url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}"
        requests.patch(url, headers=headers, json={"isRead": True})

# ----------------------------
# Função verificar email, comunica, recebe informação e passa a info para as funções acima
# ----------------------------
def check_mail():

    config = load_config()

    while True:
        try:
            token = get_token(config)
            emails = get_unread_emails(token, config["email"])

            if emails:
                logging.info(f"{len(emails)} email(s) novos")

            for msg in emails:
                try:
                    process_email(msg, config, token)
                except Exception as e:
                    logging.error(f"[ERRO EMAIL] {e}")
                    traceback.print_exc()

        except Exception as e:
            logging.error(f"[ERRO LOOP] {e}")
            traceback.print_exc()

        time.sleep(config["check_interval"])

# ----------------------------
# INICIO
# ----------------------------
if __name__ == "__main__":
    logging.info("SCRIPT INICIADO")
    check_mail()
