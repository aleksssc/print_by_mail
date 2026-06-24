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
import uuid
from logging.handlers import RotatingFileHandler
from msal import ConfidentialClientApplication

# ----------------------------
# Validação e criação de variaveis
# ----------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_FILE = os.path.join(BASE_DIR, "config.yaml")
LOG_FILE = os.path.join(BASE_DIR, "logs", "print_mail.txt")
PRINTER_NAME = "print_by_mail"

os.makedirs(os.path.dirname(LOG_FILE), exist_ok=True)

# ----------------------------
# LOGGING
# ----------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        RotatingFileHandler(LOG_FILE, maxBytes=5*1024*1024, backupCount=3, encoding="utf-8"),
        logging.StreamHandler(sys.stdout)
    ]
)

# ----------------------------
# Variaveis Globais
# ----------------------------
GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]
session = requests.Session()
REQUEST_TIMEOUT = 20

# ----------------------------
# LOAD CONFIG
# ----------------------------
def load_config():
    with open(CONFIG_FILE, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)

# ----------------------------
# AUTH GRAPH API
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
# PRINT FILE (ONLY DEFAULT PRINTER)
# ----------------------------
def print_file(filepath):

    try:
        sumatra = r"C:\Users\Administrator.OLISIPO\AppData\Local\SumatraPDF\SumatraPDF.exe"

        cmd = [
            sumatra,
            "-silent",
            "-print-to",
            PRINTER_NAME,
            "-exit-when-done",
            filepath
        ]

        logging.info(f"[PRINT] {' '.join(cmd)}")

        process = subprocess.Popen(
            cmd,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=subprocess.CREATE_NO_WINDOW
        )

        logging.info(f"[PRINT ENVIADO] PID={process.pid} | {filepath}")

    except Exception as e:
        logging.error(f"[PRINT EXCEPTION] {e}")

# ----------------------------
# MICROSOFT GRAPH API
# ----------------------------
def get_unread_emails(token, user_email):
    url = f"https://graph.microsoft.com/v1.0/users/{user_email}/mailFolders/inbox/messages?$filter=isRead eq false"
    headers = {"Authorization": f"Bearer {token}"}

    r = session.get(url, headers=headers, timeout=REQUEST_TIMEOUT)
    r.raise_for_status()

    return r.json().get("value", [])


def mark_as_read(config, token, msg_id):
    url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}"
    headers = {"Authorization": f"Bearer {token}"}

    session.patch(url, headers=headers, json={"isRead": True}, timeout=REQUEST_TIMEOUT)

# ----------------------------
# PROCESS EMAIL
# ----------------------------
def process_email(msg, config, token):

    sender = msg.get("from", {}).get("emailAddress", {}).get("address", "").lower()
    msg_id = msg["id"]

    headers = {"Authorization": f"Bearer {token}"}

    # ----------------------------
    # VALIDA REMETENTE
    # ----------------------------
    if sender not in config["whitelist"]:
        logging.warning(f"[IGNORADO] Sem autorização | {sender}")
        mark_as_read(config, token, msg_id)
        return

    # ----------------------------
    # GET ANEXOS
    # ----------------------------
    url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}/attachments"
    r = session.get(url, headers=headers, timeout=REQUEST_TIMEOUT)
    r.raise_for_status()

    attachments = r.json().get("value", [])

    if not attachments:
        logging.info(f"[EMAIL] Sem anexos | {sender}")
        mark_as_read(config, token, msg_id)
        return

    # ----------------------------
    # PROCESS ANEXOS
    # ----------------------------
    allowed_extensions = [".pdf", ".docx"]

    for att in attachments:

        if att.get("@odata.type") != "#microsoft.graph.fileAttachment":
            continue

        filename = att["name"]
        lower_name = filename.lower()

        if not any(lower_name.endswith(ext) for ext in allowed_extensions):
            logging.warning(f"[IGNORADO] Tipo inválido | {filename} | {sender}")
            continue

        filepath = os.path.join(
            tempfile.gettempdir(),
            f"{uuid.uuid4()}_{filename}"
        )

        with open(filepath, "wb") as f:
            f.write(base64.b64decode(att["contentBytes"]))

        logging.info(f"[ANEXO] {filename} | {sender}")

        try:
            print_file(filepath)
        except Exception as e:
            logging.error(f"[ERRO PRINT] {filename} | {e}")

    # ----------------------------
    # MARCAR COMO LIDO
    # ----------------------------
    try:
        mark_as_read(config, token, msg_id)
    except Exception as e:
        logging.error(f"[ERRO] Falha ao marcar como lido | {e}")

# ----------------------------
# MAIN LOOP
# ----------------------------
def check_mail():

    config = load_config()

    token = get_token(config)
    logging.info("Token obtido (inicial)")

    while True:
        try:
            logging.info("A obter emails...")
            emails = get_unread_emails(token, config["email"])

            logging.info(f"Emails encontrados: {len(emails)}")

            for msg in emails:
                process_email(msg, config, token)

        except Exception as e:
            logging.error(f"[ERRO LOOP] {e}")
            token = get_token(config)
            logging.info("Token renovado após erro")

        logging.info(f"A aguardar {config['check_interval']}s")
        time.sleep(config["check_interval"])

# ----------------------------
# START
# ----------------------------
if __name__ == "__main__":
    logging.info("SCRIPT INICIADO")
    check_mail()
