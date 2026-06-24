import os
import time
import yaml
import requests
import tempfile
import traceback
import base64
from msal import ConfidentialClientApplication

#Identificação de variaveis, com ficheiro de configuração e api a ser usada
CONFIG_FILE = "config.yaml"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(BASE_DIR, "config.yaml")
GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]

# ----------------------------
# Informação de ficheiro config
# ----------------------------
def load_config():
    with open(CONFIG_FILE, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)

# ----------------------------
# Autenticação Api microsoft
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
        if filepath.lower().endswith(".pdf"):

            # PDF via SumatraPDF (recomendado)
            if printer_name:
                os.system(
                    f'"C:\\Program Files\\SumatraPDF\\SumatraPDF.exe" '
                    f'-print-to "{printer_name}" "{filepath}"'
                )
            else:
                os.system(
                    f'"C:\\Program Files\\SumatraPDF\\SumatraPDF.exe" '
                    f'-print-to-default "{filepath}"'
                )

            print(f"[OK] PDF impresso: {filepath}")

        else:
            # imagens e outros ficheiros
            os.startfile(filepath, "print")
            print(f"[OK] Impresso (Windows handler): {filepath}")

    except Exception as e:
        print(f"[ERRO] Impressão falhou: {e}")

# ----------------------------
# Get unread emails
# ----------------------------
def get_unread_emails(token, user_email):
    url = f"https://graph.microsoft.com/v1.0/users/{user_email}/mailFolders/inbox/messages?$filter=isRead eq false"

    headers = {
        "Authorization": f"Bearer {token}"
    }

    r = requests.get(url, headers=headers)
    r.raise_for_status()

    return r.json().get("value", [])

# ----------------------------
# Com toda a informação o email é processado e feitas todas as validações necessárias após validar marca como lido
# ----------------------------
def process_email(msg, config, token):

    whitelist = config["whitelist"]

    sender = msg.get("from", {}).get("emailAddress", {}).get("address", "").lower()

    print(f"Remetente: {sender}")

    msg_id = msg["id"]

    headers = {"Authorization": f"Bearer {token}"}
    # ----------------------------
    # Validação de remetente
    # ----------------------------
    if sender not in whitelist:
        print("[IGNORADO] Não autorizado")

            # Marcar como lido
        url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}"
        requests.patch(url, headers=headers, json={"isRead": True})
        return

    printer = whitelist[sender]["printer"]
    # ----------------------------
    # GET ATTACHMENTS (GRAPH)
    # ----------------------------
    url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}/attachments"

    r = requests.get(url, headers=headers)
    r.raise_for_status()

    attachments = r.json().get("value", [])

    if not attachments:
        print("[INFO] Sem anexos")
        # Marcar como lido
        url = f"https://graph.microsoft.com/v1.0/users/{config['email']}/messages/{msg_id}"
        requests.patch(url, headers=headers, json={"isRead": True})
        return

    # ----------------------------
    # Valida .pdf e .docx para evitar que sejam impressas assinaturas e anexos indesejados
    # ----------------------------
    allowed_extensions = [".pdf", ".docx"]

    printed_any = False

    for att in attachments:

        if att.get("@odata.type") != "#microsoft.graph.fileAttachment":
            continue

        filename = att["name"]
        lower_name = filename.lower()

        if not any(lower_name.endswith(ext) for ext in allowed_extensions):
            print(f"[IGNORADO] Tipo não suportado: {filename}")
            continue

        content = att["contentBytes"]
        filepath = os.path.join(tempfile.gettempdir(), filename)

        with open(filepath, "wb") as f:
            f.write(base64.b64decode(content))

        print(f"[ANEXO] {filename}")

        print_file(filepath, printer)

        printed_any = True

    # ----------------------------
    # MARCAR COMO LIDO (fora do loop!)
    # ----------------------------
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
            print("A verificar emails...")

            token = get_token(config)

            emails = get_unread_emails(token, config["email"])

            if not emails:
                print("Sem emails novos")

            for msg in emails:
                try:
                    process_email(msg, config, token)
                except Exception as e:
                    print(f"[ERRO EMAIL] {e}")
                    traceback.print_exc()

        except Exception as e:
            print(f"[ERRO LOOP] {e}")
            traceback.print_exc()

        time.sleep(config["check_interval"])

# ----------------------------
# Inicio
# ----------------------------
if __name__ == "__main__":
    check_mail()