import os
import msal
import requests
import logging
import sqlite3
import base64
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv

# --- CONFIGURAÇÃO DE LOGS ---
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[logging.FileHandler("rotina_envio.log", encoding='utf-8'), logging.StreamHandler()]
)

load_dotenv()

class MailDatabase:
    def __init__(self, db_name="controle_envio.db"):
        self.conn = sqlite3.connect(db_name)
        self._create_table()

    def _create_table(self):
        cursor = self.conn.cursor()
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS envios (
                email TEXT, data TEXT, status TEXT, PRIMARY KEY (email, data)
            )
        ''')
        self.conn.commit()

    def ja_enviado_hoje(self, email):
        hoje = datetime.now().strftime('%Y-%m-%d')
        cursor = self.conn.cursor()
        cursor.execute("SELECT 1 FROM envios WHERE email = ? AND data = ?", (email, hoje))
        return cursor.fetchone() is not None

    def registrar_envio(self, email, status="Sucesso"):
        hoje = datetime.now().strftime('%Y-%m-%d')
        cursor = self.conn.cursor()
        cursor.execute("INSERT OR REPLACE INTO envios VALUES (?, ?, ?)", (email, hoje, status))
        self.conn.commit()

class OutlookAutomation:
    def __init__(self):
        self.client_id = os.getenv('CLIENT_ID')
        self.client_secret = os.getenv('CLIENT_SECRET')
        self.tenant_id = os.getenv('TENANT_ID')
        self.sender_email = os.getenv('EMAIL_ORIGEM')
        self.authority = f'https://login.microsoftonline.com/{self.tenant_id}'
        self.db = MailDatabase()

    def _get_access_token(self):
        app = msal.ConfidentialClientApplication(self.client_id, authority=self.authority, client_credential=self.client_secret)
        result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
        return result.get("access_token")

    def _preparar_anexos(self):
        anexos_lista = []
        pasta_anexos = "anexos"
        if not os.path.exists(pasta_anexos):
            os.makedirs(pasta_anexos)
            return anexos_lista

        for arquivo in os.listdir(pasta_anexos):
            caminho = os.path.join(pasta_anexos, arquivo)
            if os.path.isfile(caminho):
                with open(caminho, "rb") as f:
                    conteudo_base64 = base64.b64encode(f.read()).decode('utf-8')
                
                anexos_lista.append({
                    "@odata.type": "#microsoft.graph.fileAttachment",
                    "name": arquivo,
                    "contentBytes": conteudo_base64
                })
        return anexos_lista

    def processar_rotina(self, caminho_excel):
        token = self._get_access_token()
        if not token: return

        try:
            df = pd.read_excel(caminho_excel)
            with open("template.html", "r", encoding="utf-8") as f:
                html_base = f.read()
        except Exception as e:
            logging.error(f"Erro ao carregar arquivos base: {e}")
            return

        anexos = self._preparar_anexos()

        for _, linha in df.iterrows():
            email = str(linha['e-mail']).strip()
            nome = str(linha['Prestador']).strip() if pd.notna(linha['Prestador']) else "Prestador"

            if "@" not in email: continue
            if self.db.ja_enviado_hoje(email):
                logging.info(f"PULADO: {email} já recebeu hoje.")
                continue

            corpo_personalizado = html_base.replace("{{nome}}", nome)
            self._enviar_requisicao(token, email, corpo_personalizado, anexos)

    def _enviar_requisicao(self, token, destinatario, html_content, anexos):
        endpoint = f"https://graph.microsoft.com/v1.0/users/{self.sender_email}/sendMail"
        payload = {
            "message": {
                "subject": "Comunicado EG Assessoria",
                "body": {"contentType": "Html", "content": html_content},
                "toRecipients": [{"emailAddress": {"address": destinatario}}],
                "attachments": anexos
            }
        }

        try:
            res = requests.post(endpoint, headers={'Authorization': f'Bearer {token}'}, json=payload)
            if res.status_code == 202:
                logging.info(f"SUCESSO: Enviado para {destinatario}")
                self.db.registrar_envio(destinatario)
            else:
                logging.error(f"FALHA: {destinatario} - {res.text}")
        except Exception as e:
            logging.error(f"ERRO CRÍTICO: {destinatario} - {e}")

if __name__ == "__main__":
    bot = OutlookAutomation()
    bot.processar_rotina("prestadores.xlsx")