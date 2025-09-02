"""Configuration simple pour l'automatisation"""
import os
from dotenv import load_dotenv

# Charger les variables d'environnement
load_dotenv()

# Variables de configuration - tout en un endroit
NOTION_TOKEN = os.getenv("NOTION_TOKEN")
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
DATABASE_ID = os.getenv("DATABASE_ID")
PLANNING_PREV_DB_ID = os.getenv("PLANNING_PREV_DB_ID")
# Email
EMAIL_USERNAME = os.getenv("EMAIL_USERNAME")
EMAIL_PASSWORD = os.getenv("EMAIL_PASSWORD")
SMTP_SERVER = os.getenv("SMTP_SERVER")
SMTP_PORT = int(os.getenv("SMTP_PORT"))

RECIPIENT_EMAIL = os.getenv("RECIPIENT_EMAIL", "")
if RECIPIENT_EMAIL:
    RECIPIENT_EMAIL = [email.strip() for email in RECIPIENT_EMAIL.split(",") if email.strip()]

# Dossiers
OUTPUT_DIR = os.getenv("OUTPUT_DIR", "./rapports")
COURS_DIR = os.path.join(OUTPUT_DIR, "cours")
QR_DIR = os.path.join(OUTPUT_DIR, "qr")
PLANNING_DIR = os.path.join(OUTPUT_DIR, "planning")

# --- Créer le dossier logs dans rapports ---
LOG_DIR = os.path.join(OUTPUT_DIR, "logs")
os.makedirs(LOG_DIR, exist_ok=True)
SENT_FILES_LOG = os.path.join(LOG_DIR, "sent_files.log")

# Pages à surveiller , "Talend_Studio", "Python", "Docker", "SHELL","Jenkins"
PAGES_INTERESSANTES = ["Jenkins","Git"]

# Modèle OpenAI
OPENAI_MODEL = "gpt-4o-mini"


def creer_dossiers():
    """Crée les dossiers nécessaires s'ils n'existent pas"""
    os.makedirs(COURS_DIR, exist_ok=True)
    os.makedirs(QR_DIR, exist_ok=True)
    os.makedirs(PLANNING_DIR, exist_ok=True)
    print(f"✅ Dossiers créés : {COURS_DIR}, {QR_DIR}, {PLANNING_DIR}")


def verifier_config():
    """Vérifie que toutes les variables importantes sont remplies"""
    variables_manquantes = []
    
    if not NOTION_TOKEN:
        variables_manquantes.append("NOTION_TOKEN")
    if not EMAIL_USERNAME:
        variables_manquantes.append("EMAIL_USERNAME")
    if not EMAIL_PASSWORD:
        variables_manquantes.append("EMAIL_PASSWORD")
    if not OPENAI_API_KEY:
        variables_manquantes.append("OPENAI_API_KEY")
    
    if variables_manquantes:
        print(f"❌ Variables manquantes dans .env : {', '.join(variables_manquantes)}")
        return False
    
    print("✅ Configuration OK")
    return True
