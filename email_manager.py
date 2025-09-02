
import smtplib
from email.message import EmailMessage
import os
import glob
from datetime import datetime
from config import *
import time

MAX_RETRIES = 3  # Nombre de tentatives en cas d'échec

def lire_fichiers_envoyes():
    """Lit le log des fichiers déjà envoyés"""
    if not os.path.exists(SENT_FILES_LOG):
        return set()
    try:
        with open(SENT_FILES_LOG, "r", encoding="utf-8") as f:
            return set(line.strip() for line in f.readlines())
    except Exception as e:
        print(f"⚠️ Erreur lecture du log des fichiers envoyés : {e}")
        return set()

def marquer_fichiers_comme_envoyes(fichiers):
    """Ajoute les fichiers envoyés au log"""
    try:
        with open(SENT_FILES_LOG, "a", encoding="utf-8") as f:
            for fichier in fichiers:
                f.write(f"{fichier}\n")
        print(f"✅ {len(fichiers)} fichier(s) marqué(s) comme envoyé(s)")
    except Exception as e:
        print(f"⚠️ Erreur sauvegarde du log des fichiers envoyés : {e}")

def trouver_tous_fichiers_du_jour_non_envoyes():
    """Trouve tous les fichiers créés aujourd'hui et qui n'ont pas été envoyés"""
    aujourd_hui = datetime.now().date()
    fichiers_du_jour = []

    print(f"🔍 Recherche des fichiers du {aujourd_hui.strftime('%d/%m/%Y')}...")
    
    # Dossiers à vérifier (inclut PLANNING_DIR au lieu de "rapports")
    dossiers_a_verifier = [COURS_DIR, QR_DIR, PLANNING_DIR]
    fichiers_envoyes = lire_fichiers_envoyes()
    
    print(f"📋 {len(fichiers_envoyes)} fichier(s) déjà envoyé(s)")

    for dossier in dossiers_a_verifier:
        if not os.path.exists(dossier):
            print(f"⚠️ Dossier {dossier} n'existe pas")
            continue
        
        # Chercher les fichiers dans ce dossier
        extensions = ["*.docx", "*.xlsx", "*.pdf"]
        for extension in extensions:
            pattern = os.path.join(dossier, extension)
            fichiers = glob.glob(pattern)
            for fichier in fichiers:
                try:
                    date_fichier = datetime.fromtimestamp(os.path.getctime(fichier)).date()
                    if date_fichier == aujourd_hui and fichier not in fichiers_envoyes:
                        fichiers_du_jour.append(fichier)
                        type_fichier = "Cours" if "/cours/" in fichier.replace("\\", "/") else \
                                     "QR" if "/qr/" in fichier.replace("\\", "/") else \
                                     "Planning" if "/planning/" in fichier.replace("\\", "/") else "Autre"
                        print(f"   ✅ {type_fichier} nouveau : {os.path.basename(fichier)}")
                except Exception as e:
                    print(f"   ⚠️ Erreur avec {fichier} : {e}")

    print(f"📊 Total : {len(fichiers_du_jour)} nouveaux fichiers du jour")
    return fichiers_du_jour

def envoyer_rapport_quotidien(fichiers_a_envoyer=None):
    """Envoie le rapport quotidien par email avec TOUS les fichiers du jour non envoyés"""
    
    if not fichiers_a_envoyer:
        fichiers_a_envoyer = trouver_tous_fichiers_du_jour_non_envoyes()
    
    if not fichiers_a_envoyer:
        print("❌ Aucun nouveau fichier à envoyer")
        return False
    
    # Séparer les fichiers par type
    fichiers_cours = [f for f in fichiers_a_envoyer if "/cours/" in f.replace("\\", "/")]
    fichiers_qr = [f for f in fichiers_a_envoyer if "/qr/" in f.replace("\\", "/")]
    fichiers_planning = [f for f in fichiers_a_envoyer if "/planning/" in f.replace("\\", "/")]

    # Gérer plusieurs destinataires
    if isinstance(RECIPIENT_EMAIL, str):
        if ',' in RECIPIENT_EMAIL:
            destinataires = [email.strip() for email in RECIPIENT_EMAIL.split(',')]
        else:
            destinataires = [RECIPIENT_EMAIL.strip()]
    elif isinstance(RECIPIENT_EMAIL, (list, tuple)):
        destinataires = [email.strip() for email in RECIPIENT_EMAIL]
    else:
        print("❌ Format de destinataires invalide")
        return False
    
    print(f"📧 Envoi à {len(destinataires)} destinataire(s) : {', '.join(destinataires)}")

    # Créer le message
    msg = EmailMessage()
    msg["Subject"] = f"Livrables quotidiens - {datetime.now().strftime('%d/%m/%Y')}"
    msg["From"] = EMAIL_USERNAME
    msg["To"] = ", ".join(destinataires)
    msg.set_content(creer_message_detaille(fichiers_cours, fichiers_qr, fichiers_planning))

    # Ajouter toutes les pièces jointes
    for fichier in fichiers_a_envoyer:
        if os.path.exists(fichier):
            try:
                with open(fichier, "rb") as f:
                    # Déterminer le type MIME correct
                    if fichier.endswith('.docx'):
                        maintype = "application"
                        subtype = "vnd.openxmlformats-officedocument.wordprocessingml.document"
                    elif fichier.endswith('.xlsx'):
                        maintype = "application" 
                        subtype = "vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    elif fichier.endswith('.pdf'):
                        maintype = "application"
                        subtype = "pdf"
                    else:
                        maintype = "application"
                        subtype = "octet-stream"
                    
                    msg.add_attachment(
                        f.read(),
                        maintype=maintype,
                        subtype=subtype,
                        filename=os.path.basename(fichier)
                    )
                print(f"✅ Fichier ajouté : {os.path.basename(fichier)}")
            except Exception as e:
                print(f"⚠️ Erreur lors de l'ajout de {fichier} : {e}")

    # Retry automatique si échec
    for tentative in range(1, MAX_RETRIES + 1):
        try:
            if SMTP_PORT == 465:
                # SSL direct
                with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT) as smtp:
                    smtp.login(EMAIL_USERNAME, EMAIL_PASSWORD)
                    smtp.send_message(msg)
            else:
                # STARTTLS
                with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as smtp:
                    smtp.ehlo()
                    smtp.starttls()
                    smtp.ehlo()
                    smtp.login(EMAIL_USERNAME, EMAIL_PASSWORD)
                    smtp.send_message(msg)

            print(f"✅ Email envoyé avec succès à {len(destinataires)} destinataire(s)")
            print(f"📊 Résumé : {len(fichiers_cours)} cours + {len(fichiers_qr)} QR + {len(fichiers_planning)} planning envoyés")
            
            # Marquer les fichiers comme envoyés
            marquer_fichiers_comme_envoyes(fichiers_a_envoyer)
            return True

        except Exception as e:
            print(f"❌ Tentative {tentative} - Erreur envoi email : {e}")
            if tentative < MAX_RETRIES:
                print("⏳ Nouvelle tentative dans 5 secondes...")
                time.sleep(5)
            else:
                print("❌ Échec après plusieurs tentatives")
                return False

def creer_message_detaille(fichiers_cours, fichiers_qr, fichiers_planning):
    """Crée un message email détaillé avec le résumé des cours"""
    message = f"""Bonjour,

Veuillez trouver ci-joint mes livrables du jour : {datetime.now().strftime('%d/%m/%Y')}.

"""
    if fichiers_cours:
        message += f"📚 COMPTES-RENDUS DE COURS ({len(fichiers_cours)}) :\n"
        for fichier in fichiers_cours:
            nom_fichier = os.path.basename(fichier)
            if nom_fichier.startswith("CR_"):
                # Extraire le nom du cours du nom de fichier
                parties = nom_fichier.replace("CR_", "").replace(".docx", "").split("_")
                if len(parties) >= 3:  # CR_NomCours_Date_Heure
                    nom_cours = parties[0]
                    message += f"   • {nom_cours.replace('_', ' ')}\n"
                else:
                    message += f"   • {nom_fichier}\n"
            else:
                message += f"   • {nom_fichier}\n"
        message += "\n"

    if fichiers_qr:
        message += f"❓ QUESTIONS-RÉPONSES ({len(fichiers_qr)}) :\n"
        for fichier in fichiers_qr:
            nom_fichier = os.path.basename(fichier)
            if "Global" in nom_fichier:
                message += f"   • Quiz global de révision\n"
            else:
                message += f"   • {nom_fichier}\n"
        message += "\n"

    if fichiers_planning:
        message += f"📅 PLANNINGS ({len(fichiers_planning)}) :\n"
        for fichier in fichiers_planning:
            nom_fichier = os.path.basename(fichier)
            if "previsionnel" in nom_fichier.lower():
                message += f"   • Planning prévisionnel\n"
            elif "journalier" in nom_fichier.lower():
                message += f"   • Planning journalier\n"
            else:
                message += f"   • {nom_fichier}\n"
        message += "\n"

    total_fichiers = len(fichiers_cours) + len(fichiers_qr) + len(fichiers_planning)
    message += f"📊 RÉSUMÉ : {total_fichiers} fichiers joints\n\n"
    message += "Cordialement"
    return message

def tester_configuration_email():
    """Teste la configuration email sans envoyer de fichier"""
    try:
        # Gérer plusieurs destinataires
        if isinstance(RECIPIENT_EMAIL, str):
            if ',' in RECIPIENT_EMAIL:
                destinataires = [email.strip() for email in RECIPIENT_EMAIL.split(',')]
            else:
                destinataires = [RECIPIENT_EMAIL.strip()]
        elif isinstance(RECIPIENT_EMAIL, (list, tuple)):
            destinataires = [email.strip() for email in RECIPIENT_EMAIL]
        else:
            print("❌ Format de destinataires invalide")
            return False
        
        msg = EmailMessage()
        msg["Subject"] = "Test de configuration"
        msg["From"] = EMAIL_USERNAME
        msg["To"] = ", ".join(destinataires)
        msg.set_content(f"Test de configuration email - tout fonctionne correctement !\nEnvoyé à {len(destinataires)} destinataire(s).")
        
        if SMTP_PORT == 465:
            with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT) as smtp:
                smtp.login(EMAIL_USERNAME, EMAIL_PASSWORD)
                smtp.send_message(msg)
        else:
            with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as smtp:
                smtp.ehlo()
                smtp.starttls()
                smtp.ehlo()
                smtp.login(EMAIL_USERNAME, EMAIL_PASSWORD)
                smtp.send_message(msg)
        
        print(f"✅ Configuration email OK - Test envoyé à {len(destinataires)} destinataire(s)")
        return True
    except Exception as e:
        print(f"❌ Erreur de configuration email : {e}")
        return False

def trouver_fichiers_recents():
    """Trouve les fichiers les plus récents dans les dossiers cours et QR"""
    fichiers = []

    # Chercher le fichier cours le plus récent
    if os.path.exists(COURS_DIR):
        fichiers_cours = glob.glob(os.path.join(COURS_DIR, "*.docx"))
        if fichiers_cours:
            fichier_recent = max(fichiers_cours, key=os.path.getmtime)
            fichiers.append(fichier_recent)

    # Chercher le fichier QR le plus récent
    if os.path.exists(QR_DIR):
        fichiers_qr = glob.glob(os.path.join(QR_DIR, "*.docx"))
        if fichiers_qr:
            fichier_recent = max(fichiers_qr, key=os.path.getmtime)
            fichiers.append(fichier_recent)

    # Chercher le fichier planning le plus récent
    if os.path.exists(PLANNING_DIR):
        fichiers_planning = glob.glob(os.path.join(PLANNING_DIR, "*.xlsx"))
        if fichiers_planning:
            fichier_recent = max(fichiers_planning, key=os.path.getmtime)
            fichiers.append(fichier_recent)

    return fichiers