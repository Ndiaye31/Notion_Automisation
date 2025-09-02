# main.py
from config import *
from notion_manager import *
from document_manager import *
from openai_manager import *
from email_manager import *
from excel_manager import *
from datetime import datetime
import os

# Fichiers Excel templates
EXCEL_JOUR = os.path.join(OUTPUT_DIR, "template_suivi.xlsx")
EXCEL_PREV = os.path.join(OUTPUT_DIR, "planning_previsionnel.xlsx")

# Dossier pour sauvegarder les Excel remplis
PLANNING_DIR = os.path.join(OUTPUT_DIR, "planning")
os.makedirs(PLANNING_DIR, exist_ok=True)

# Mapping des lignes
rows_mapping_jour = [12, 13, 14, 15, 17, 18, 19, (20, 21), 22]
rows_mapping_prev = [12, 13, 14, 15, 17, 18, 19, (20, 21), 22]

# ------------------- Fonctions utilitaires -------------------
def donnees_ont_change(nouvelles, anciennes):
    """Compare deux listes de tuples pour détecter un changement"""
    if len(nouvelles) != len(anciennes):
        return True
    
    # Comparer chaque tuple individuellement
    for i, (nouvelle, ancienne) in enumerate(zip(nouvelles, anciennes)):
        if nouvelle != ancienne:
            print(f"📝 Changement détecté ligne {i+1}: {ancienne} → {nouvelle}")
            return True
    
    return False

def lire_excel_en_tuples(chemin_fichier, rows_mapping):
    """Lit un fichier Excel et retourne son contenu sous forme de liste de tuples
    en utilisant le même mapping que pour l'écriture"""
    try:
        wb, sheet = charger_excel(chemin_fichier)
        lignes = []
        
        for row_info in rows_mapping:
            if isinstance(row_info, tuple):
                # Ligne fusionnée (ex: (20, 21))
                # Le titre est écrit sur la première ligne (start)
                # Maîtrise et revoir sont écrits sur toutes les lignes du groupe
                start, end = row_info
                titre = sheet.cell(row=start, column=3).value or ""  # Colonne C
                maitrise = sheet.cell(row=start, column=4).value or ""  # Colonne D
                revoir = sheet.cell(row=start, column=5).value or ""    # Colonne E
            else:
                # Ligne simple
                titre = sheet.cell(row=row_info, column=3).value or ""   # Colonne C
                maitrise = sheet.cell(row=row_info, column=4).value or "" # Colonne D
                revoir = sheet.cell(row=row_info, column=5).value or ""   # Colonne E
            
            # Nettoyer les données pour correspondre exactement à ce qui sera écrit
            titre = str(titre).strip() if titre else ""
            maitrise = str(maitrise).strip() if maitrise else ""
            revoir = str(revoir).strip() if revoir else ""
            
            lignes.append((titre, maitrise, revoir))
        
        print(f"📖 Lu {len(lignes)} lignes depuis {os.path.basename(chemin_fichier)}")
        for i, ligne in enumerate(lignes):
            if any(ligne):  # N'afficher que les lignes non vides
                print(f"  Ligne {i+1}: {ligne}")
        return lignes
    except Exception as e:
        print(f"⚠️ Erreur lecture Excel {chemin_fichier}: {e}")
        return []

def nettoyer_donnees_notion(tasks):
    """Nettoie les données venant de Notion pour correspondre exactement au format Excel"""
    return [(str(t[0]).strip(), str(t[1]).strip(), str(t[2]).strip()) for t in tasks]

# ------------------- Main -------------------
def main():
    print("=" * 50)
    print("🚀 DÉBUT DE L'AUTOMATISATION")
    print("=" * 50)
    
    if not verifier_config():
        print("❌ Configuration invalide. Vérifiez votre fichier .env")
        return
    
    creer_dossiers()
    
    # Connexions
    client_notion = creer_client_notion()
    if not client_notion:
        print("❌ Impossible de se connecter à Notion")
        return
    client_openai = creer_client_openai()
    if not client_openai:
        print("❌ Impossible de se connecter à OpenAI")
        return
    
    pages = trouver_pages_interessantes(client_notion, PAGES_INTERESSANTES)
    if not pages:
        print("❌ Aucune page trouvée")
        return
    
    print(f"✅ {len(pages)} pages trouvées : {list(pages.keys())}")
    
    fichiers_crees = []
    texte_global = ""

    # ------------------- Traitement des pages Notion -------------------
    for nom_page, id_page in pages.items():
        print(f"\n📄 Traitement de {nom_page}...")
        derniere_fois = lire_dernier_export(id_page)
        tous_les_blocs = recuperer_tous_blocs(client_notion, id_page)
        blocs_modifies = filtrer_blocs_modifies(tous_les_blocs, derniere_fois)
        texte_page = extraire_texte_plusieurs_blocs(blocs_modifies)
        if not texte_page.strip():
            print(f"⚠️ Aucun texte trouvé dans {nom_page}")
            continue
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M")
        nom_fichier = f"CR_{nom_page}_{timestamp}.docx"
        chemin_fichier = os.path.join(COURS_DIR, nom_fichier)
        titre_doc = f"Compte-rendu {nom_page.replace('_', ' ')} - {datetime.now().strftime('%d/%m/%Y')}"
        if creer_document_word(texte_page, chemin_fichier, titre_doc):
            fichiers_crees.append(chemin_fichier)
            texte_global += f"\n\n=== {nom_page.replace('_', ' ')} ===\n{texte_page}"
            sauver_dernier_export(id_page)
            print(f"   ✅ Document créé : {nom_fichier}")

    # ------------------- Planning journalier -------------------
    print("\n📋 Vérification planning journalier...")
    try:
        # Vérifier s'il y a eu des modifications dans la database depuis le dernier export
        derniere_fois_excel_jour = lire_dernier_export_excel("journalier")
        
        # Lire les données actuelles de Notion
        tasks_jour_brut = lire_database(client_notion, DATABASE_ID, previsionnel=False)
        tasks_jour = nettoyer_donnees_notion(tasks_jour_brut)
        
        # Vérifier si la database a été modifiée
        database_modifiee = verifier_database_modifiee(client_notion, DATABASE_ID, derniere_fois_excel_jour)
        
        chemin_jour = os.path.join(PLANNING_DIR, "planning_journalier_rempli.xlsx")
        
        if database_modifiee and tasks_jour:
            print("🔄 Database modifiée, mise à jour du planning journalier...")
            wb_jour, sheet_jour = charger_excel(EXCEL_JOUR)
            remplir_excel(sheet_jour, tasks_jour, rows_mapping_jour)
            wb_jour.save(chemin_jour)
            fichiers_crees.append(chemin_jour)
            sauver_dernier_export_excel("journalier")
            print("✅ Planning journalier mis à jour avec succès")
        else:
            print("⏩ Planning journalier inchangé depuis le dernier export.")
    except Exception as e:
        print(f"❌ Erreur lors de la mise à jour du planning journalier : {e}")

    # ------------------- Planning prévisionnel -------------------
    print("\n📅 Vérification planning prévisionnel...")
    try:
        # Vérifier s'il y a eu des modifications dans la database depuis le dernier export
        derniere_fois_excel_prev = lire_dernier_export_excel("previsionnel")
        
        # Lire les données actuelles de Notion
        tasks_prev_brut = lire_database(client_notion, PLANNING_PREV_DB_ID, previsionnel=True)
        # Pour le prévisionnel, nettoyer avec nettoyer_donnees_task si cette fonction existe
        try:
            tasks_prev = [nettoyer_donnees_task(t) for t in tasks_prev_brut]
        except NameError:
            # Si nettoyer_donnees_task n'existe pas, utiliser le nettoyage standard
            tasks_prev = nettoyer_donnees_notion(tasks_prev_brut)
        
        # Vérifier si la database a été modifiée
        database_modifiee = verifier_database_modifiee(client_notion, PLANNING_PREV_DB_ID, derniere_fois_excel_prev)
        
        chemin_prev = os.path.join(PLANNING_DIR, "planning_previsionnel_rempli.xlsx")
        
        if database_modifiee and tasks_prev:
            print("🔄 Database modifiée, mise à jour du planning prévisionnel...")
            wb_prev, sheet_prev = charger_excel(EXCEL_PREV)
            remplir_excel(sheet_prev, tasks_prev, rows_mapping_prev)
            wb_prev.save(chemin_prev)
            fichiers_crees.append(chemin_prev)
            sauver_dernier_export_excel("previsionnel")
            print("✅ Planning prévisionnel mis à jour avec succès")
        else:
            print("⏩ Planning prévisionnel inchangé depuis le dernier export.")
    except Exception as e:
        print(f"❌ Erreur lors de la mise à jour du planning prévisionnel : {e}")

    # ------------------- Questions-Réponses -------------------
    if texte_global.strip():
        print("\n🤖 Génération des questions-réponses...")
        contenu_qr = creer_qr_avec_separations(client_openai, pages, texte_global)
        if contenu_qr.strip():
            timestamp = datetime.now().strftime("%Y%m%d_%H%M")
            nom_fichier_qr = f"QR_Global_{timestamp}.docx"
            chemin_fichier_qr = os.path.join(QR_DIR, nom_fichier_qr)
            titre_qr = f"Questions-Réponses Global - {datetime.now().strftime('%d/%m/%Y')}"
            if creer_document_word(contenu_qr, chemin_fichier_qr, titre_qr):
                fichiers_crees.append(chemin_fichier_qr)
                print(f"✅ Fichier Q/R global créé : {nom_fichier_qr}")

    # ------------------- Envoi email -------------------
    print("\n📧 Envoi par email...")
    if fichiers_crees:
        if envoyer_rapport_quotidien(fichiers_crees):
            print("✅ Email envoyé avec succès !")
        else:
            print("❌ Erreur lors de l'envoi")
    else:
        print("⏩ Aucun fichier à envoyer, tout est inchangé.")

def creer_qr_avec_separations(client_openai, pages_traitees, texte_global):
    contenu_final = f"""QUESTIONS-RÉPONSES GLOBALES
{datetime.now().strftime('%d/%m/%Y')}

Cours traités : {', '.join([p.replace('_', ' ') for p in pages_traitees.keys()])}

===============================================

"""
    sections = texte_global.split("=== ")
    for section in sections:
        if not section.strip():
            continue
        lignes = section.strip().split("\n")
        if not lignes:
            continue
        nom_cours = lignes[0].replace(" ===", "").strip()
        contenu_cours = "\n".join(lignes[1:]).strip()
        if not contenu_cours:
            continue

        print(f"   🎯 Génération QR pour : {nom_cours}")

        contenu_final += f"""
{'='*60}
                    {nom_cours.upper()}
{'='*60}

"""

        questions_cours = generer_questions_reponses(client_openai, contenu_cours, 5)
        if questions_cours.strip():
            contenu_final += questions_cours + "\n\n"
        else:
            contenu_final += f"❌ Aucune question générée pour {nom_cours}\n\n"

    contenu_final += f"""
{'='*60}
                    FIN DU QUIZ
{'='*60}

Document généré automatiquement le {datetime.now().strftime('%d/%m/%Y à %H:%M')}
"""
    return contenu_final

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n⏹️ Arrêt demandé par l'utilisateur")
    except Exception as e:
        print(f"\n💥 Erreur inattendue : {e}")
        import traceback
        traceback.print_exc()