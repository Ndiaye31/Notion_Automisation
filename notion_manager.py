import os
from datetime import datetime, timezone
from notion_client import Client
from config import NOTION_TOKEN

def creer_client_notion():
    if not NOTION_TOKEN:
        print("❌ Token Notion manquant !")
        return None
    try:
        client = Client(auth=NOTION_TOKEN)
        print("✅ Client Notion connecté")
        return client
    except Exception as e:
        print(f"❌ Erreur connexion Notion : {e}")
        return None

# ----- Gestion Pages -----
def lire_dernier_export(page_id):
    fichier = f"last_export_{page_id}.txt"
    if not os.path.exists(fichier):
        return None
    try:
        with open(fichier, "r") as f:
            return datetime.fromisoformat(f.read().strip()).astimezone(timezone.utc)
    except:
        return None

def sauver_dernier_export(page_id):
    try:
        with open(f"last_export_{page_id}.txt", "w") as f:
            f.write(datetime.now(timezone.utc).isoformat())
        print(f"✅ Timestamp sauvé pour {page_id}")
    except Exception as e:
        print(f"❌ Erreur sauvegarde timestamp : {e}")

def trouver_pages_interessantes(client, titres_voulus):
    if not client:
        return {}
    pages_trouvees = {}
    try:
        resultats = client.search(filter={"property":"object","value":"page"})
        for item in resultats["results"]:
            if item.get("object") == "page":
                titre = extraire_titre_page(item)
                if titre in titres_voulus:
                    pages_trouvees[titre] = item["id"]
        return pages_trouvees
    except:
        return {}

def extraire_titre_page(page_info):
    try:
        titre_prop = page_info.get("properties", {}).get("title", {}).get("title", [])
        titre = "".join([t.get("plain_text","") for t in titre_prop])
        return titre.replace(" ","_") if titre else "Sans_Titre"
    except:
        return "Sans_Titre"

def recuperer_tous_blocs(client, page_id):
    if not client:
        return []
    blocs = []
    cursor = None
    try:
        while True:
            resp = client.blocks.children.list(block_id=page_id, start_cursor=cursor)
            blocs.extend(resp["results"])
            cursor = resp.get("next_cursor")
            if not cursor:
                break
        return blocs
    except:
        return []

def filtrer_blocs_modifies(blocs, depuis_quand=None):
    if not depuis_quand:
        return blocs
    return [b for b in blocs if datetime.fromisoformat(b["last_edited_time"].replace("Z","+00:00")).astimezone(timezone.utc) > depuis_quand]

def extraire_texte_bloc(bloc):
    try:
        type_bloc = bloc["type"]
        return "".join([t["text"]["content"] for t in bloc.get(type_bloc, {}).get("rich_text",[]) if t["type"]=="text"])
    except:
        return ""

def extraire_texte_plusieurs_blocs(blocs):
    return "\n".join([extraire_texte_bloc(b) for b in blocs if extraire_texte_bloc(b).strip()])

# ----- Gestion Database -----
def lire_database(client, database_id, previsionnel=False):
    """
    Lit une base Notion et retourne une liste de tuples (titre, maîtrise, revoir)
    - previsionnel=True → planning prévisionnel (1 colonne)
    - previsionnel=False → planning journalier (3 colonnes)
    """
    if not client:
        return []
    
    try:
        results = client.databases.query(database_id=database_id)
        lignes = []

        for row in results["results"]:
            props = row["properties"]

            if previsionnel:
                # Planning prévisionnel → lire uniquement "Tâches"
                titre_prop = props.get("Tâches")
                titre = titre_prop.get("title", []) if titre_prop else []
                titre_txt = titre[0]["text"]["content"] if titre else ""
                lignes.append((titre_txt, "", ""))
            else:
                # Planning journalier → 3 colonnes
                titre_prop = props.get("Tâches")
                titre = titre_prop.get("title", []) if titre_prop else []
                titre_txt = titre[0]["text"]["content"] if titre else ""

                elem_maitrises = props.get("Éléments maîtrisés", {}).get("rich_text", [])
                elem_revoir = props.get("Éléments à revoir", {}).get("rich_text", [])
                maitrise_txt = elem_maitrises[0]["text"]["content"] if elem_maitrises else ""
                revoir_txt = elem_revoir[0]["text"]["content"] if elem_revoir else ""

                lignes.append((titre_txt, maitrise_txt, revoir_txt))

        return lignes
    except Exception as e:
        print(f"❌ Erreur lors de la lecture de la base de données {database_id} : {e}")
        return []

def verifier_database_modifiee(client, database_id, depuis_quand=None):
    """
    Vérifie si une database Notion a été modifiée depuis une date donnée
    Retourne True s'il y a eu des modifications, False sinon
    """
    if not client or not depuis_quand:
        print(f"🆕 Première vérification de la database {database_id[-8:]}")
        return True
    
    try:
        # Récupérer toutes les entrées de la database
        results = client.databases.query(database_id=database_id)
        
        for row in results["results"]:
            # Vérifier la date de dernière modification
            last_edited_time = row.get("last_edited_time")
            if last_edited_time:
                date_modification = datetime.fromisoformat(
                    last_edited_time.replace("Z", "+00:00")
                ).astimezone(timezone.utc)
                
                if date_modification > depuis_quand:
                    print(f"🔄 Modification détectée dans database {database_id[-8:]} le {date_modification.strftime('%d/%m/%Y %H:%M')}")
                    return True
        
        print(f"✅ Aucune modification dans database {database_id[-8:]} depuis {depuis_quand.strftime('%d/%m/%Y %H:%M')}")
        return False
        
    except Exception as e:
        print(f"❌ Erreur vérification database {database_id} : {e}")
        # En cas d'erreur, on considère qu'il y a eu des modifications pour être sûr
        return True

# ----- Gestion des exports Excel -----
def lire_dernier_export_excel(type_planning):
    """
    Lit le timestamp du dernier export Excel (journalier ou previsionnel)
    type_planning: "journalier" ou "previsionnel"
    """
    fichier = f"last_export_excel_{type_planning}.txt"
    if not os.path.exists(fichier):
        return None
    try:
        with open(fichier, "r") as f:
            return datetime.fromisoformat(f.read().strip()).astimezone(timezone.utc)
    except:
        return None

def sauver_dernier_export_excel(type_planning):
    """
    Sauvegarde le timestamp du dernier export Excel
    type_planning: "journalier" ou "previsionnel"
    """
    try:
        fichier = f"last_export_excel_{type_planning}.txt"
        with open(fichier, "w") as f:
            f.write(datetime.now(timezone.utc).isoformat())
        print(f"✅ Timestamp sauvegardé pour Excel {type_planning}")
    except Exception as e:
        print(f"❌ Erreur sauvegarde timestamp Excel {type_planning} : {e}")