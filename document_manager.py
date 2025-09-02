
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os
from datetime import datetime

def creer_document_word_simple(contenu, chemin_fichier, titre=None):
    """Crée un document Word simple avec le contenu donné (version de base)"""
    try:
        doc = Document()
        
        if titre:
            doc.add_heading(titre, 0)
        
        for ligne in contenu.split("\n"):
            if ligne.strip():
                doc.add_paragraph(ligne)
            else:
                doc.add_paragraph()
        
        doc.save(chemin_fichier)
        print(f"✅ Document créé : {os.path.basename(chemin_fichier)}")
        return True
        
    except Exception as e:
        print(f"❌ Erreur création document {chemin_fichier}: {e}")
        return False

def creer_document_word_depuis_blocs_notion(blocs, chemin_fichier, titre_page=None):
    """
    Crée un document Word formaté à partir des blocs Notion
    Respecte la structure : titres, paragraphes, listes, tableaux, etc.
    """
    try:
        doc = Document()
        
        # Ajouter le titre principal du document
        if titre_page:
            titre_principal = f"Compte-rendu {titre_page.replace('_', ' ')} - {datetime.now().strftime('%d/%m/%Y')}"
            doc.add_heading(titre_principal, 0)
        
        # Traiter chaque bloc selon son type
        for bloc in blocs:
            ajouter_bloc_au_document(doc, bloc)
        
        # Sauvegarder
        doc.save(chemin_fichier)
        print(f"✅ Document Notion formaté créé : {os.path.basename(chemin_fichier)}")
        return True
        
    except Exception as e:
        print(f"❌ Erreur création document formaté {chemin_fichier}: {e}")
        return False

def ajouter_bloc_au_document(doc, bloc):
    """
    Ajoute un bloc Notion au document Word selon son type
    """
    try:
        type_bloc = bloc.get("type", "")
        
        # Extraire le texte du bloc
        texte = extraire_texte_du_bloc(bloc)
        
        # Si le bloc n'a pas de texte, passer au suivant
        if not texte and type_bloc not in ["divider", "image"]:
            return
        
        # Traitement selon le type de bloc
        if type_bloc == "heading_1":
            doc.add_heading(texte, level=1)
            
        elif type_bloc == "heading_2":
            doc.add_heading(texte, level=2)
            
        elif type_bloc == "heading_3":
            doc.add_heading(texte, level=3)
            
        elif type_bloc == "paragraph":
            if texte.strip():
                paragraph = doc.add_paragraph(texte)
                # Gérer le formatage riche si nécessaire
                appliquer_formatage_riche(paragraph, bloc)
            else:
                doc.add_paragraph()  # Ligne vide
                
        elif type_bloc == "bulleted_list_item":
            doc.add_paragraph(texte, style='List Bullet')
            
        elif type_bloc == "numbered_list_item":
            doc.add_paragraph(texte, style='List Number')
            
        elif type_bloc == "to_do":
            # Déterminer si la tâche est cochée
            checked = bloc.get("to_do", {}).get("checked", False)
            symbole = "☑" if checked else "☐"
            doc.add_paragraph(f"{symbole} {texte}")
            
        elif type_bloc == "quote":
            paragraph = doc.add_paragraph(texte)
            paragraph.style = 'Quote'
            
        elif type_bloc == "code":
            # Bloc de code
            paragraph = doc.add_paragraph(texte)
            # Appliquer un style monospace si disponible
            try:
                paragraph.style = 'No Spacing'
                run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
                run.font.name = 'Consolas'
                run.font.size = Inches(0.12)
            except:
                pass
                
        elif type_bloc == "callout":
            # Encadré/Callout
            paragraph = doc.add_paragraph(f"💡 {texte}")
            paragraph.style = 'Intense Quote'
            
        elif type_bloc == "toggle":
            # Toggle/Accordéon
            doc.add_paragraph(f"▼ {texte}", style='Heading 4')
            
        elif type_bloc == "divider":
            # Séparateur
            paragraph = doc.add_paragraph("─" * 50)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
        elif type_bloc == "table":
            ajouter_tableau_notion(doc, bloc)
            
        else:
            # Bloc non reconnu, traiter comme paragraphe
            if texte.strip():
                doc.add_paragraph(texte)
                
    except Exception as e:
        print(f"⚠️ Erreur traitement bloc {type_bloc}: {e}")
        # En cas d'erreur, ajouter le texte comme paragraphe simple
        if texte:
            doc.add_paragraph(texte)

def extraire_texte_du_bloc(bloc):
    """
    Extrait le texte d'un bloc Notion en fonction de son type
    """
    try:
        type_bloc = bloc.get("type", "")
        
        if type_bloc in ["paragraph", "heading_1", "heading_2", "heading_3", 
                        "bulleted_list_item", "numbered_list_item", "to_do", 
                        "quote", "callout", "toggle"]:
            
            rich_text = bloc.get(type_bloc, {}).get("rich_text", [])
            return "".join([
                text_obj.get("text", {}).get("content", "") 
                for text_obj in rich_text 
                if text_obj.get("type") == "text"
            ])
            
        elif type_bloc == "code":
            code_block = bloc.get("code", {})
            return code_block.get("rich_text", [{}])[0].get("text", {}).get("content", "")
            
        else:
            return ""
            
    except Exception as e:
        print(f"⚠️ Erreur extraction texte bloc: {e}")
        return ""

def appliquer_formatage_riche(paragraph, bloc):
    """
    Applique le formatage riche (gras, italique, etc.) à un paragraphe
    """
    try:
        type_bloc = bloc.get("type", "")
        rich_text = bloc.get(type_bloc, {}).get("rich_text", [])
        
        # Supprimer le texte existant du paragraphe
        paragraph.clear()
        
        for text_obj in rich_text:
            if text_obj.get("type") == "text":
                contenu = text_obj.get("text", {}).get("content", "")
                annotations = text_obj.get("annotations", {})
                
                run = paragraph.add_run(contenu)
                
                # Appliquer les annotations
                if annotations.get("bold", False):
                    run.bold = True
                if annotations.get("italic", False):
                    run.italic = True
                if annotations.get("underline", False):
                    run.underline = True
                if annotations.get("strikethrough", False):
                    run.font.strike = True
                if annotations.get("code", False):
                    run.font.name = 'Consolas'
                    
    except Exception as e:
        print(f"⚠️ Erreur formatage riche: {e}")

def ajouter_tableau_notion(doc, bloc_table):
    """
    Ajoute un tableau Notion au document Word
    """
    try:
        table_data = bloc_table.get("table", {})
        
        # Pour l'instant, ajouter un placeholder pour les tableaux
        # L'implémentation complète nécessiterait de récupérer les enfants du bloc table
        doc.add_paragraph("[TABLEAU]", style='Intense Quote')
        doc.add_paragraph("(Contenu du tableau à implémenter)")
        
    except Exception as e:
        print(f"⚠️ Erreur création tableau: {e}")

def export_notion_vers_word(client_notion, page_id, nom_page):
    """
    Exporte une page Notion vers Word avec formatage complet
    Compatible avec le workflow main.py
    """
    try:
        # Récupérer tous les blocs de la page
        blocs = recuperer_tous_blocs(client_notion, page_id)
        
        if not blocs:
            print(f"⚠️ Aucun bloc trouvé pour {nom_page}")
            return None
        
        # Générer le nom de fichier
        timestamp = datetime.now().strftime("%Y%m%d_%H%M")
        nom_fichier = f"CR_{nom_page}_{timestamp}.docx"
        chemin_fichier = os.path.join(COURS_DIR, nom_fichier)
        
        # Créer le document formaté
        if creer_document_word_depuis_blocs_notion(blocs, chemin_fichier, nom_page):
            return chemin_fichier
        else:
            return None
            
    except Exception as e:
        print(f"❌ Erreur export Notion vers Word: {e}")
        return None

def extraire_texte_depuis_docx(chemin_fichier):
    """
    Extrait le texte d'un document Word
    """
    try:
        doc = Document(chemin_fichier)
        return "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
    except Exception as e:
        print(f"❌ Erreur extraction texte Word: {e}")
        return ""

# Fonction de compatibilité avec l'ancien système
def creer_document_word(contenu, chemin_fichier, titre=None):
    """
    Fonction de compatibilité - utilise la version simple si le contenu est du texte
    ou la version formatée si ce sont des blocs Notion
    """
    if isinstance(contenu, list):
        # Si c'est une liste de blocs Notion
        return creer_document_word_depuis_blocs_notion(contenu, chemin_fichier, titre)
    else:
        # Si c'est du texte simple
        return creer_document_word_simple(contenu, chemin_fichier, titre)

# Import des fonctions du notion_manager si nécessaire
try:
    from notion_manager import recuperer_tous_blocs
    from config import COURS_DIR
except ImportError:
    print("⚠️ Import notion_manager ou config manquant")