import openpyxl
import os
from datetime import datetime

def safe_write(sheet, row, col, value):
    """Écrit une valeur dans une cellule en tenant compte des cellules fusionnées"""
    try:
        cell = sheet.cell(row=row, column=col)
        
        # Vérifier si la cellule fait partie d'une plage fusionnée
        for merged in sheet.merged_cells.ranges:
            if cell.coordinate in merged:
                # Écrire dans la cellule de départ de la plage fusionnée
                cell = sheet.cell(row=merged.min_row, column=merged.min_col)
                break
        
        cell.value = value
        return True
    except Exception as e:
        print(f"⚠️ Erreur lors de l'écriture en ({row}, {col}) : {e}")
        return False


def remplir_excel(sheet, tasks, rows_mapping):
    """Remplit le fichier Excel avec les données des tâches"""
    if not tasks:
        print("⚠️ Aucune tâche à traiter")
        return False
    
    nombre_taches_traitees = 0
    
    for i, task in enumerate(tasks):
        if i >= len(rows_mapping):
            print(f"⚠️ Plus de tâches ({len(tasks)}) que de lignes disponibles ({len(rows_mapping)})")
            break
        
        row_info = rows_mapping[i]
        
        # Gérer les différents formats de task
        if len(task) >= 3:
            titre, maitrise, revoir = task[0], task[1], task[2]
        elif len(task) == 2:
            titre, maitrise, revoir = task[0], task[1], ""
        elif len(task) == 1:
            titre, maitrise, revoir = task[0], "", ""
        else:
            print(f"⚠️ Format de tâche invalide : {task}")
            continue
        
        # Traiter les lignes groupées (tuples) ou individuelles
        if isinstance(row_info, tuple):
            start, end = row_info
            # Écrire le titre sur la première ligne
            if safe_write(sheet, start, 3, titre):
                # Écrire maîtrise et revoir sur toutes les lignes du groupe
                for r in range(start, end + 1):
                    safe_write(sheet, r, 4, maitrise)
                    safe_write(sheet, r, 5, revoir)
                nombre_taches_traitees += 1
        else:
            # Ligne individuelle
            if (safe_write(sheet, row_info, 3, titre) and 
                safe_write(sheet, row_info, 4, maitrise) and 
                safe_write(sheet, row_info, 5, revoir)):
                nombre_taches_traitees += 1
    
    print(f"✅ {nombre_taches_traitees} tâches traitées sur {len(tasks)}")
    return nombre_taches_traitees > 0


def charger_excel(fichier):
    """Charge un fichier Excel et retourne le workbook et la feuille active"""
    try:
        if not os.path.exists(fichier):
            print(f"❌ Fichier Excel non trouvé : {fichier}")
            return None, None
        
        wb = openpyxl.load_workbook(fichier)
        sheet = wb.active
        
        print(f"✅ Fichier Excel chargé : {os.path.basename(fichier)}")
        print(f"   📋 Feuille active : {sheet.title}")
        print(f"   📊 Dimensions : {sheet.max_row} lignes x {sheet.max_column} colonnes")
        
        return wb, sheet
    except Exception as e:
        print(f"❌ Erreur lors du chargement de {fichier} : {e}")
        return None, None


def sauvegarder_excel(wb, chemin_sauvegarde):
    """Sauvegarde un workbook Excel"""
    try:
        # Créer le dossier parent si nécessaire
        dossier_parent = os.path.dirname(chemin_sauvegarde)
        if dossier_parent and not os.path.exists(dossier_parent):
            os.makedirs(dossier_parent, exist_ok=True)
        
        wb.save(chemin_sauvegarde)
        print(f"✅ Fichier sauvegardé : {os.path.basename(chemin_sauvegarde)}")
        return True
    except Exception as e:
        print(f"❌ Erreur lors de la sauvegarde : {e}")
        return False


def verifier_structure_excel(sheet, rows_mapping):
    """Vérifie que la structure du fichier Excel correspond au mapping"""
    try:
        print(f"🔍 Vérification de la structure Excel...")
        
        # Vérifier les colonnes attendues (3=Titre, 4=Maîtrise, 5=À revoir)
        colonnes_requises = [3, 4, 5]
        for col in colonnes_requises:
            if col > sheet.max_column:
                print(f"⚠️ Colonne {col} non disponible (max: {sheet.max_column})")
                return False
        
        # Vérifier les lignes dans le mapping
        lignes_utilisees = []
        for row_info in rows_mapping:
            if isinstance(row_info, tuple):
                start, end = row_info
                lignes_utilisees.extend(range(start, end + 1))
            else:
                lignes_utilisees.append(row_info)
        
        max_ligne_mapping = max(lignes_utilisees) if lignes_utilisees else 0
        if max_ligne_mapping > sheet.max_row:
            print(f"⚠️ Ligne {max_ligne_mapping} non disponible (max: {sheet.max_row})")
            return False
        
        print(f"✅ Structure Excel OK - Lignes à utiliser : {sorted(set(lignes_utilisees))}")
        return True
        
    except Exception as e:
        print(f"❌ Erreur lors de la vérification : {e}")
        return False


def creer_backup_excel(fichier_original):
    """Crée une sauvegarde du fichier Excel original"""
    try:
        if not os.path.exists(fichier_original):
            return False
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        nom_base = os.path.splitext(os.path.basename(fichier_original))[0]
        dossier = os.path.dirname(fichier_original)
        
        fichier_backup = os.path.join(dossier, f"{nom_base}_backup_{timestamp}.xlsx")
        
        wb = openpyxl.load_workbook(fichier_original)
        wb.save(fichier_backup)
        
        print(f"✅ Backup créé : {os.path.basename(fichier_backup)}")
        return fichier_backup
        
    except Exception as e:
        print(f"❌ Erreur lors de la création du backup : {e}")
        return False


def lister_feuilles_excel(fichier):
    """Liste toutes les feuilles d'un fichier Excel"""
    try:
        wb = openpyxl.load_workbook(fichier)
        feuilles = wb.sheetnames
        print(f"📋 Feuilles disponibles dans {os.path.basename(fichier)} :")
        for i, feuille in enumerate(feuilles, 1):
            print(f"   {i}. {feuille}")
        return feuilles
    except Exception as e:
        print(f"❌ Erreur lors de la lecture des feuilles : {e}")
        return []


def nettoyer_donnees_task(task):
    """Nettoie et normalise les données d'une tâche"""
    if not task:
        return ("", "", "")
    
    # Assurer qu'on a au moins 3 éléments
    task_list = list(task) if isinstance(task, (list, tuple)) else [task]
    while len(task_list) < 3:
        task_list.append("")
    
    # Nettoyer chaque élément
    titre = str(task_list[0]).strip() if task_list[0] else ""
    maitrise = str(task_list[1]).strip() if task_list[1] else ""
    revoir = str(task_list[2]).strip() if task_list[2] else ""
    
    return (titre, maitrise, revoir)