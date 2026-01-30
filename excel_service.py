import pandas as pd
from pathlib import Path

COLONNES_OBLIGATOIRES = ["ID", "Date", "Client", "Montant"]

def traiter_fichier_excel(chemin_entree):
    try:
        donnees = pd.read_excel(chemin_entree)
    except Exception:
        raise ValueError("Impossible de lire le fichier Excel")
    
    verifier_colonnes(donnees)
    donnees_nettoyees, erreurs = nettoyer_et_traiter(donnees)
    
    chemin_sortie = Path(chemin_entree).with_name("resultat.xlsx")
    exporter_excel(donnees_nettoyees, erreurs, chemin_sortie)
    
    return str(chemin_sortie)

def verifier_colonnes(donnees):
    colonnes_manquantes = [
        col for col in COLONNES_OBLIGATOIRES if col not in donnees.columns
    ]
    if colonnes_manquantes:
        raise ValueError(f"Colonnes manquantes dans le fichier : {colonnes_manquantes}")

def nettoyer_et_traiter(donnees):
    
    erreurs = []
    
    # Supprimer les lignes complètement vides
    donnees = donnees.dropna(how="all")
    
    # Supprimer les lignes où Client est manquant (ligne vraiment inutilisable)
    donnees = donnees.dropna(subset=["Client"])
    
    # Réinitialiser l'index pour avoir des numéros de ligne cohérents
    donnees = donnees.reset_index(drop=True)
    
    # Convertir la colonne ID en type object pour accepter du texte
    donnees["ID"] = donnees["ID"].astype(object)
    
    # Vérifier les ID manquants mais garder les lignes
    for index, ligne in donnees.iterrows():
        if pd.isna(ligne["ID"]):
            erreurs.append(f"Ligne {index + 2} : ID manquant")
            # Remplacer ID manquant par "INVALID" pour l'affichage
            donnees.at[index, "ID"] = "INVALID"
    
    # Conversion des dates Excel en datetime
    donnees["Date"] = pd.to_datetime(donnees["Date"], errors='coerce')
    
    # Créer colonne Erreur_Date pour les dates invalides ou manquantes
    donnees["Erreur_Date"] = ""
    for index, ligne in donnees.iterrows():
        if pd.isna(ligne["Date"]):
            donnees.at[index, "Erreur_Date"] = "Date invalide"
            erreurs.append(f"Ligne {index + 2} : Date invalide ou manquante")
    
    # Convertir Montant en numérique (remplacer None/invalide par 0)
    donnees["Montant"] = pd.to_numeric(donnees["Montant"], errors="coerce").fillna(0)
    
    # Signaler les montants manquants
    for index, ligne in donnees.iterrows():
        if ligne["Montant"] == 0:
            erreurs.append(f"Ligne {index + 2} : Montant manquant ou invalide (mis à 0)")
    
    # Calcul Montant TTC (20% de TVA)
    donnees["Montant_TTC"] = donnees["Montant"] * 1.20
    
    return donnees, erreurs

def exporter_excel(donnees, erreurs, chemin_sortie):
    
    from openpyxl.styles import numbers
    
    # Convertir les dates en format date uniquement (sans heure)
    if "Date" in donnees.columns:
        donnees["Date"] = donnees["Date"].dt.date
    
    with pd.ExcelWriter(chemin_sortie, engine="openpyxl") as writer:
        donnees.to_excel(writer, sheet_name="Resultat", index=False)
        
        worksheet = writer.sheets["Resultat"]
        
        # Trouver l'index de la colonne Date
        date_col_idx = None
        for idx, col_name in enumerate(donnees.columns, start=1):
            if col_name == "Date":
                date_col_idx = idx
                break
        
        # Appliquer le format de date à la colonne Date
        if date_col_idx:
            for row in range(2, len(donnees) + 2):  # Commence à la ligne 2 (après l'en-tête)
                cell = worksheet.cell(row=row, column=date_col_idx)
                if cell.value:
                    cell.number_format = 'YYYY-MM-DD'
        
        # Ajuster automatiquement la largeur des colonnes
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            
            adjusted_width = (max_length + 2)
            worksheet.column_dimensions[column_letter].width = adjusted_width
        
        # Ajouter feuille d'erreurs si nécessaire
        if erreurs:
            df_erreurs = pd.DataFrame(erreurs, columns=["Erreurs détectées"])
            df_erreurs.to_excel(writer, sheet_name="Erreurs", index=False)