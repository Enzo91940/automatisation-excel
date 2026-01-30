import tkinter as tk
from tkinter import filedialog, messagebox
from excel_service import traiter_fichier_excel

def lancer_application():
    fenetre = tk.Tk()
    fenetre.title("Automatisation Excel")
    fenetre.geometry("520x320")
    fenetre.resizable(False, False)
    
    chemin_fichier = tk.StringVar()
    message_statut = tk.StringVar(value="Sélectionnez un fichier Excel")
    
    def selectionner_fichier():
        chemin = filedialog.askopenfilename(
            filetypes=[("Fichiers Excel", "*.xlsx")]
        )
        if chemin:
            chemin_fichier.set(chemin)
            message_statut.set("Fichier sélectionné")
    
    def lancer_traitement():
        if not chemin_fichier.get():
            messagebox.showerror(
                "Erreur",
                "Aucun fichier Excel sélectionné"
            )
            return
        
        message_statut.set("Traitement en cours...")
        fenetre.update_idletasks()
        
        try:
            chemin_sortie = traiter_fichier_excel(chemin_fichier.get())
            message_statut.set("Traitement terminé avec succès")
            messagebox.showinfo(
                "Succès",
                f"Fichier généré :\n{chemin_sortie}"
            )
        except Exception as erreur:
            message_statut.set("Erreur lors du traitement")
            messagebox.showerror("Erreur", str(erreur))
    
    tk.Button(
        fenetre,
        text="Importer un fichier Excel",
        width=30,
        command=selectionner_fichier
    ).pack(pady=10)
    
    tk.Label(
        fenetre,
        textvariable=chemin_fichier,
        wraplength=480
    ).pack(pady=5)
    
    tk.Button(
        fenetre,
        text="Lancer le traitement",
        width=30,
        command=lancer_traitement
    ).pack(pady=15)
    
    tk.Label(
        fenetre,
        textvariable=message_statut,
        fg="blue"
    ).pack(pady=10)
    
    fenetre.mainloop()