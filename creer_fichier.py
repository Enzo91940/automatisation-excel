import pandas as pd

donnees = {
    "ID": [1, 2, None, 4, 5, None],
    "Date": ["2024-01-10", "2024-01-12", "2024-01-15", "abc", "2024-01-20", None],
    "Client": ["Client A", "Client B", "Client C", "Client D", "Client E", None],
    "Montant": [100, None, 300, 200, 150, None],
}

df = pd.DataFrame(donnees)
df.to_excel("test_application.xlsx", index=False)
print("Fichier test_application.xlsx créé")