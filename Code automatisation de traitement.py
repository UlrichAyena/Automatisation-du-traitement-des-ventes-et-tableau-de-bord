"""
Script d'automatisation du traitement des ventes.

Ce script :
1. Charge tous les fichiers Excel du dossier "ventes/" (un fichier par mois)
2. Nettoie les données (doublons, valeurs manquantes, types de colonnes)
3. Calcule des indicateurs clés par mois (ventes totales, nb clients, panier moyen...)
4. Exporte un rapport détaillé + une synthèse dans "rapport_final.xlsx"
"""

import pandas as pd
import os
import glob

# ----------------------------------------------------------------------
# 1. Chargement des fichiers
# ----------------------------------------------------------------------

DOSSIER_VENTES = "ventes"
FICHIER_SORTIE = "rapport_final.xlsx"

fichiers = glob.glob(os.path.join(DOSSIER_VENTES, "*.xlsx"))

if not fichiers:
    raise FileNotFoundError(
        f"Aucun fichier .xlsx trouvé dans le dossier '{DOSSIER_VENTES}/'."
    )

print(f"{len(fichiers)} fichier(s) trouvé(s) :")
for f in fichiers:
    print(f"  - {f}")

df_total = pd.concat(
    [pd.read_excel(f) for f in fichiers],
    ignore_index=True,
)

print(f"\nTotal avant nettoyage : {len(df_total)} lignes")

# ----------------------------------------------------------------------
# 2. Nettoyer et préparer les données
# ----------------------------------------------------------------------

# Types de colonnes
df_total["Date"] = pd.to_datetime(df_total["Date"], errors="coerce")

# Supprimer les lignes sans date exploitable
df_total = df_total.dropna(subset=["Date"])

# Supprimer les doublons stricts (même vente répétée dans un fichier)
avant = len(df_total)
df_total = df_total.drop_duplicates()
print(f"Doublons supprimés : {avant - len(df_total)}")

# Gérer les montants manquants : on les exclut du calcul mais on garde une trace
lignes_montant_manquant = df_total["Montant"].isna().sum()
if lignes_montant_manquant:
    print(f"Lignes avec montant manquant (exclues des totaux) : {lignes_montant_manquant}")
df_total = df_total.dropna(subset=["Montant"])

# Colonne "Mois" au format période (ex: 2025-01)
df_total["Mois"] = df_total["Date"].dt.to_period("M")

print(f"Total après nettoyage : {len(df_total)} lignes")

# ----------------------------------------------------------------------
# 3. Calculer les indicateurs clés
# ----------------------------------------------------------------------

rapport = (
    df_total.groupby("Mois")
    .agg(
        Ventes_totales=("Montant", "sum"),
        Nb_commandes=("Montant", "count"),
        Nb_clients=("Client", "nunique"),
        Panier_moyen=("Montant", "mean"),
    )
    .reset_index()
)

rapport["Ventes_totales"] = rapport["Ventes_totales"].round(2)
rapport["Panier_moyen"] = rapport["Panier_moyen"].round(2)

# Convertir la période en texte pour un export Excel propre
rapport["Mois"] = rapport["Mois"].astype(str)
df_total_export = df_total.copy()
df_total_export["Mois"] = df_total_export["Mois"].astype(str)

print("\nSynthèse mensuelle :")
print(rapport.to_string(index=False))

# ----------------------------------------------------------------------
# 4. Exporter le rapport détaillé
# ----------------------------------------------------------------------

with pd.ExcelWriter(FICHIER_SORTIE, engine="openpyxl") as writer:
    df_total_export.to_excel(writer, sheet_name="Toutes les ventes", index=False)
    rapport.to_excel(writer, sheet_name="Synthèse", index=False)

print(f"\nRapport exporté avec succès : {FICHIER_SORTIE}")
