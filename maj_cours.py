"""Met à jour les cours (actuel, veille, 6 mois) dans tableau_bots_bourse.xlsx."""
import sys
import pandas as pd
import yfinance as yf
from openpyxl import load_workbook

FICHIER = "tableau_bots_bourse.xlsx"

wb = load_workbook(FICHIER)
ws = wb["2-Fluctuations"]
lignes = {ws.cell(r, 1).value: r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value}

data = yf.download(list(lignes), period="1y", auto_adjust=False, progress=False)
if data.empty:
    sys.exit("Aucune donnée reçue : fichier laissé tel quel.")
cloture = data["Close"]

ws["G1"] = "Date du cours"
ws["G1"]._style = ws["F1"]._style
ws.column_dimensions["G"].width = 16
manquants = []
for symbole, r in lignes.items():
    s = cloture[symbole].dropna() if symbole in cloture else pd.Series(dtype=float)
    ancien = s[s.index <= s.index[-1] - pd.DateOffset(months=6)] if len(s) else s
    if len(s) < 2 or ancien.empty:
        manquants.append(symbole)
        valeurs = [None, None, None, None]   # mieux vide que périmé
    else:
        valeurs = [float(s.iloc[-1]), float(s.iloc[-2]), float(ancien.iloc[-1]), s.index[-1].date()]
    for col, v in zip((2, 3, 4, 7), valeurs):
        ws.cell(r, col).value = v
    ws.cell(r, 7).number_format = "yyyy-mm-dd"

if len(manquants) > len(lignes) / 2:
    sys.exit(f"Trop de symboles sans données ({len(manquants)}) : fichier non modifié.")
wb.save(FICHIER)
print(f"{len(lignes) - len(manquants)} compagnies mises à jour.")
if manquants:
    print("Sans données :", ", ".join(manquants))
