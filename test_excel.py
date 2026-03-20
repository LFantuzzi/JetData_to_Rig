import pandas as pd
from pathlib import Path

file_dest = Path("C0107_G_Incl-Prova.xlsx")
sheet_dest = "Sheet1"

print("Percorso:", file_dest.resolve())

df = pd.read_excel(file_dest, sheet_name=sheet_dest)

print("Shape:", df.shape)
print("Colonne:")
for c in df.columns:
    print(repr(c))

print(df.head())
