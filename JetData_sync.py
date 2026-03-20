from openpyxl import load_workbook
import pandas as pd
from pathlib import Path

# ============================================================
# CONFIGURAZIONE
# ============================================================
FILE_INPUT = Path("C0107_G_Input-Prova.xlsx")
FILE_DEST = Path("C0107_G_Incl-Prova.xlsx")
FILE_OUTPUT = Path("C0107_G_Incl-Prova_compilato.xlsx")

SHEET_INPUT = "Col_Data"
SHEET_DEST = "Sheet1"

# Nel file input l'intestazione vera è alla riga 2 di Excel
HEADER_ROW_INPUT_PANDAS = 1

# Unità del progetto/input: "m" oppure "ft"
INPUT_UNIT = "m"

DEBUG_HEADERS = True

FT_TO_M = 0.3048
M_TO_FT = 1 / FT_TO_M

# ============================================================
# LETTURA FILE INPUT
# ============================================================
df_in = pd.read_excel(FILE_INPUT, sheet_name=SHEET_INPUT, header=HEADER_ROW_INPUT_PANDAS)

print("File input:", FILE_INPUT.resolve())
print("Shape input:", df_in.shape)
print("Colonne input:", list(df_in.columns))

# ============================================================
# PREPARAZIONE DATI INPUT
# ============================================================
# Salvo l'ID grezzo per mantenere il pattern:
# prima riga del blocco con ID, righe successive vuote
df_in["ID_NUM_raw"] = df_in["ID_NUM"]

# Chiave colonna: propaga l'ID sulle righe del blocco
df_in["ID_key"] = df_in["ID_NUM"].ffill()

# Tengo solo le righe che appartengono davvero a una colonna
valid_mask = df_in["ID_key"].notna()

# Numero righe del blocco per ogni ID
df_in.loc[valid_mask, "block_rows"] = (
    df_in.loc[valid_mask].groupby("ID_key")["ID_key"].transform("count")
)

# Variations = numero righe del blocco - 1
df_in["variations"] = df_in["block_rows"] - 1

# Pulizia tipo dati
df_in["block_rows"] = df_in["block_rows"].fillna(0).astype(int)
df_in["variations"] = df_in["variations"].fillna(0).astype(int)

# Ripeto le coordinate su tutte le righe del blocco
df_in["East_fill"] = df_in["East"].ffill()
df_in["North_fill"] = df_in["North"].ffill()

# Profondità totale della colonna = max(Depth_BOT) per ogni ID
df_in["Depth_BOT_TOTAL"] = df_in.groupby("ID_key")["Depth_BOT"].transform("max")

# Profondità del tratto
df_in["Depth_BOT_START"] = df_in["Depth_BOT"]

# ============================================================
# PREPARAZIONE VALORI IN m E ft PER LE COLONNE OPERATIVE
# ============================================================
if INPUT_UNIT == "m":
    print("✔ Input progetto in metri")

    df_in["Diam_m"] = df_in["Diam"]
    df_in["Diam_ft"] = df_in["Diam"] * M_TO_FT

    df_in["Depth_TOP_m"] = df_in["Depth_TOP"]
    df_in["Depth_TOP_ft"] = df_in["Depth_TOP"] * M_TO_FT

    df_in["Depth_BOT_START_m"] = df_in["Depth_BOT_START"]
    df_in["Depth_BOT_START_ft"] = df_in["Depth_BOT_START"] * M_TO_FT

    df_in["Depth_BOT_TOTAL_m"] = df_in["Depth_BOT_TOTAL"]
    df_in["Depth_BOT_TOTAL_ft"] = df_in["Depth_BOT_TOTAL"] * M_TO_FT

elif INPUT_UNIT == "ft":
    print("✔ Input progetto in piedi")

    df_in["Diam_ft"] = df_in["Diam"]
    df_in["Diam_m"] = df_in["Diam"] * FT_TO_M

    df_in["Depth_TOP_ft"] = df_in["Depth_TOP"]
    df_in["Depth_TOP_m"] = df_in["Depth_TOP"] * FT_TO_M

    df_in["Depth_BOT_START_ft"] = df_in["Depth_BOT_START"]
    df_in["Depth_BOT_START_m"] = df_in["Depth_BOT_START"] * FT_TO_M

    df_in["Depth_BOT_TOTAL_ft"] = df_in["Depth_BOT_TOTAL"]
    df_in["Depth_BOT_TOTAL_m"] = df_in["Depth_BOT_TOTAL"] * FT_TO_M

else:
    raise ValueError("INPUT_UNIT deve essere 'm' oppure 'ft'")

# ============================================================
# MINI CONTROLLO UTILE
# ============================================================
print("\n--- Controllo blocchi colonne ---")
print(df_in[["ID_NUM", "ID_key", "block_rows", "variations"]])

# ============================================================
# COLONNE DA COPIARE
# ============================================================
src_cols = [
    "ID_NUM_raw",
    "East_fill", "North_fill",
    "TOP_El", "BOT_El", "GSE",
    "DipDir", "VertAng",
    "variations",
    "Diam_m", "Diam_ft",
    "Depth_TOP_m", "Depth_TOP_ft",
    "Depth_BOT_START_m", "Depth_BOT_START_ft",
    "Depth_BOT_TOTAL_m", "Depth_BOT_TOTAL_ft",
]
df_src = df_in[src_cols].copy()

# ============================================================
# APERTURA FILE DESTINAZIONE
# ============================================================
wb = load_workbook(FILE_DEST)
ws = wb[SHEET_DEST]

if DEBUG_HEADERS:
    print("\n--- Intestazioni file destinazione ---")
    for col in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=col).value
        print(col, repr(v))

# Costruisco dizionario intestazione -> colonna Excel
header_row = 1
header_to_col = {}
for col in range(1, ws.max_column + 1):
    header_value = ws.cell(row=header_row, column=col).value
    header_to_col[header_value] = col

# Verifica intestazioni richieste
required_dest_headers = [
    "Name ID",
    "East",
    "North",
    "Diameter variations",
    "F variations",
    "GSE",
    "TOP Elevation",
    "BOTTOM Elevation",
    "Vertical\nAngle",
    "Dip\nDirection",
    "Diameter\n[m]",
    "Drilling Depth\n[m]",
    "Jet Grout Depth END\n[m]",
    "Jet Grout Depth START\n[m]",
    "Diameter\n[ft]",
    "Drilling Depth\n[ft]",
    "Jet Grout Depth END\n[ft]",
    "Jet Grout Depth START\n[ft]",
]

missing = [h for h in required_dest_headers if h not in header_to_col]
if missing:
    raise ValueError(f"Nel file destinazione mancano queste intestazioni: {missing}")

# ============================================================
# CONTROLLO RIGHE DISPONIBILI
# ============================================================
excel_first_data_row = 2
n_rows_to_write = len(df_src)
available_rows = ws.max_row - 1

print("Righe da scrivere:", n_rows_to_write)
print("Righe disponibili nel template:", available_rows)

if available_rows < n_rows_to_write:
    raise ValueError(
        f"Il file destinazione ha solo {available_rows} righe dati disponibili, "
        f"ma ne servono {n_rows_to_write}."
    )

# ============================================================
# SCRITTURA VALORI
# ============================================================
for i, row in df_src.iterrows():
    excel_row = excel_first_data_row + i

    # Name ID: solo sulla prima riga del blocco; nelle successive vuoto
    name_id_value = row["ID_NUM_raw"]
    if pd.isna(name_id_value):
        name_id_value = ""
    ws.cell(excel_row, header_to_col["Name ID"]).value = name_id_value

    # Campi senza trasformazione
    ws.cell(excel_row, header_to_col["East"]).value = row["East_fill"]
    ws.cell(excel_row, header_to_col["North"]).value = row["North_fill"]
    ws.cell(excel_row, header_to_col["Diameter variations"]).value = row["variations"]
    ws.cell(excel_row, header_to_col["F variations"]).value = row["variations"]
    ws.cell(excel_row, header_to_col["GSE"]).value = row["GSE"]
    ws.cell(excel_row, header_to_col["TOP Elevation"]).value = row["TOP_El"]
    ws.cell(excel_row, header_to_col["BOTTOM Elevation"]).value = row["BOT_El"]
    ws.cell(excel_row, header_to_col["Vertical\nAngle"]).value = row["VertAng"]
    ws.cell(excel_row, header_to_col["Dip\nDirection"]).value = row["DipDir"]

    # Campi con doppia unità
    ws.cell(excel_row, header_to_col["Diameter\n[m]"]).value = row["Diam_m"]
    ws.cell(excel_row, header_to_col["Diameter\n[ft]"]).value = row["Diam_ft"]

    ws.cell(excel_row, header_to_col["Drilling Depth\n[m]"]).value = row["Depth_BOT_TOTAL_m"]
    ws.cell(excel_row, header_to_col["Drilling Depth\n[ft]"]).value = row["Depth_BOT_TOTAL_ft"]

    ws.cell(excel_row, header_to_col["Jet Grout Depth END\n[m]"]).value = row["Depth_TOP_m"]
    ws.cell(excel_row, header_to_col["Jet Grout Depth END\n[ft]"]).value = row["Depth_TOP_ft"]

    ws.cell(excel_row, header_to_col["Jet Grout Depth START\n[m]"]).value = row["Depth_BOT_START_m"]
    ws.cell(excel_row, header_to_col["Jet Grout Depth START\n[ft]"]).value = row["Depth_BOT_START_ft"]

# ============================================================
# SALVATAGGIO
# ============================================================
wb.save(FILE_OUTPUT)

print(f"\nCreato: {FILE_OUTPUT.resolve()}")
