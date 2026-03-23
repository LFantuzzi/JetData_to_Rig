import argparse
import configparser
import sys
from math import cos, radians
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

# ============================================================
# COSTANTI
# ============================================================
FT_TO_M = 0.3048
M_TO_FT = 1 / FT_TO_M


def calc_depth_along_axis(gse, elevation, vert_ang_deg):
    """
    Calcola la profondità lungo l'asse di perforazione
    a partire dalla differenza verticale e dall'angolo
    di inclinazione dalla verticale.
    """
    return (gse - elevation) / cos(radians(vert_ang_deg))


def parse_args():
    parser = argparse.ArgumentParser(
        description="Trasferisce i dati Jet Grout da file Excel di input a file Excel macchina."
    )

    parser.add_argument(
        "--config",
        default="config.ini",
        help="Percorso del file di configurazione (default: config.ini)"
    )

    return parser.parse_args()


import sys

def get_base_path():
    """
    Restituisce il path base sia in modalità script che exe
    """
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent
    return Path(__file__).parent


def load_config(config_name):
    base_path = get_base_path()
    config_path = base_path / config_name

    config = configparser.ConfigParser()
    read_files = config.read(config_path)

    if not read_files:
        raise FileNotFoundError(f"File di configurazione non trovato: {config_path}")

    return config


args = parse_args()
config = load_config(args.config)

FILE_INPUT = Path(config["paths"]["input_file"])
FILE_DEST = Path(config["paths"]["dest_file"])

output_file_str = config["paths"].get("output_file", "").strip()
if output_file_str:
    FILE_OUTPUT = Path(output_file_str)
else:
    FILE_OUTPUT = FILE_DEST.with_name(FILE_DEST.stem + "_compilato.xlsx")

SHEET_INPUT = config["settings"].get("sheet_input", "Col_Data")
SHEET_DEST = config["settings"].get("sheet_dest", "Sheet1")
HEADER_ROW_INPUT_PANDAS = config["settings"].getint("header_row_input", 1)
INPUT_UNIT = config["settings"].get("input_unit", "m").strip().lower()
DEBUG_HEADERS = config["settings"].getboolean("debug_headers", False)

if INPUT_UNIT not in ("m", "ft"):
    raise ValueError("Nel file config, 'input_unit' deve essere 'm' oppure 'ft'")

if not FILE_INPUT.exists():
    raise FileNotFoundError(f"File input non trovato: {FILE_INPUT}")

if not FILE_DEST.exists():
    raise FileNotFoundError(f"File destinazione non trovato: {FILE_DEST}")

print("File input :", FILE_INPUT.resolve())
print("File dest  :", FILE_DEST.resolve())
print("File output:", FILE_OUTPUT.resolve())
print("Unità input:", INPUT_UNIT)
print("Foglio input:", SHEET_INPUT)
print("Foglio dest :", SHEET_DEST)

# ============================================================
# LETTURA FILE INPUT
# ============================================================
df_in = pd.read_excel(FILE_INPUT, sheet_name=SHEET_INPUT, header=HEADER_ROW_INPUT_PANDAS)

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

# ============================================================
# PROFONDITÀ CALCOLATE LUNGO ASSE
# ============================================================
df_in["Depth_TOP_calc"] = df_in.apply(
    lambda r: calc_depth_along_axis(r["GSE"], r["TOP_El"], r["VertAng"]),
    axis=1
)

df_in["Depth_BOT_calc"] = df_in.apply(
    lambda r: calc_depth_along_axis(r["GSE"], r["BOT_El"], r["VertAng"]),
    axis=1
)

print("\n--- Controllo profondità calcolate vs input ---")
print(
    df_in[
        [
            "ID_NUM",
            "Depth_TOP", "Depth_TOP_calc",
            "Depth_BOT", "Depth_BOT_calc"
        ]
    ]
)

# ============================================================
# DIFFERENZE (CONTROLLO QUALITÀ)
# ============================================================
df_in["diff_TOP"] = df_in["Depth_TOP_calc"] - df_in["Depth_TOP"]
df_in["diff_BOT"] = df_in["Depth_BOT_calc"] - df_in["Depth_BOT"]

print("\n--- Differenze (calc - input) ---")
print(df_in[["ID_NUM", "diff_TOP", "diff_BOT"]])

TOL = 1e-6
if (df_in["diff_TOP"].abs() > TOL).any() or (df_in["diff_BOT"].abs() > TOL).any():
    print("\n⚠️ ATTENZIONE: differenze significative nelle profondità calcolate!")
else:
    print("\n✔ Profondità calcolate coerenti con i valori del file input")

# ============================================================
# PROFONDITÀ USATE DALLO SCRIPT
# ============================================================
# Profondità totale della colonna = max(Depth_BOT_calc) per ogni ID
df_in["Depth_BOT_TOTAL"] = df_in.groupby("ID_key")["Depth_BOT_calc"].transform("max")

# Profondità del tratto
df_in["Depth_BOT_START"] = df_in["Depth_BOT_calc"]

# ============================================================
# MINI CONTROLLO UTILE
# ============================================================
print("\n--- Controllo blocchi colonne ---")
print(df_in[["ID_NUM", "ID_key", "block_rows", "variations"]])


# ============================================================
# PREPARAZIONE VALORI IN m E ft PER LE COLONNE OPERATIVE
# ============================================================
if INPUT_UNIT == "m":
    print("✔ Input progetto in metri")

    df_in["Diam_m"] = df_in["Diam"]
    df_in["Diam_ft"] = df_in["Diam"] * M_TO_FT

    df_in["Depth_TOP_m"] = df_in["Depth_TOP_calc"]
    df_in["Depth_TOP_ft"] = df_in["Depth_TOP_calc"] * M_TO_FT

    df_in["Depth_BOT_START_m"] = df_in["Depth_BOT_START"]
    df_in["Depth_BOT_START_ft"] = df_in["Depth_BOT_START"] * M_TO_FT

    df_in["Depth_BOT_TOTAL_m"] = df_in["Depth_BOT_TOTAL"]
    df_in["Depth_BOT_TOTAL_ft"] = df_in["Depth_BOT_TOTAL"] * M_TO_FT

elif INPUT_UNIT == "ft":
    print("✔ Input progetto in piedi")

    df_in["Diam_ft"] = df_in["Diam"]
    df_in["Diam_m"] = df_in["Diam"] * FT_TO_M

    # USA SEMPRE LE CALCOLATE
    df_in["Depth_TOP_ft"] = df_in["Depth_TOP_calc"]
    df_in["Depth_TOP_m"] = df_in["Depth_TOP_calc"] * FT_TO_M

    df_in["Depth_BOT_START_ft"] = df_in["Depth_BOT_START"]
    df_in["Depth_BOT_START_m"] = df_in["Depth_BOT_START"] * FT_TO_M

    df_in["Depth_BOT_TOTAL_ft"] = df_in["Depth_BOT_TOTAL"]
    df_in["Depth_BOT_TOTAL_m"] = df_in["Depth_BOT_TOTAL"] * FT_TO_M

else:
    raise ValueError("INPUT_UNIT deve essere 'm' oppure 'ft'")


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
try:
    wb.save(FILE_OUTPUT)
    print(f"\nCreato: {FILE_OUTPUT.resolve()}")

except PermissionError:
    print("\n⚠️ ERRORE: impossibile salvare il file.")
    print("Probabile causa: il file Excel è aperto.")
    print("👉 Chiudere il file e riprovare.")
    input("\nPremere INVIO per uscire...")
    sys.exit(1)
