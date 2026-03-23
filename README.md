# Jet Grout Excel Sync Tool

Script Python per trasferire dati di geometria colonne Jet Grout da file di progetto a file macchina.

## Funzionalità

* Gestione blocchi multi-riga per colonna
* Calcolo automatico delle variations
* Calcolo automatico delle profondità lungo asse
* Supporto doppia unità (metri / piedi)
* Conversione automatica per PLC
* Preservazione formato file Excel macchina

## Requisiti

```bash
pip install pandas openpyxl
```

## Utilizzo

### 1. Configurazione

Modificare il file `config.ini`:

```ini
[paths]
input_file = C0107_G_Input-Prova.xlsx
dest_file = C0107_G_Incl-Prova.xlsx
output_file = C0107_G_Incl-Prova_compilato.xlsx

[settings]
input_unit = m
sheet_input = Col_Data
sheet_dest = Sheet1
header_row_input = 1
debug_headers = false
```

### 2. Esecuzione

```bash
python JetData_sync.py
```

### 3. Configurazione alternativa

È possibile usare un file di configurazione diverso:

```bash
python JetData_sync.py --config config_test.ini
```

## Note

* Le coordinate non vengono convertite
* I dati macchina vengono scritti sia in metri che in piedi
* Gli ID vengono mantenuti a blocchi
* Le profondità vengono calcolate automaticamente dai dati geometrici

## Struttura progetto

```
JetData_to_Rig/
├── JetData_sync.py
├── config.ini
├── README.md
├── requirements.txt
└── .gitignore
```

## Autore

Gigi
