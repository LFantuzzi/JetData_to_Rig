# Jet Grout Excel Sync Tool

Script Python per trasferire dati di geometria colonne Jet Grout da file di progetto a file macchina.

## Funzionalità

* Gestione blocchi multi-riga per colonna
* Calcolo automatico delle variations
* Supporto doppia unità (metri / piedi)
* Conversione automatica per PLC
* Preservazione formato file Excel macchina

## Requisiti

```bash
pip install pandas openpyxl
```

## Utilizzo

1. Inserire i file:

   * input (progetto)
   * destinazione (template macchina)

2. Configurare:

```python
INPUT_UNIT = "m"  # oppure "ft"
```

3. Eseguire:

```bash
python copia_jetgrout_input_to_machine.py
```

## Note

* Le coordinate non vengono convertite
* I dati macchina vengono scritti sia in metri che in piedi
* Gli ID vengono mantenuti a blocchi

## Autore

Gigi
