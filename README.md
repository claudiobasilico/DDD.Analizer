# DDD Analyzer

Legge file `.ddd` di download carta conducente (tachigrafo digitale) e genera un report Excel con analisi EU Reg. 561/2006.

## Dipendenze

```
Python >= 3.9
pip install pandas openpyxl
```

Nessuna dipendenza esterna per il parsing DDD: il modulo `ddd_reader.py` è un parser binario nativo.

## Utilizzo

```
python main.py [cartella] [output.xlsx] [--tz FUSO_ORARIO]
```

Se `cartella` e `output` sono omessi, vengono letti da `config.ini`.

### Esempi

```bash
# Usa config.ini
python main.py

# Cartella esplicita
python main.py "Z:\Dati\DDD" "Z:\Output\report.xlsx"

# Fuso orario diverso
python main.py "Z:\Dati\DDD" "Z:\Output\report.xlsx" --tz Europe/Zurich
```

## config.ini

```ini
[paths]
input =
    Z:\Documenti\Amministrazione\Sirio CH\Dati\20260316 (Controllo Polizia)
output = Z:\Documenti\Amministrazione\Sirio CH\Output\orari_driver.xlsx

[settings]
tz = Europe/Rome
```

La cartella di output viene creata automaticamente se non esiste.

## Output Excel

Il file contiene tre fogli:

### Dati
Riga per riga, un giorno per conducente. Colori:
- **Giallo** — guida tra 9h e 10h (limite ordinario EU superato)
- **Rosso** — guida oltre 10h (limite assoluto EU superato)

Colonne: Driver, Date, Daily Drive, Work, Availability, Total work time, Note, Source File

### Riepilogo
Totali mensili per conducente + riga TOTALE GENERALE.

### Analisi Settimanale
Metriche settimanali EU Reg. 561/2006 (lunedì–domenica):

| Colonna | Soglia |
|---|---|
| Guida sett. | ≤ 56h — **verde OK / rosso SUPERA** |
| Guida 2-sett. | ≤ 90h — **verde OK / rosso SUPERA** |
| Gg >9h | Giorni con guida tra 9h e 10h |
| Gg >10h | Giorni con guida oltre 10h (max 2/settimana) |
| Max giorn. | Massimo giornaliero della settimana |
| Media giorn. | Media giornaliera della settimana |

## Gestione file multipli / sovrapposizioni

Se più file `.ddd` coprono lo stesso conducente e la stessa data (es. download successivi della stessa carta), viene stampato un avviso e si mantiene il record con `total_sec` maggiore (dato più completo).

## Formato DDD

Il parser `ddd_reader.py` implementa il sottoinsieme di EU Reg. 3821/85 / 2016/799 necessario per:

- **Tag 0x0520** — EF_Identification: nome e cognome conducente (ISO 8859-1)
- **Tag 0x0504** — EF_Driver_Activity_Data: buffer circolare di record giornalieri

Struttura TLV: `TAG (2 byte BE) | CRYPT_FLAG (1 byte) | LENGTH (2 byte BE) | VALUE`

Il buffer circolare viene letto correttamente in tutti e tre i casi:
1. **Non ciclato** (`ptr_oldest == 0`): lettura lineare da 0
2. **Ciclato** (`ptr_oldest > 0`, `ptr_newest < ptr_oldest`): `[ptr_oldest..fine]` + `[0..ptr_oldest)`
3. **Parzialmente usato** (`ptr_oldest > 0`, `ptr_newest ≥ ptr_oldest`): `[ptr_oldest..fine]`

ActivityChangeInfo (2 byte big-endian):

```
bit 15    : slot (0=conducente, 1=co-conducente)
bit 14    : crew status
bit 13    : card inserted
bit 12-11 : activity (0=REST, 1=AVAILABILITY, 2=WORK, 3=DRIVING)
bit 10-0  : time_min (minuti dalla mezzanotte, 0–1439)
```

## Limiti EU Reg. 561/2006

| Parametro | Limite |
|---|---|
| Guida giornaliera ordinaria | 9h |
| Guida giornaliera estesa (max 2×/settimana) | 10h |
| Guida settimanale | 56h |
| Guida bisettimanale | 90h |

## Test

```bash
pip install pytest
pytest tests/ -v
```
