# DDD Analyzer

Legge file `.ddd` di download carta conducente (tachigrafo digitale) e genera un report Excel con analisi EU Reg. 561/2006.

## Dipendenze

```
Python >= 3.9
pip install pandas openpyxl flask
```

Nessuna dipendenza esterna per il parsing DDD: il modulo `ddd_reader.py` è un parser binario nativo.

## Interfaccia Web

```bash
python app.py
```

Apre `http://localhost:5006` (raggiungibile anche da altri host nella LAN su porta 5006).

Flusso operativo:

1. **Cartella** — inserisci il percorso della cartella con i file `.ddd` (pre-caricato da `config.ini` se configurato)
2. **Scansiona** — rileva in pochi secondi: numero di file, intervallo date disponibile, lista conducenti (lettura veloce: solo header record, nessuna decodifica attività)
3. **Periodo** — seleziona data inizio / fine; i record fuori range vengono scartati in fase di elaborazione
4. **Conducente** — combo box popolata dalla scansione; lascia "Tutti" per includere tutti i conducenti
5. **Genera Report** — produce l'Excel e lo propone per il download diretto dal browser (oppure lo salva nel percorso specificato nel campo Output)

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

Il file contiene **cinque fogli**:

### 1 — Dati
Riga per riga, un giorno per conducente. Colori:
- **Giallo** — guida tra 9h e 10h (limite ordinario EU superato)
- **Rosso** — guida oltre 10h (limite assoluto EU superato)

Colonne: Driver, Date, Daily Drive, Work, Availability, Total work time, Note, Source File

### 2 — Riepilogo
Totali mensili per conducente + riga TOTALE GENERALE.

### 3 — Analisi Settimanale
Conformità EU Reg. 561/2006 (settimana lunedì–domenica):

| Colonna | Soglia |
|---|---|
| Guida sett. | ≤ 56h — **verde OK / rosso SUPERA** |
| Guida 2-sett. | ≤ 90h — **verde OK / rosso SUPERA** |
| Gg >9h | Giorni con guida tra 9h e 10h |
| Gg >10h | Giorni con guida oltre 10h (max 2/settimana) |
| Max giorn. | Massimo giornaliero della settimana |
| Media giorn. | Media giornaliera della settimana |

### 4 — Analisi Utilizzo
Efficienza operativa rispetto al potenziale disponibile. Tre sezioni:

**A — Utilizzo settimanale** `(ore produttive / giorni lavorati × 9h)`

| Classe | Tasso | Colore |
|---|---|---|
| SOTTO-UTILIZZATO | < 50% | Azzurro |
| MODERATO | 50–75% | Giallo |
| OTTIMALE | 75–95% | Verde |
| ALTA INTENSITÀ | ≥ 95% | Rosso |

Colonne aggiuntive: ore disponibilità (attesa non produttiva), margine EU rimasto (h).

**B — Profilo per giorno della settimana** — media su tutto il periodo per individuare giorni sistematicamente sottoutilizzati (es. lunedì sempre scarico → ottimizzare pianificazione).

**C — Riepilogo conducente** — media utilizzo%, variabilità scheduling (CV%), ore disponibilità totali recuperabili, profilo sintetico: es. `SOTTO-UTILIZZATO · scheduling irregolare · 21h attesa recuperabili`.

### 5 — Presenze
Confronto tra colleghi su presenza e attività. Basato su **settimana corta (5 giorni, Lun-Ven)** secondo CCNL Autotrasporto Merci e Logistica.

**A — Classifica** (ordinata per tasso presenza decrescente):
- Rank con colori oro/argento/bronzo per i primi tre
- **Tasso presenza %** = giorni attivi Lun-Ven / giorni Lun-Ven nel periodo
- **vs Media (pp)**: punti percentuali sopra/sotto la media di tutti i colleghi
- **Tasso corretto %** = giorni attivi / giorni disponibili, dove:
  - `giorni disponibili = Gg Lun-Ven − ferie stimate − festività comuni − ROL stimati`
  - **Ferie stimate**: 22 gg/anno × (mesi periodo / 12) — CCNL settimana corta
  - **Festività comuni IT+CH**: 1 gen, Pasquetta, 1 mag, 25 dic, 26 dic cadenti Lun-Ven
    *(escluse festività nazionali esclusive: 6 gen, 25 apr, 2 giu per IT; 1 ago, Karfreitag, Ascensione per CH)*
  - **ROL stimati**: 3 gg/anno × (mesi periodo / 12)
- **Sab con guida**: sabati con `drive_sec > 0` (guida reale fuori orario ordinario)
- **Sab altro lav.**: sabati con solo "altro lavoro" (carico/scarico/amm., `work_sec > 0`, `drive_sec = 0`)
- **Dom lavorate**: domeniche con qualsiasi attività (normalmente 0 per autisti regolari)
- Mesi gap: mesi del periodo senza alcun record (lacune da scarico parziale carta)
- Riga "MEDIA COLLEGHI" in fondo
- **Legenda** integrata in cima al foglio con spiegazione di ogni parametro

**B — Dettaglio mensile** — stessa metrica scomposta per mese, con colonne sabati e festività. Utile per rilevare assenze prolungate o stagionalità.

### Note sui sabati e domeniche

Il tachigrafo registra in UTC. Attività che finiscono esattamente a mezzanotte locale
non creano righe per il giorno successivo (fix anti-phantom). Righe con
`drive = work = avail = 0` sono scartate (artefatti da attività REST che attraversano la mezzanotte).

## Gestione file multipli / sovrapposizioni

Ogni carta DDD contiene un **buffer rolling di ~28 giorni**: scarichi successivi della stessa carta condividono inevitabilmente ~27 giorni di dati. Su periodi lunghi con scarichi frequenti è normale vedere **>80% di righe sovrapposte** rimosse.

Logica di deduplicazione (chiave: `Driver` + `Date`):

1. Si ordina per `total_sec` decrescente
2. Si mantiene il primo record per ogni coppia (Driver, Date) — quello con maggiore attività registrata
3. L'avviso a fine elaborazione riporta:
   - **Righe rimosse** (reali, non il conteggio del gruppo) e percentuale sul totale
   - **Giornate con valori discordanti** tra file diversi (drive/work/avail non identici): tipicamente giornate parziali al momento dello scarico, completate negli scarichi successivi — l'heuristic `max(total_sec)` seleziona il record più completo

Esempio reale (12 file Bardelli, periodo 2020-08 → 2022-11):
```
Sovrapposizioni DDD: 988 righe rimosse su 1162 (85%). Di queste,
9 giornate con valori discordanti tra file diversi.
```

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
