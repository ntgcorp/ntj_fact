# ntj_fact — Manuale utente (Italiano)

`ntj_fact.py` è una **ntJobsApp** che manipola in modalità batch file di dati "conosciuti",
più un **gruppo comandi database** (`ntj_fact_db.py`, caricato solo se usato).
Per la spiegazione di cosa fa una ntJobsApp (INI in ingresso, INI `.end` in uscita,
exit code, orchestrazione `acJobsApp`), vedi **https://github.com/ntgcorp/ntJobsApp**.

Scopo: manipolare automaticamente i dati — **non** importarli/esportarli a mano.
File di dati: XLS/XLSX (Excel), CSV, JSON, XML, TXT, SQL.
Database: `SQLITE`, `ACCESS`, `SQLSERVER`, `ORACLE`, `POSTGRES`,
`MARIADB` (driver: `sqlite3` stdlib, `pyodbc` (ACCESS, SQLSERVER),
`oracledb`, `psycopg`, `pymysql`).

---

## Struttura INI

```ini
[CONFIG]
TYPE=NTJOBS.APP.1
NAME=NTJ_FACT_MACH0_TEST
LOG=mach0_utenti_test
EXIT=TRUE

[JOB_01]
COMMAND=XLS.TAB.MERGE
...

[DB_ANAG]              ; solo se si usano comandi DB: una sezione per DB, ID = ANAG
TYPE=SQLITE
PATH=K:\dati\anag.db
```
- Le chiavi sono convertite in maiuscolo in lettura; le `$VARIABILI` di `[CONFIG]`
  sono espanse nei valori dei job (`FILE.IN.SHEET=$YA54M0`, anche `$ENV.NOME`).
- Le chiavi riservate (`TS.START/TS.END/RETURN.TYPE/RETURN.VALUE/RETURN.FILE.*`)
  non devono mai comparire nell'INI di ingresso; sono scritte nel file `.end`.

---

## Estensioni file usate

| Est. | Ruolo | Comandi |
|---|---|---|
| `.ini` | file job di ingresso | tutti (lancio) |
| `.end` | INI di risultato (stesso basename dell'ingresso) | tutti (output) |
| `.txt` | lista file di ingresso, un percorso per riga | `XLS.TAB.MERGE` (`FILE.IN.SHEETS.TXT`) |
| `.xls` / `.xlsx` (qualsiasi case) | workbook di ingresso e uscita | `XLS.TAB.MERGE`, `XLS.SHEET.APPEND`, `SQL.EXEC` (out), `IMPORT` (in) |
| `.csv` | dati delimitati `;`, header obbligatorio, utf-8(-sig) | `IMPORT` (`FILE.IN.CSV`) |
| `.json` | struttura tabella (`FILE.IN.STRUCT`) o dati array-di-oggetti | `TAB.CREATE.JSON`, `DB.IMPORT` (`FILE.IN.JSON`) |
| `.sql` | testo singolo statement | `SQL.EXEC` (`FILE.IN.SQL`) |
| `.db` / `.sqlite` | file database SQLite | `DB.*` (`PATH`) |
| `.mdb` / `.accdb` | file database Access | `DB.*` (`PATH`) |

---

## Comandi — file

### `XLS.TAB.MERGE` — unisce più file xls/xlsx con identico header in un unico
file di risultato con un solo header iniziale.
- `FILE.IN.SHEETS.TXT`: file txt (deve esistere) con un percorso di file per riga.
- `SHEET.OUT`: foglio da leggere negli input e scrivere in output
  (confronto case-insensitive, es. `UTENTI` trova `utenti`; in scrittura si usa il nome richiesto).
- `FILE.OUT.XLS`: file di output, estensione `.xls` o `.xlsx` (maiuscola o minuscola).
- Ritorna il numero di righe scritte (`RETURN.VALUE`) + file di output (`RETURN.FILE.XLS`).

### `XLS.SHEET.APPEND` — copia il foglio `SHEET.IN` dal file `FILE.IN.SHEET`
nel file `FILE.OUT.XLS`, creato prima come copia fresca di `FILE.IN.XLS`
(sovrascrive l'output precedente; gli altri fogli della base restano invariati).
Se il foglio di destinazione esiste già viene prima svuotato, poi il contenuto
sorgente è incollato **solo valori** (mai formule), più celle unite
e dimensioni righe/colonne. Le QueryTable di destinazione sono normalizzate
a tabelle semplici.
- `FILE.IN.XLS`: file base (copiato in output).
- `FILE.IN.SHEET`: file da cui si legge il foglio sorgente (supporta `$VARIABILI` di `[CONFIG]`).
- `SHEET.IN`: nome del foglio sorgente (confronto case-insensitive).
- `SHEET.OUT`: nome del foglio destinazione, opzionale (default `SHEET.IN`); se
  esiste già viene svuotato e riempito, mai accodato.
- `FILE.OUT.XLS`: file di output (`.xls` o `.xlsx`, maiuscolo o minuscolo).
- Ritorna il numero di righe copiate + file di output.

### `CHECK` — verifica integrita' e correttezza di un file di dati
(`FIXED`, `CSV` o `XLSX`) rispetto a regole di validazione per campo.
L'esito viene scritto in un file di LOG.

| Parametro | Obbligatorio | Descrizione |
|---|---|---|
| `COMMAND` | sì | Deve essere `CHECK` |
| `TYPE` | sì | Tipo controllo: `FIXED` (file testo lunghezza fissa), `CSV` (file CSV), `XLSX` (file Excel tabellare) |
| `RECLEN` | no* | Lunghezza record in caratteri (obbligatorio se `TYPE=FIXED`) |
| `SHEET` | no* | Nome del foglio da verificare (obbligatorio se `TYPE=XLSX`) |
| `FIELDS` | sì | Elenco nomi campi separati da virgola (es. `ID,NAME,STATUS`) |
| `FIELD.<nome>.TYPE` | no | Tipo di dato: `I`=Intero, `F`=Decimale, `S`=Stringa, `B`=Booleano, `DA`=Data AAAAMMDD, `D0`=Data DDMMAAAA |
| `FIELD.<nome>.LEN` | no | Lunghezza campo per l'estrazione da un file fixed (posizione = somma cumulativa delle LEN precedenti) |
| `FIELD.<nome>.REQ` | no | Campo richiesto, non può essere vuoto (`TRUE`/`FALSE`) |
| `FIELD.<nome>.GRPS` | no | Gruppi ASCII ammessi per i caratteri (CTR1, SYM1, NUMB, SYM2, CASU, SYM3, CASL, SYM4, CTR2, EXTR) |
| `FIELD.<nome>.RANGE` | no | Range numerico ammesso `MIN:MAX` (es. `0:100`) |
| `FIELD.<nome>.CODES` | no | Elenco valori ammessi per le stringhe, separati da virgola (es. `ATTIVO,SCADUTO,SOSPESO`) |
| `FILE.IN.DATA` | sì* | File di dati da verificare (singolo) |
| `FILE.IN.<N>` | sì* | File multipli `FILE.IN.1`, `FILE.IN.2`, ... verificati in sequenza |
| `MODE` | no | `CONTINUE` (continua fino a fine file) o `EXIT` (si ferma al primo errore). Default `CONTINUE` |
| `LOG` | sì | File di log da creare o aggiungere con l'esito degli errori |

* Almeno uno tra `FILE.IN.DATA` e `FILE.IN.<N>` è richiesto.

#### Esempio job `.ini` per CHECK

```ini
[CONFIG]
TYPE=NTJOBS.APP.1.0
NAME=NTJ_FACT_TEST_CHECK
EXIT=TRUE
LOG=LOG/ntj_fact_check.log

[JOB_01]
COMMAND=CHECK
TYPE=FIXED
RECLEN=50
FIELDS=ID,NAME,STATUS
FIELD.ID.TYPE=I
FIELD.ID.LEN=5
FIELD.ID.REQ=TRUE
FIELD.ID.RANGE=1:99999
FIELD.NAME.TYPE=S
FIELD.NAME.LEN=20
FIELD.NAME.REQ=TRUE
FIELD.NAME.GRPS=CASU,CASL,NUMB,SYM1
FIELD.STATUS.TYPE=S
FIELD.STATUS.LEN=10
FIELD.STATUS.REQ=TRUE
FIELD.STATUS.CODES=ACTIVE,INACTIVE,PENDING
FILE.IN.DATA=test_fixed_data.txt
MODE=CONTINUE
LOG=LOG/test_fixed_check.log
```

Ogni errore viene scritto nel file di log con il formato:
`AAAAMMGG:HHMMSS | file.txt | Riga N | Campo NOME | descrizione errore`

Il processo restituisce codice di uscita `0` se non ci sono errori, diverso da zero in caso di errori.

---

## Comandi — database (`ntj_fact_db.py`, specifica: `prompt_ntj_fact_db.md`)

Ogni DB è aperto da un job `DB.OPEN` con tutti i suoi parametri (`DB.ID` univoco,
`TYPE`, più i campi specifici del tipo: `FILE.IN.DB` se file e deve esistere,
`HOST`/`PORT`/`SERVICE`, `DBNAME`/`USER`/`PASSWORD`, …; opzionali
`TIMEOUT`/`READONLY`, `$ENV.` raccomandato per `PASSWORD`).
I DB aperti restano aperti tra i job (più DB aperti insieme);
quelli ancora aperti a fine run sono chiusi in automatico. Un comando su
DB non aperto fallisce con `DB <id> non aperto (manca DB.OPEN)`.

**`DB.OPEN`** — `DB.ID=<id>`: valida i campi per `TYPE`, verifica il driver,
apre e salva `HANDLE`. Doppio OPEN è errore.

**`DB.CREATE`** — `DB.ID=<id>`: crea il contenitore se manca (file SQLite,
Access via ADOX/COM, `CREATE DATABASE` con diritti admin per i DB server),
poi resta chiuso. Esiste già = INFO, non errore.

**`DB.CLOSE`** — `DB.ID=<id>`: chiude `HANDLE` (senza commit implicito).
Chiudere un DB non aperto è errore.

**`SQL.EXEC`** — esegue UN solo statement: `DB.ID=<id>`, `SQL=<statement>` xor
`FILE.IN.SQL=<file.sql>` (esattamente uno). Ammessi DDL/DML/DCL/SELECT; niente
multi-statement. `SELECT` senza output ritorna solo il conteggio;
`FILE.OUT.XLS` (`.xls`/`.xlsx`) scrive le righe + `RETURN.FILE.XLS`;
`FILE.OUT.EXPORT` (`.csv`/`.xls`/`.xlsx` — per estensione; in xor con
`FILE.OUT.XLS`) scrive CSV con `;`/header/utf-8-sig/`NULL`→vuoto o i
formati Excel + `RETURN.FILE.EXPORT`.
Ritorna le righe (`RETURN.VALUE`).

**`TAB.ZAP`** — svuota una tabella: `DB.ID=<id>`, `TABLE=<tab>`. Sempre
`DELETE FROM`, mai `TRUNCATE`. Tabella mancante è errore.
Ritorna le righe cancellate.

**`TAB.CREATE.JSON`** — crea tabella da file JSON di struttura:
`DB.ID=<id>`, `FILE.IN.STRUCT=<file.json>`, `TABLE` opzionale (default da JSON,
se dato deve coincidere). Tipi neutrali (`INTEGER/TEXT/DECIMAL/DATE/
DATETIME/BOOLEAN`) tradotti in DDL per `TYPE`. Tabella esistente è errore.

**`DB.IMPORT`** — carica dati da CSV o JSON con JSON di struttura facoltativo:
`DB.ID=<id>`, `FILE.IN.STRUCT=<file.json>` (opzionale: se dato, il file deve
rispettarlo), `TABLE` opzionale (default da JSON; obbligatorio senza STRUCT),
`FILE.IN.CSV=<f>` xor `FILE.IN.JSON=<f>`, `MODE=APPEND|REPLACE`
(default `APPEND`; `REPLACE` = zap prima). CSV: delimitatore `;`, header
obbligatorio; colonne per nome (case-insensitive), extra ignorate,
mancanti-nullable escluse, mancanti-notnull → errore con riga. Senza STRUCT,
colonne lette dalla tabella esistente (tutte nullable). Ritorna le righe caricate.

**`DB.EXPORT`** — esporta una query in file: `DB.ID=<id>`, `OUT.QUERY=<select>`
(solo `SELECT`), `FILE.OUT.QUERY=<f>`. `OUT.TYPE` e' stato rimosso: il
formato si deduce dall'estensione di `FILE.OUT.QUERY` — `.csv`, `.json`,
`.xlsx` (altri tipi = errore esplicito `esportazione <est> non supportata`).
CSV: delimitatore `;`, header; JSON: array di oggetti; XLSX: sheet unico.
Ritorna righe + `RETURN.FILE.QUERY`.

**`DB.COMPACT`** — compatta un file database: `FILE.IN.DB=<f>` (`.db`/`.sqlite`
→ SQLITE via `VACUUM`, `.mdb`/`.accdb` → ACCESS via DAO/JRO su Windows).
Prima crea backup `<f>.old` (sovrascrive), poi compatta. Il file non deve
essere aperto (`DB.CLOSE` prima). Ritorna i byte recuperati.

**`DB.INFO`** — diagnostica: scrive un file testo con info generali
(`FILE.OUT.INFO=<f>`, deve finire `.txt`; opzionale `DB.ID` di un DB
aperto). Sezioni: ambiente (piattaforma/Python), driver ODBC installati
(`pyodbc.drivers()`), e con `DB.ID`: versione DBMS, parametri di
connessione (password mascherata), tabelle con righe e colonne.
Sezioni resilienti (`n/d` su errore). Ritorna righe + `RETURN.FILE.INFO`.

**`DB.LIST`** — elenca gli oggetti del DB (senza dump del codice):
`DB.ID=<id>` (aperto), `LIST=TABLES|VIEWS|QUERIES|PROCS|TRIGGERS|
INDEXES|PKFK|PLUS|ALL` (default `ALL`; QUERIES = query salvate ACCESS
via ADOX), `FILE.OUT.LIST=<f>` (formato per estensione: `.csv`/`.json`/
`.xlsx`). Righe `KIND,NAME,INFO` (solo info brevi); in `ALL` le KIND
non applicabili al TYPE sono saltate, KIND vuote → `(vuoto)`, letture
fallite → `(n/d)`. Ritorna righe + `RETURN.FILE.LIST`.

**`DB.LINK`** — collega una tabella di un DB esterno in un database
ACCESS come *tabella allegata*: `DB.ID=<id>` (target, deve essere
ACCESS e aperto), `DBL.ID=<id>` (sorgente, aperto, ≠ target),
`DBL.TABLE=<tab>` (tabella sorgente), `DBL.NAME=<nome>` (nome allegata
nel target). Creazione via DAO `CreateTableDef` (pywin32; ACCESS→ACCESS
senza driver extra; sorgenti server/SQLITE richiedono driver ODBC —
vedi prompt). Verifica e controllo duplicati su connessione fresca al
file (l'handle ODBC aperto ha cache di catalogo). Ritorna `DBL.NAME`.

---

## Uso

```cmd
REM lanciare con CWD = cartella del file INI, es. mach0/
python ntj_fact.py <job.ini>
```

Esempio (`mach0/mach0_utenti_test.ini`):
```ini
[CONFIG]
TYPE=NTJOBS.APP.1
NAME=NTJ_FACT_MACH0_TEST
LOG=mach0_utenti_test
EXIT=TRUE

[JOB_01]
COMMAND=XLS.TAB.MERGE
FILE.IN.SHEETS.TXT=mach0_xls_utenti_test.txt
SHEET.OUT=UTENTI
FILE.OUT.XLS=MACH0_UTENTI.XLSX
```

Esempio job di append:
```ini
[JOB_CMLTV]
COMMAND=XLS.SHEET.APPEND
FILE.IN.XLS=UTENTI_MACH0_CMLTV_TEMP.XLSX
FILE.IN.SHEET=$YA54M0
SHEET.IN=UTENTI
SHEET.OUT=YA54M0
FILE.OUT.XLS=UTENTI_MACH0_CMLTV.XLSX
```

Esempio job CHECK (`test_check/test_fconvert_fix.ini`):
```ini
[CONFIG]
TYPE=NTJOBS.APP.1.0
NAME=NTJ_FACT_TEST_FIXED
EXIT=TRUE
LOG=LOG/ntj_fact_test_fixed.log

[JOB_01]
COMMAND=CHECK
TYPE=FIXED
RECLEN=50
FIELDS=ID,NAME,STATUS
FIELD.ID.TYPE=I
FIELD.ID.LEN=5
FIELD.ID.REQ=TRUE
FIELD.ID.RANGE=1:99999
FIELD.NAME.TYPE=S
FIELD.NAME.LEN=20
FIELD.NAME.REQ=TRUE
FIELD.NAME.GRPS=CASU,CASL,NUMB,SYM1
FIELD.STATUS.TYPE=S
FIELD.STATUS.LEN=10
FIELD.STATUS.REQ=TRUE
FIELD.STATUS.CODES=ACTIVE,INACTIVE,PENDING
FILE.IN.DATA=test_fixed_data.txt
MODE=CONTINUE
LOG=LOG/test_fixed_check.log
```

Esempio job DB:
```ini
[JOB_OPEN]
COMMAND=DB.OPEN
DB.ID=ANAG
TYPE=SQLITE
FILE.IN.DB=K:\dati\anag.db

[JOB_LOAD]
COMMAND=DB.IMPORT
DB.ID=ANAG
FILE.IN.STRUCT=anag_utenti.json
FILE.IN.CSV=utenti.csv
MODE=REPLACE

[JOB_CLOSE]
COMMAND=DB.CLOSE
DB.ID=ANAG
```

- Risultato: file INI `<job>.end` accanto all'INI di ingresso; exit code `0` tutto ok,
  `1` errore di avvio/INI, `2` uno o più job in errore.
- Lanciare con **CWD = cartella dell'INI** (gli input `FILE.*` sono verificati per
  basename nella CWD; gli output `FILE.OUT.*` sono esclusi dal controllo).
- Dipendenze: `pandas` + `openpyxl` (xlsx) + `xlwt` (scrittura xls) + `xlrd` (rilettura xls).
  L'output `.xls` è scritto diretto con `xlwt` (pandas 3.x non scrive più il BIFF);
  estensioni maiuscole (`.XLS`, `.XLSX`) accettate.
  Driver DB per `TYPE` (verifica preventiva con messaggio di installazione):
  `sqlite3` stdlib, `pyodbc`, `oracledb`, `psycopg`, `pymysql`.
- Specifiche: `Prompt_ntj_fact.md` (file, vincolante), `prompt_ntj_fact_db.md` (database).
  Problemi/limiti noti: `ntj_fact_problems.md`.
- File di test: la cartella `test_check/` contiene job `.ini` e file di dati di esempio
  per il comando `CHECK` (`test_fconvert_check.ini`, `test_fconvert_fix.ini`,
  `test_fconvert_csv.ini`, `test_fixed_data.txt`, `test_csv_data.csv`,
  `test_csv_data2.csv`).
