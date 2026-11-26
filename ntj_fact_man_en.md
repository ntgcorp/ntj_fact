# ntj_fact — User Manual (English)

`ntj_fact.py` is a **ntJobsApp** that manipulates known data files in batch mode,
plus a **database command group** (`ntj_fact_db.py`, loaded only if used).
For a full explanation of what a ntJobsApp is (INI in, `.end` INI out, exit codes,
`acJobsApp` orchestration), see **https://github.com/ntgcorp/ntJobsApp**.

Scope: manipulate data automatically — **not** import/export interactively.
Data files: XLS/XLSX (Excel), CSV, JSON, XML, TXT, SQL.
Databases: `SQLITE`, `ACCESS`, `SQLSERVER`, `ORACLE`, `POSTGRES`,
`MARIADB` (drivers: stdlib `sqlite3`, `pyodbc` (ACCESS, SQLSERVER),
`oracledb`, `psycopg`, `pymysql`).

---

## INI structure

```ini
[CONFIG]
TYPE=NTJOBS.APP.1
NAME=NTJ_FACT_MACH0_TEST
LOG=mach0_utenti_test
EXIT=TRUE

[JOB_01]
COMMAND=XLS.TAB.MERGE
...

[DB_ANAG]              ; only if DB commands are used: one section per DB, ID = ANAG
TYPE=SQLITE
PATH=K:\dati\anag.db
```
- Keys are uppercased on read; `$VARIABLES` from `[CONFIG]` are expanded
  in job values (`FILE.IN.SHEET=$YA54M0`, also `$ENV.NAME`).
- Reserved keys (`TS.START/TS.END/RETURN.TYPE/RETURN.VALUE/RETURN.FILE.*`)
  must never appear in the input INI; they are written to the `.end` file.

---

## File extensions used

| Ext. | Role | Commands |
|---|---|---|
| `.ini` | input job file | all (launch) |
| `.end` | result INI (same basename as input) | all (output) |
| `.txt` | list of input files, one path per line | `XLS.TAB.MERGE` (`FILE.IN.SHEETS.TXT`) |
| `.xls` / `.xlsx` (any case) | input and output workbooks | `XLS.TAB.MERGE`, `XLS.SHEET.APPEND`, `SQL.EXEC` (out), `IMPORT` (in) |
| `.csv` | `;`-delimited data, header row required, utf-8(-sig) | `IMPORT` (`FILE.IN.CSV`) |
| `.json` | table structure (`FILE.IN.STRUCT`) or array-of-objects data | `TAB.CREATE.JSON`, `DB.IMPORT` (`FILE.IN.JSON`) |
| `.sql` | single statement text | `SQL.EXEC` (`FILE.IN.SQL`) |
| `.db` / `.sqlite` | SQLite database file | `DB.*` (`PATH`) |
| `.mdb` / `.accdb` | Access database file | `DB.*` (`PATH`) |

---

## Commands — files

### `XLS.TAB.MERGE` — merge several xls/xlsx files sharing the same header
into one result file with a single leading header.
- `FILE.IN.SHEETS.TXT`: txt file (must exist) with one input file path per line.
- `SHEET.OUT`: sheet name to read from inputs and write to output
  (matched case-insensitively, e.g. `UTENTI` finds `utenti`; output uses the requested name).
- `FILE.OUT.XLS`: output file, extension `.xls` or `.xlsx` (any case).
- Returns row count (`RETURN.VALUE`) + output file (`RETURN.FILE.XLS`).

### `XLS.SHEET.APPEND` — copy sheet `SHEET.IN` from `FILE.IN.SHEET` into
`FILE.OUT.XLS`, which is first created as a fresh copy of `FILE.IN.XLS`
(overwrites any previous output; other sheets of the base are kept).
If the destination sheet already exists it is emptied first, then the
source content is pasted **values-only** (never formulas), plus merged cells
and row/column sizes. Destination sheet QueryTables are normalized to plain tables.
- `FILE.IN.XLS`: base file (copied to output).
- `FILE.IN.SHEET`: file the source sheet is read from (supports `$VARIABLES` from `[CONFIG]`).
- `SHEET.IN`: source sheet name (case-insensitive match).
- `SHEET.OUT`: destination sheet name, optional (default `SHEET.IN`); if it
  already exists it is emptied and refilled, never appended to.
- `FILE.OUT.XLS`: output file (`.xls` or `.xlsx`, any case).
- Returns copied-row count + output file.

### `CHECK` — verifies integrity and correctness of a data file
(`FIXED`, `CSV` or `XLSX`) against per-field validation rules.
The outcome is written to a LOG file.

| Parameter | Required | Description |
|---|---|---|
| `COMMAND` | yes | Must be `CHECK` |
| `TYPE` | yes | Check type: `FIXED` (fixed-length text file), `CSV` (CSV file), `XLSX` (tabular Excel file) |
| `RECLEN` | no* | Record length in characters (required if `TYPE=FIXED`) |
| `SHEET` | no* | Name of the sheet to verify (required if `TYPE=XLSX`) |
| `FIELDS` | yes | Comma-separated list of field names (e.g. `ID,NAME,STATUS`) |
| `FIELD.<name>.TYPE` | no | Data type: `I`=Integer, `F`=Decimal, `S`=String, `B`=Boolean, `DA`=Date AAAAMMDD, `D0`=Date DDMMAAAA |
| `FIELD.<name>.LEN` | no | Field length for extraction from a fixed file (position = cumulative sum of previous LENs) |
| `FIELD.<name>.REQ` | no | Required field, cannot be empty (`TRUE`/`FALSE`) |
| `FIELD.<name>.GRPS` | no | ASCII groups allowed for characters (CTR1, SYM1, NUMB, SYM2, CASU, SYM3, CASL, SYM4, CTR2, EXTR) |
| `FIELD.<name>.RANGE` | no | Numeric range allowed `MIN:MAX` (e.g. `0:100`) |
| `FIELD.<name>.CODES` | no | Allowed values for strings, comma-separated (e.g. `ACTIVE,INACTIVE,PENDING`) |
| `FILE.IN.DATA` | yes* | Data file to check (single) |
| `FILE.IN.<N>` | yes* | Multiple files `FILE.IN.1`, `FILE.IN.2`, ... checked in sequence |
| `MODE` | no | `CONTINUE` (continue to end of file) or `EXIT` (stop at first error). Default `CONTINUE` |
| `LOG` | yes | Log file to create or append with the outcome of errors |

* At least one of `FILE.IN.DATA` or `FILE.IN.<N>` is required.

#### Example job `.ini` for CHECK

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

Every error is written to the log file with the format:
`AAAAMMGG:HHMMSS | file.txt | Riga N | Campo NOME | error description`

The process returns exit code `0` if no errors, non-zero if errors occur.

---

## Commands — databases (`ntj_fact_db.py`, spec: `prompt_ntj_fact_db.md`)

Each DB is opened by a `DB.OPEN` job holding all its params (`DB.ID` unique,
`TYPE`, plus type-specific fields: `FILE.IN.DB` if file and must exist,
`HOST`/`PORT`/`SERVICE`, `DBNAME`/`USER`/`PASSWORD`, …; optional
`TIMEOUT`/`READONLY`, `$ENV.` recommended for `PASSWORD`).
Open DBs stay open across jobs (multiple DBs can be open); any still open
at end of run are closed automatically. A command on a non-open DB fails
with `DB <id> non aperto (manca DB.OPEN)`.

**`DB.OPEN`** — `DB.ID=<id>`: validate fields for `TYPE`, check driver,
open and store `HANDLE`. Double OPEN is an error.

**`DB.CREATE`** — `DB.ID=<id>`: create the container if missing (SQLite file,
Access via ADOX/COM, `CREATE DATABASE` with admin rights for server DBs),
then stays closed. Already exists = INFO, not an error.

**`DB.CLOSE`** — `DB.ID=<id>`: close `HANDLE` (no implicit commit). Closing
a non-open DB is an error.

**`SQL.EXEC`** — run ONE statement: `DB.ID=<id>`, `SQL=<statement>` xor
`FILE.IN.SQL=<file.sql>` (exactly one). DDL/DML/DCL/SELECT allowed; no
multi-statement. `SELECT` without output returns only the rowcount;
`FILE.OUT.XLS` (`.xls`/`.xlsx`) writes the rows + `RETURN.FILE.XLS`;
`FILE.OUT.EXPORT` (`.csv`/`.xls`/`.xlsx` — by extension; in xor with
`FILE.OUT.XLS`) writes CSV with `;`/header/UTF-8-BOM/NULL→empty or the
Excel formats + `RETURN.FILE.EXPORT`.
Returns rows (`RETURN.VALUE`).

**`TAB.ZAP`** — empty a table: `DB.ID=<id>`, `TABLE=<tab>`. Always
`DELETE FROM`, never `TRUNCATE`. Missing table is an error.
Returns deleted rows.

**`TAB.CREATE.JSON`** — create a table from a JSON structure file:
`DB.ID=<id>`, `FILE.IN.STRUCT=<file.json>`, `TABLE` optional (default from JSON,
must match if given). Neutral types (`INTEGER/TEXT/DECIMAL/DATE/
DATETIME/BOOLEAN`) translated to DDL per `TYPE`. Existing table is an error.

**`DB.IMPORT`** — load CSV or JSON data with optional JSON structure file:
`DB.ID=<id>`, `FILE.IN.STRUCT=<file.json>` (optional: if given, the file must
comply with it), `TABLE` optional (default from JSON; required without STRUCT),
`FILE.IN.CSV=<f>` xor `FILE.IN.JSON=<f>`, `MODE=APPEND|REPLACE`
(default `APPEND`; `REPLACE` = zap first). CSV: `;` delimiter, header
required; columns by name (case-insensitive), extras ignored,
missing-nullable excluded, missing-not-null → error with row number.
Without STRUCT, columns are read from the existing table (all nullable).
Returns loaded rows.

**`DB.EXPORT`** — export a query to file: `DB.ID=<id>`, `OUT.QUERY=<select>`
(SELECT only), `FILE.OUT.QUERY=<f>`. `OUT.TYPE` is gone: the format is
taken from the extension of `FILE.OUT.QUERY` — `.csv`, `.json`, `.xlsx`
(any other extension = explicit error `esportazione <ext> non supportata`).
CSV: `;` delimiter, header; JSON: array of objects; XLSX: single worksheet.
Returns rows + `RETURN.FILE.QUERY`.

**`DB.COMPACT`** — compact a database file: `FILE.IN.DB=<f>` (`.db`/`.sqlite`
→ SQLITE via `VACUUM`, `.mdb`/`.accdb` → ACCESS via DAO/JRO on Windows).
First creates `<f>.old` backup (overwrites), then compacts. The file must not
be open (`DB.CLOSE` first). Returns reclaimed bytes.

**`DB.INFO`** — diagnostics: writes a text file with general info
(`FILE.OUT.INFO=<f>`, must end `.txt`; optional `DB.ID` of an open DB).
Sections: environment (platform/Python), installed ODBC drivers
(`pyodbc.drivers()`), and with `DB.ID`: DBMS version, connection
parameters (password masked), tables with row counts and columns.
Resilient sections (`n/d` on error). Returns lines + `RETURN.FILE.INFO`.

**`DB.LIST`** — lists database objects (no code dump): `DB.ID=<id>`
(open), `LIST=TABLES|VIEWS|QUERIES|PROCS|TRIGGERS|INDEXES|PKFK|PLUS|ALL`
(default `ALL`; QUERIES = ACCESS saved queries via ADOX only), +
`FILE.OUT.LIST=<f>` (format from extension: `.csv`/`.json`/`.xlsx`).
Rows are `KIND,NAME,INFO` (short info only); in `ALL` kind not
applicable to the TYPE are skipped, empty kinds show `(vuoto)`,
failed reads `(n/d)`. Returns rows + `RETURN.FILE.LIST`.

**`DB.LINK`** — links an external table into an ACCESS database as a
linked table: `DB.ID=<id>` (target, must be ACCESS and open),
`DBL.ID=<id>` (source, open, ≠ target), `DBL.TABLE=<tab>` (source
table), `DBL.NAME=<name>` (linked table name in the target). Created
via DAO `CreateTableDef` (pywin32; ACCESS→ACCESS needs no extra
driver; server/SQLITE sources need an ODBC driver — see prompt).
Verification and duplicate check run on a fresh connection to the
file (open ODBC handle has catalog cache). Returns `DBL.NAME`.

---

## Usage

```cmd
REM run with CWD = folder of the INI file, e.g. mach0/
python ntj_fact.py <job.ini>
```

Example (`mach0/mach0_utenti_test.ini`):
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

Example append job:
```ini
[JOB_CMLTV]
COMMAND=XLS.SHEET.APPEND
FILE.IN.XLS=UTENTI_MACH0_CMLTV_TEMP.XLSX
FILE.IN.SHEET=$YA54M0
SHEET.IN=UTENTI
SHEET.OUT=YA54M0
FILE.OUT.XLS=UTENTI_MACH0_CMLTV.XLSX
```

Example CHECK job (`test_check/test_fconvert_fix.ini`):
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

Example DB jobs:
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

- Result: `<job>.end` INI file next to the input INI; exit code `0` ok,
  `1` startup/INI error, `2` one or more jobs failed.
- Run with **CWD = folder of the INI** (`FILE.*` inputs are checked by basename in CWD;
  `FILE.OUT.*` outputs are skipped by the check).
- Dependencies: `pandas` + `openpyxl` (xlsx) + `xlwt` (xls writing) + `xlrd` (xls re-read).
  `.xls` output is written directly with `xlwt` (pandas 3.x no longer writes BIFF);
  uppercase extensions (`.XLS`, `.XLSX`) are accepted.
  DB drivers per `TYPE` (checked up front with explicit install message):
  `sqlite3` stdlib, `pyodbc`, `oracledb`, `psycopg`, `pymysql`.
- Specs: `Prompt_ntj_fact.md` (files, binding), `prompt_ntj_fact_db.md` (databases).
  Known issues/limits: `ntj_fact_problems.md`.
- Test files: `test_check/` folder contains sample job `.ini` and data files
  for the `CHECK` command (`test_fconvert_check.ini`, `test_fconvert_fix.ini`,
  `test_fconvert_csv.ini`, `test_fixed_data.txt`, `test_csv_data.csv`,
  `test_csv_data2.csv`).
