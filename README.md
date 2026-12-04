# trade-ledger

Ingests broker trade export CSVs, normalises them into a canonical schema, matches open and close
events into single trade rows, and appends the results to an Excel workbook containing a table
named `tbl_trades`.

---

## Download

Windows users can download a pre-built executable from the [latest release](https://github.com/ryankmcintyre/trade-ledger/releases/latest).

From the release's **Assets** section, download `trade_ledger-windows-x64.zip`, then extract it
to a folder (for example `C:\Tools\trade_ledger\`) and run `trade_ledger.exe` from inside the
extracted folder. The folder contains `trade_ledger.exe` alongside the Python runtime DLLs it
depends on — keep them together.

> The build is distributed as a folder rather than a single-file `.exe` so that the Python
> runtime DLLs (e.g. `python311.dll`, `ucrtbase.dll`) live on disk next to the executable
> instead of being extracted to `%TEMP%` on every launch. This avoids "Failed to load Python
> DLL" / "Bad Image" errors on machines where Windows Application Control (WDAC / Smart App
> Control) blocks DLLs loaded from temporary directories.

Excel is still required on the machine because `xlwings` uses Excel via COM automation.

**Usage:**

```
trade_ledger.exe <broker> <csv_path> --workbook <workbook_path> --table <table_name>
```

**Example:**

```
trade_ledger.exe fidelity "C:\Downloads\History.csv" --workbook "C:\trades\ledger.xlsx" --table "tbl_trades"
```

---

## Requirements

If you're running from source as a developer:

- Python 3.11+
- [xlwings](https://www.xlwings.org/) (Excel must be installed on the machine)

Install dependencies:

```bash
pip install -r requirements.txt
```

Install development and test tooling:

```bash
pip install -r requirements.txt -r requirements-dev.txt
```

---

## Usage

```
python main.py <broker> <csv_path> --workbook <workbook_path> --table <table_name>
```

| Argument | Description |
|---|---|
| `broker` | Broker adapter name: `fidelity` or `schwab` (see [Supported brokers](#supported-brokers)) |
| `csv_path` | Path to the broker-exported CSV file |
| `--workbook` | Path to the Excel workbook containing `tbl_trades` |
| `--table` | Name of the Excel table inside the workbook that will receive imported trades (required — table names are unique within a workbook) |
| `--account` | Optional account identifier written to `RawEvent.account` for imported trades. Independent of any Account/Account Number columns in the CSV. Defaults to the `broker` argument when omitted. |

**Example:**

```bash
python main.py fidelity ~/Downloads/History.csv --workbook ~/trades/ledger.xlsx --table tbl_trades
```

**Output:**

```
Ingested 12 trade rows to /Users/ryan/trades/ledger.xlsx [tbl_trades]; skipped 3 duplicate rows; left 2 open positions unmatched
```

- **Ingested** — new rows written to `tbl_trades`
- **Skipped** — rows already present in the workbook (deduplicated by Lot ID when the workbook has that column, else a composite key: Stock + Open Date + B/S + Quantity + Strike Price)
- **Open positions** — trades with no matching close event in the imported file (written as open rows with blank `exit_price` and `close_date`)

When the CSV contains a close without its opening trade, the writer reconciles it against the oldest matching open workbook lot. If the lot is larger, it splits out the closed quantity and leaves the rest open. If the oldest lot is too small, the CLI reports the close for manual review without changing the open lots.

The optional `Close Event ID` column in `tbl_trades` makes reimports recognizable even when the same fills appear in a different CSV order. It is separate from the opening `Lot ID` and is never added automatically. When a row has no close event ID, the writer checks the existing close fields and uses `Lot ID` as the close identity only if the row has no opening date. Ambiguous matches are reported for manual review.

---

## Supported brokers

### Fidelity (`fidelity`)

Parses Fidelity transaction history CSV exports. The adapter handles:

- **Equities** — buy and sell actions (both short-form like `Buy` and the verbose descriptions Fidelity uses in real exports, e.g. `YOU BOUGHT CLOUDFLARE INC CL A COM (NET) (Margin)`)
- **Short equities** — `YOU SOLD SHORT SALE` opens and `YOU BOUGHT SHORT COVER` closes are written with `B/S = C` and a negative `C` quantity. Stock quantities use 100-share units, so a 10-share short writes `C = -0.1`; Premium and Exit Price remain positive per-share prices.
- **Options** — open and close transactions for calls and puts (e.g. `YOU BOUGHT OPENING TRANSACTION PUT (SPXW)...`)
- Metadata rows and footer disclaimer text at the top/bottom of the file are skipped automatically
- Option symbols are normalised to OCC format from Fidelity's compact notation (e.g. `-SPXW260618P7400` → `SPXW 260618P07400000`)
- Date formats accepted: `YYYY-MM-DD`, `MM/DD/YYYY`, `MM/DD/YY`
- Fees include only the `Commission ($)` column (the `Fees ($)` column is excluded)

To export from Fidelity: **Accounts & Trade → Activity & Orders → History** → select a date range → **Download**.

#### Input file requirements

- **File extension:** `.csv` (expected; the CLI does not currently validate the extension)
- **Encoding:** UTF-8 or UTF-8 with BOM
- **Header row:** can appear after metadata rows; the importer scans for the first row containing Action and Symbol columns via supported aliases
- **Column ordering:** flexible (columns may appear in any order)
- **Alias resolution precedence:** when multiple aliases are present, the importer uses the first
  matching alias in the order listed below
- **Required fields (via supported aliases):**
  - Trade date: `Run Date` / `Trade Date` / `Date` / `Settlement Date` (`Settlement Date` is fallback and may differ from execution date)
  - Action: `Action` / `Activity Description` / `Transaction Type` / `Type` (`Type`, not `Type Detail`)
  - Symbol: `Symbol` / `Description`
  - Quantity: `Quantity` / `Qty`
- **Optional fields used when present (via supported aliases):**
  - Price: `Price ($)` / `Price` / `Net Amount Per Share` / `Amount` (`Amount` is last-resort)
  - Commission/fees: `Commission ($)` / `Commission`
  - Account: `Account` / `Account Number`
  - Transaction ID: `Transaction ID` / `Reference Number` / `Trade ID`
  - Security type: `Security Type` / `Type Detail`
  - Underlying price: `Underlying Price` / `Underlying Last Price`
- **Alias overlap note:** `Type` is an Action alias; `Type Detail` is a separate Security type alias.

### Schwab thinkorswim (`schwab`)

Parses a single statement CSV exported from **thinkorswim desktop → Monitor → Account
Statement → Export to file**. Use the statement export containing both of these sections:

- **Account Trade History** is the only source of stock, ETF, and listed-option fills. The
  importer requires `Exec Time`, `Side`, `Qty`, `Pos Effect`, `Symbol`, and `Price`, and uses
  the structured option `Exp`, `Strike`, and `Type` fields when present. `Price` is used;
  `Net Price` is not.
- **Cash Balance, Type=TRD** is used only for commissions, miscellaneous fees, and (when
  available) execution/reference validation. Fee records are associated by execution minute,
  buy/sell side, quantity, contract, and price. Identical fills retain their multiplicity.

Only unambiguous fee matches are attached. The CLI prints a warning for unmatched, ambiguous,
malformed, or non-additive fee records; a warning means the fill remains imported but its
commission/fee values should be reconciled manually. Do not infer a fee from the cash amount
when the two fee columns do not agree with the debit.

The stock and ETF quantity convention matches Fidelity: 100 shares are represented as `C = 1`
in the workbook, while prices remain per share. Option quantities are contract quantities and
symbols are normalized to OCC format. Use `--account` to provide the ledger label for the
Schwab account (for example, `--account "Schwab Roth IRA"`); without it, the label is
`Schwab`.

The target Excel table must contain a `Lot ID` column for Schwab imports. Add this column
inside the Excel table (not beside or below it) before importing. Schwab IDs distinguish
separate fills that would otherwise collide on the legacy composite key. Existing historical
rows with a blank `Lot ID` are still eligible for close reconciliation, but the importer never
backfills that field; ambiguous blank-ID matches are reported for manual review instead of
being guessed.

For v1, assignments, exercises, and expirations are not treated as fills. They are ignored and
reported for manual reconciliation. Record the resulting equity and option lifecycle changes
manually until redacted samples have established how thinkorswim reports all companion events.

---

## How it works

1. The adapter parses the CSV into a list of raw trade events (one buy or sell per row).
2. Fidelity same-day events for the same symbol/side/effect are pre-aggregated (weighted-average pricing, summed quantities). Schwab fills retain second-level execution order and separate identities.
3. The matcher pairs open and close events FIFO within each `(account, symbol, side)` group into complete trade rows. Partial closes produce two rows: one matched, one remaining open. Sells without a matching open produce close-only rows.
4. The writer locates the Excel table named by `--table`, reads existing rows to skip duplicates — keyed by Lot ID when the workbook has that column (the primary dedup discriminator), else a composite key: Stock + Open Date + B/S + Quantity + Strike Price, where the ticker is taken from the resolved `Stock Symbol` column — then appends new rows. Close-only trades are reconciled FIFO against matching open workbook rows, splitting across lots as needed; any excess is written as a close-only row. Opening and closing fees are apportioned by quantity.

   For re-imports of a close split across workbook rows, the writer infers a prior close from the contract, account, close date, exit price and combined quantity. The workbook does not persist a separate close-event ID on in-place updates, so separate closes with identical identifying fields can be ambiguous.
5. Each new Column A ("Stock") cell is converted to the Excel **Stocks linked data type**, because the workbook derives `Stock Symbol` and `Current Stock Price` from `_FV(A, ...)` formulas that only accept a rich value — a plain ticker string leaves those columns unresolved.
6. Formula-driven columns are never written — they remain owned by Excel.

### Stocks data type requirement

Converting Column A requires Microsoft 365 with the Stocks data type available and an internet
connection. When a ticker cannot be resolved (offline, unsupported build, or an index symbol such
as `SPXW` that has no Stocks entity), the plain ticker is left in the cell, ingest still completes,
and the run summary prints a warning listing the affected tickers.

---

## Running the tests

```bash
python -m pytest trade_ingestion/tests -q
```