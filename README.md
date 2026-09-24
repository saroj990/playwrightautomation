# Bhulekh RoR automation

Playwright script for [Bhulekh Odisha RoR View](https://bhulekh.ori.nic.in/RoRView.aspx): selects location and khatiyan, views RoR for the **old** khata, returns to the khatiyan page, then views RoR for the **new** khata and prints owner, remarks, tax, and cess.

The script opens [https://bhulekh.ori.nic.in/](https://bhulekh.ori.nic.in/) first (not a bare `RoRView.aspx` URL), which avoids a redirect to `BhulekhError.aspx`.

## Setup

```bash
cd "/Users/sarojsasamal/Documents/Professional/Land Revenue"
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
playwright install chromium
```

## Run (Excel batch — default)

Place your workbook as **`input.xlsx`** in this folder (same directory as `bhulekh_ror.py`). Close it in Excel, then:

```bash
python bhulekh_ror.py
python bhulekh_ror.py --headless
python bhulekh_ror.py                    # skips Success rows by default, runs the rest
python bhulekh_ror.py --only-failed      # retry only rows with Failure in column P
python bhulekh_ror.py --no-skip-success  # redo every row with khata in column D
python bhulekh_ror.py --test             # only rows 7–11 (first 5 records)
python bhulekh_ror.py --fast --headless  # shorter waits (~6s+ saved per row)
```

### Speed

Each Excel row needs **two** RoR lookups (old + new khata), so the site’s postbacks dominate runtime (~20–40s per row is normal).

| Tip | Effect |
|-----|--------|
| `--fast` | Drops the 3s pause after “Khatiyan Page”, uses lighter waits, blocks images |
| `--headless` | Slightly less overhead than a visible window |
| Reuse session | Already done: row 2+ does not reload the whole site |
| `--skip-success` | Resume without redoing finished rows |

If `--fast` causes timeouts or `Failure` rows, run again without `--fast`.

Run **one command per line**. Pasting `python ... --skip-success` and `python ... --test` together runs both; `--test` only processes **5 rows** (7–11).

Row-level Bhulekh/scrape errors are recorded in column P and the run **continues**; only save errors or Ctrl+C stop the batch.

Another path: `python bhulekh_ror.py --excel /path/to/other.xlsx`

### Single row (no Excel)

```bash
python bhulekh_ror.py --single \
  --district 11 --tahasil 3 --village 28 \
  --old-khata 529/2174 --new-khata 529/2202
```

## Excel columns (`input.xlsx`)

Reads from row **7** onward until column **D** (old khata) is empty. Writes back to the **same file** after each row.

| Column | Role |
|--------|------|
| B | Village name (reference) |
| C | Village code for Bhulekh dropdown (input; e.g. 28, 68) |
| D | Old khata (input) |
| E | New khata (input) |
| F | Tax (number, output) |
| H | Cess (number, output) |
| L | Remarks (output) |
| M | New owner (output) |
| O | Old owner (output); header **old owner** set on row 6 if missing |
| P | **status** — `Success` or `Failure: <reason>` |

Optional: `--sheet "Sheet1"` if not using the active worksheet.

Close the workbook in Excel before running so the file is not locked.

## Output (single-row mode)

Printed fields:

- `old_owner` — from first RoR view (old khatiyan)
- `new_owner`, `remarks`, `tax`, `cess` — from second RoR view (new khatiyan)

Village name → code map is in `VILLAGE_MAP` inside `bhulekh_ror.py`.
