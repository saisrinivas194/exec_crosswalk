# exec_crosswalk — Executive crosswalk for IndexAlign

Parses individual executive donation data from Lindsey's per-company Excel files, aggregates by **executive**, **election cycle**, and **party** (Republican / Democratic), and uploads to **Firebase Realtime Database**.

The flow now includes a **human review step**: before a real upload, the script exports review CSVs for matched, low-confidence, and unmatched company mappings. Uploads require explicit approval with `--approve-review` unless review is disabled in config.

## Firebase structure (Realtime Database only)

The uploader writes **only** to Firebase Realtime Database (not Firestore). The path format is:

```
executives -> exec_id -> records -> year -> { rep, dem }
```

Where:
- **executives** is the root key (config: `firebase.executives_collection`, default `"executives"`).
- **exec_id** is a stable 12-character hash of the executive's normalized name plus company, which helps avoid collisions for same-name executives at different companies.
- **records** holds donation totals per election cycle.
- Each **year** (e.g. `"2024"`) has **rep** (Republican total) and **dem** (Democratic total).

Each executive node also has:
- **name_display** — normalized full name (e.g. `"Lisa Earnhardt"`)
- **name_raw** — original name from file (e.g. `"EARNHARDT, LISA"`)
- **company_id** — links to `companies/<company_id>` in Firebase
- **company_name** — matched Firebase company display name
- **occupation** — title-cased job title
- **year** — most recent election year the exec appears in

## Setup

1. **Python 3.9+** and a virtualenv (recommended):

   ```bash
   cd exec_crosswalk
   python3 -m venv .venv
   source .venv/bin/activate   # Windows: .venv\Scripts\activate
   pip install pandas openpyxl rapidfuzz firebase-admin
   ```

2. **Config**

   - Copy `config.example.json` to `config.json`.
   - Set `firebase.credentials_path` to your Firebase service account JSON path.
   - Set `firebase.database_url` to your Realtime Database URL (e.g. `https://your-project.firebaseio.com`).
   - Set `exec_files_dir` to the path of the `Exec Master List` folder (defaults to `exec_master_files/Exec Master List`).

3. **Firebase**

   - Use a **Realtime Database** project. Set `firebase.database_url` in config.
   - Ensure `companies` exists in the Realtime Database — run `bootstrap_companies.py` in the parent folder first if needed. Executive nodes are matched to company nodes via fuzzy matching.

4. **Excel files**

   - Place files under `exec_master_files/Exec Master List/YYYY/` where `YYYY` is the election year (e.g. `2018`, `2024`).
   - Each file should be named with the year prefix and company name (e.g. `24ABBOTT.xlsx`).

## Running

- **Dry run** (no writes):

  ```bash
  python build_exec_crosswalk.py --dry-run
  ```

- **Generate review files without uploading**:

  ```bash
  python build_exec_crosswalk.py
  ```

- **Approve review and upload**:

  ```bash
  python build_exec_crosswalk.py --approve-review
  ```

- **Run for real** (uses `config.json`):

  ```bash
  python build_exec_crosswalk.py --approve-review
  ```

- **Reprocess all files from scratch**:

  ```bash
  python build_exec_crosswalk.py --full
  ```

- **Custom config file**:

  ```bash
  python build_exec_crosswalk.py path/to/my_config.json
  ```

## Adding new files

When Lindsey sends new files, drop them into the correct year folder (e.g. `exec_master_files/Exec Master List/2026/`) and run the script. A manifest (`processed_files.json`) tracks which files have already been uploaded using file timestamps and sizes, so corrected files can be reprocessed. In normal mode, only new or changed files are processed and their records are **merged** into existing executive nodes. No duplicate writes.

## Human review

Each run writes review files to `review_output_dir`:

- `all_matches.csv` — every proposed executive/company match
- `low_confidence_matches.csv` — accepted fuzzy matches below the review cutoff
- `unmatched_companies.csv` — executives whose company could not be matched

By default, `review_required: true` blocks uploads until you check those files and re-run with `--approve-review`. `--dry-run` still skips Firebase writes and is useful for testing the parsing flow.

## File formats

The script auto-detects the format of each Excel file:

| Format | Columns | Party data |
|--------|---------|------------|
| `simplified_with_party` | `NAME`, `COMPANY`, `JOB TITLE`, `REP AMOUNT`, `DEM AMOUNT` | Yes — uploaded |
| `simplified_no_party` | `NAME`, `COMPANY`, `JOB TITLE`, `AMOUNT` | No — identity only |
| `raw_fec` / `summary` | FEC raw or company-level summary | Skipped |

## Fuzzy matching

Executive company names from the files are matched to Firebase company names with **rapidfuzz** (ratio scorer). The threshold is set in config as `fuzzy_match_threshold` (default `0.75`). Executives whose company name does not match any Firebase company above that threshold are **skipped** and reported in the log.

## Config options

| Option | Description |
|--------|-------------|
| `exec_files_dir` | Path to the `Exec Master List` folder containing year subfolders. |
| `manifest_path` | Path to the manifest JSON that tracks processed files and file signatures (default `processed_files.json`). |
| `review_output_dir` | Directory where human-review CSV files are written (default `review_output`). |
| `review_required` | If `true`, real uploads stop after generating review files until you re-run with `--approve-review`. |
| `firebase.credentials_path` | Path to Firebase service account JSON. |
| `firebase.database_url` | Realtime Database URL (e.g. `https://your-project.firebaseio.com`). |
| `firebase.companies_collection` | Key for companies in Realtime DB (default `companies`). |
| `firebase.executives_collection` | Key for executives in Realtime DB (default `executives`). |
| `firebase.company_name_field` | Field in each company node for the display name (e.g. `name`). |
| `firebase.company_id_field` | Optional: use this field as `company_id` instead of the node key. |
| `fuzzy_match_threshold` | Min similarity 0–1 for accepting a match (default `0.75`). |
| `dry_run` | If `true`, no Firebase writes (same as `--dry-run`). |
