# Branch Data Dashboard — Data Build Guide

This project is a static web dashboard ([index.html](./index.html)) that loads all branch CSV and Excel files from `./data/` via a pre-built JavaScript bundle ([data-bundle.js](./data-bundle.js)) for instant loading both locally and in production.

## Project Structure

```text
.
├── data/                    # Source CSV & Excel (.xlsx) files grouped by branch
│   ├── BAN/
│   │   ├── 04-12-26/
│   │   ├── 11-12-26/
│   │   └── week3/
│   ├── BAT/
│   └── ... (24 branch folders)
├── build-data.py            # Script that compiles ./data/ into data-bundle.js
├── data-bundle.js           # Auto-generated data bundle loaded by index.html
├── index.html               # Dashboard UI
└── google-apps-script.gs    # Optional Google Drive / Apps Script backend
```

## Requirements

- **Python 3.10+** (uses only Python's built-in standard library — no `pip install` needed)
- **Git** (for pushing updates to production)

---

## How to Add New Data & Build It Into the System

### 1. Add your new data files

Place your new `.csv` or `.xlsx` files inside the matching branch folder under `data/`:

```text
data/<BRANCH_CODE>/<DATE_OR_WEEK_FOLDER>/<file>.csv
```

Example:

```text
data/BAN/18-12-26/tiktok_location_search_2026-12-18T08-00-00-000Z.csv
data/BAT/18-12-26/tiktok_skincare_2026-12-18T08-05-00-000Z.csv
```

> **Note:** If a folder contains both `example.csv` and `example.xlsx` with the same filename, `build-data.py` automatically skips the `.xlsx` file to avoid duplicate records.

### 2. Run the build script

From the project root directory, run:

```powershell
python build-data.py
```

This scans every folder in `./data/` and regenerates `data-bundle.js`. You should see a summary like:

```text
Built ...\data-bundle.js
  Branches: 24
  Files processed: 182 (skipped 3 duplicate .xlsx with matching .csv)
  Total records: 14,699
  Columns (12): ['Branch', 'Folder', 'Date', 'Nickname', 'Username', 'Location', 'Followers', 'Likes', 'Bio', 'ProfileURL', 'AvatarURL', 'File']
  Bundle size: 8.91 MB
```

### 3. (Recommended) Bump the cache version in `index.html`

To make sure browsers in production immediately fetch the newly built `data-bundle.js` instead of using a cached copy, update the `?v=` version in `index.html`:

```html
<script src="./data-bundle.js?v=20261218"></script>
```

### 4. Test locally

Open `index.html` directly in your browser, or start a quick local server:

```powershell
python -m http.server 8000
```

Then visit `http://localhost:8000` and verify the updated file/row count and new date entries.

### 5. Deploy to production

Commit the new files in `data/`, the rebuilt `data-bundle.js`, and `index.html`, then push to `main`:

```powershell
git add data/ data-bundle.js index.html
git commit -m "Add 18-12-26 data and rebuild data-bundle.js"
git push origin main
```

> **Windows TLS tip:** If `git push` fails with `schannel: SEC_E_UNTRUSTED_ROOT`, push using Git's OpenSSL backend instead:
> ```powershell
> git -c http.sslBackend=openssl push origin main
> ```

---

## How `build-data.py` Processes Data

- **Branch name:** Taken from the top-level folder name inside `data/` (e.g. `BAN`, `BAT`, `PNP`).
- **Folder label:** Relative subfolder path inside the branch folder (e.g. `11-12-26`, `week3`).
- **Date extraction priority:**
  1. ISO date (`YYYY-MM-DD`) found in the filename (e.g. `2026-12-11`).
  2. `DD-MM-YY` or `DD-MM-YYYY` found in the subfolder name (e.g. `11-12-26`).
  3. File last-modified date as a fallback.
- **Supported formats:**
  - Standard tabular `.csv` (UTF-8) and `.xlsx` files.
  - Custom multi-header **Target Customer** Excel forms (automatically detected and mapped to `Nickname`, `Location`, and `Bio`).
- **Temporary Excel lock files** starting with `~$` are automatically ignored.
