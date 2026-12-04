# EOD -> Master Report automation

Agents send their EOD workbook; this tool appends the rows to the four data tabs of the master
(`C&D Orders`, `Sourcing Open Order`, `HCROT`, `Hisco-Shopify`). Every summary tab (Dec'2026, Daily,
Weekly, 2024-2026 ...) is a COUNTIFS formula over those tabs, so they update by themselves.

| File | Purpose |
|---|---|
| `eod_core.py` | All logic (parse EOD, de-duplicate, append to the xlsx). Layout/name settings are at the top. |
| `update_master.py` | CLI + GitHub Actions entry point |
| `app.py` | Streamlit page: drop files -> preview -> apply -> download / commit |
| `gh_sync.py` | Load / commit the master through the GitHub API (used by `app.py`) |
| `.github/workflows/update_master.yml` | Runs the CLI whenever `eod_inbox/*.xlsx` is pushed |

## Setup
1. Put the master at `master/Hisco_OS_Shopify_Order_Entry_Review_Report.xlsx` (path set in the workflow / `MASTER_PATH`).
2. **Use Git LFS for the master** (`git lfs track "master/*.xlsx"`). It is ~10 MB and changes daily; plain Git would grow ~2.5 GB/year.
3. Streamlit Cloud -> *Secrets*:
   ```toml
   GITHUB_TOKEN = "ghp_..."        # fine-grained token, Contents: read/write on this repo
   GITHUB_REPO  = "your-org/your-repo"
   MASTER_PATH  = "master/Hisco_OS_Shopify_Order_Entry_Review_Report.xlsx"
   APP_PASSWORD = "choose-one"     # optional
   ```
   Note: the GitHub contents API does not work with LFS-tracked files; if you use LFS, use the Download button
   (or the Actions route) instead of "Commit to GitHub".
4. Local run: `pip install -r requirements.txt` then `streamlit run app.py`
   or `python update_master.py --master master/<file>.xlsx --inbox eod_inbox [--dry-run]`.

## Rules the code applies (all editable in `eod_core.py`)
* Sections inside an EOD file are found by their header row (`Date | Name | Task ...`), so Stephanie's C&D+HCROT
  and Ailyn's Sourcing+C&D layouts both work.
* Duplicates: a row is skipped if an identical row (date, agent, email, order, status, comment ...) is already in the
  master. Re-running the same file adds nothing; genuine repeats inside one file are kept.
* Year / Month (`Dec'26`) / Week are generated. Week = Mon-Sun, Week 1 contains the 1st of the month.
* Ailyn's `Inventory Allocation` task is written as `Sourcing Open Order` (the label the report counts).
* `C&D Orders Cancelled` -> `C&D Orders Canceled` (the report only counts the second spelling).
* Agent names follow the master (`JOMARI SARMIENTO` in capitals).
* The `Daily` date cell (B4) of the current month tab is moved to the newest EOD date.

## Safety
The master contains ~34 charts. The tool therefore edits the xlsx XML directly (only the target data tabs,
`workbook.xml` and the summary date cell change); charts, formatting and formulas are untouched. Cached formula values
refresh when the file is opened in Excel (the workbook is flagged to recalculate on load).

## Known limits
* A *corrected* resubmission is appended next to the original rather than replacing it. The preview warns when
  an agent already has rows for that date in the master.
* A new month needs its summary tab (e.g. `Jan'2027`) created in the master first; data rows are appended either way.
* The `Hisco-Shopify` EOD format is assumed (headers = the master's column names) - no sample was available.
