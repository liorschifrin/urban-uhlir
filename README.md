# Démos CSV downloader

## What's in this repo

| Path | What it is |
|---|---|
| `download_categories.py` | Sequential downloader with subcategory fallback (recommended; see below) |
| `export_demos.py` | Concurrent downloader for categories 2/3/4 (fails on large categories with 504s) |
| `update_workbook.py` | Copies the empty template and fills its `produkty` tab from a downloaded CSV |
| `excel/Example Search Enabled.xlsm` | **Empty template**: the product-search workbook with macros and formulas but no products |
| `make_empty_template.py` | Rebuilds the empty template from a workbook that contains products |
| `vba/` | The workbook's macros as text, exported by `export_vba.py`, for reading and reviewing changes |
| `export_vba.py` | Re-exports `vba/` from the template after macros change in Excel |

Downloaded CSVs (`Demos_recursive_*/`, `Demos_combined_*.csv`), generated workbooks (`output/`) and `.env` are not committed. The supplier's price list never goes into git; anyone with an account can download it again.

## Setup

```sh
python3 -m venv venv
source venv/bin/activate              # Windows: venv\Scripts\activate
python -m pip install -r requirements.txt -r requirements-dev.txt
python -m unittest discover -s .      # offline checks, no account needed
```

For `download_categories.py`, put your Démos login in a file named `.env` in this folder (it is ignored by git). `export_demos.py` reads the same variables from your shell instead (see below):

```
DEMOS_USERNAME=your-username
DEMOS_PASSWORD=your-password
```

## Typical update

```sh
python download_categories.py                       # creates Demos_recursive_<timestamp>/combined.csv
python update_workbook.py Demos_recursive_<timestamp>/combined.csv
# -> output/Example Search Enabled_<timestamp>.xlsm
```

`update_workbook.py` never modifies the template, and refuses a template whose `produkty` tab already has products (so a filled output can't be used by mistake). In the copy it:

- fills `produkty` columns A–M from the CSV's first 13 columns. The other CSV columns (bundle items) are not used by the workbook. The status cells in columns O–P are kept.
- keeps one row per product. Démos repeats a product once per catalogue group and bundle item; rows with the same code **and** name are reduced to the first. In columns A–M those repeats differ only in the catalogue group, never in price. Products that share a name but have **different** codes are all kept, since either could be the current one, and the search shows both codes.
- writes the category names from `CATEGORY_NAMES` (Category 2 → "Kování a doplňkový materiál", ...) into column A, grouping rows by category, as the `produkty!P2` check requires.
- adds any new category names to the `nastavení` dropdown list (A3:A60).
- marks the workbook to recalculate formulas on first open.

Macros, formulas, formatting, validation and other sheets are copied unchanged. Whole-number values (product codes, group codes, discounts) are stored as numbers; everything else is stored as text, as in the original. It uses only the Python standard library.

## How the workbook works

On `kalkulace`, rows 34–83 are the order lines. Clicking or typing in column C (**popis**) opens the search pop-up (`frmProductPicker`). Choosing a product makes the macro write the product **code** into column B (**kód**) and the name into C. Everything else follows from formulas:

- AI (helper) = `MATCH(B, produkty!D:D, 0)`: the product's row in `produkty`
- D (list price), E (my discount) = `INDEX(produkty!I/K, AI)`
- K–AH = prices and totals

Column B is the key, so it stays a typed value rather than a formula: a formula would need to find the code from the name, and names are not unique (see above). You can still type or paste a code into B by hand; D, E and the totals update.

## Editing the macros

The real macros live inside `excel/Example Search Enabled.xlsm` (in its `vbaProject.bin`). `vba/` is a text copy of them, for reading, reviewing changes on GitHub, and editing with a coding assistant. A test (`test_vba_in_sync.py`) fails if the two ever differ.

**Change made in Excel** (simplest):

1. Open `excel/Example Search Enabled.xlsm`, then Tools → Macro → Visual Basic Editor (Windows: Alt+F11). Edit and save.
2. Run `python export_vba.py` to refresh `vba/`.
3. Commit both the workbook and `vba/` on a branch (see "Working with git").

**Change written in `vba/`** (e.g. by a coding assistant):

1. Edit the file in `vba/`.
2. Bring it into Excel. Open the template's Visual Basic Editor, then:
   - `modProductPicker.bas`: right-click the old module → Remove (don't export), then File → Import File… and choose the edited file.
   - `Sheet*.cls`, `ThisWorkbook.cls`, `frmProductPicker.frm`: open the existing module, select all its code, and paste the new code, leaving out the `Attribute VB_...` lines at the top. The search form builds its controls in code at run time, so all of it can be changed this way.
3. Save the workbook, run `python export_vba.py`, check that `git diff vba/` shows only your change, and commit.

Keep the template empty: if you add products while testing, run `make_empty_template.py` before committing, or don't save. The macro already handles Mac and Windows: its only Windows API calls (screen DPI, for positioning the pop-up) are inside `#If Mac Then ... #Else`.

## Working with git (for teammates new to it)

Install [git](https://git-scm.com/downloads) and the [GitHub CLI](https://cli.github.com/), then sign in once with `gh auth login` (choose GitHub.com → HTTPS → log in with a web browser). Ask the repo owner to add you as a collaborator first.

**1. Get the repo (once):**

```sh
gh repo clone liorschifrin/demos-python-export
cd demos-python-export
```

**2. Before starting any change, update and make a branch.** A branch is your own copy of the project where changes don't affect anyone else until they're reviewed.

```sh
git switch main
git pull                                  # get everyone else's latest changes
git switch -c fix-search-accents          # new branch; name it after your change
```

**3. Make your change**, then see what changed:

```sh
git status                                # which files changed
git diff                                  # the exact lines (workbooks just show "binary")
```

**4. Save a snapshot (commit)** with a short description:

```sh
git add vba/modProductPicker.bas "excel/Example Search Enabled.xlsm"   # or: git add -A for everything
git commit -m "Ignore accents when searching product names"
```

Commit as often as you like; each commit is a checkpoint you can return to.

**5. Upload your branch (push):**

```sh
git push -u origin fix-search-accents     # first push of a branch; afterwards just: git push
```

**6. Open a pull request (PR)** so someone can review before it goes into `main`:

```sh
gh pr create --fill                       # or open the link git printed, in your browser
```

Describe what you changed and how you tested it (e.g. "searched for 'zavesy' in Excel on Mac, the pop-up found Závěsy"). If a reviewer asks for changes, edit, commit and `git push` again on the same branch; the PR updates itself. Once approved, click **Merge** on GitHub, then locally run `git switch main && git pull`.

**Good to know**

- Two people can't both change the workbook and merge cleanly: git can't combine two edited `.xlsm` files, only pick one. Tell the team before editing the template, and keep PRs that touch it small and quick.
- Never commit `.env` or downloaded data; `.gitignore` already blocks them. Check `git status` before committing.
- Made a mess before committing? `git restore <file>` throws away your changes to that file. Unsure about anything, ask before using commands with `--force` or `reset`.

## Downloading

Downloads categories **2, 3, and 4 concurrently**, adds a Category column on the left, and saves **one combined CSV**. Optionally fills an Excel template's existing Data tab and saves a new workbook copy.

## 1. Install requirements

Requires Python 3.9 or newer. Open a terminal in this `demos-python-export` folder:

```sh
python -m pip install -r requirements.txt
```

On macOS/Linux, use `python3` instead of `python` if necessary. On Windows, `py` can also be used. If dependencies are missing, the script prints the installation command for the Python interpreter you used.

## 2. Set credentials in your shell

Windows PowerShell:

```powershell
$env:DEMOS_USERNAME = 'your-username'
$env:DEMOS_PASSWORD = 'your-password'
```

macOS/Linux (zsh/bash):

```sh
export DEMOS_USERNAME='your-username'
export DEMOS_PASSWORD='your-password'
```

These variables apply to the current shell and programs launched from it. The script never writes credentials to files or prints them. Commands containing literal passwords may remain in your shell history.

## 3. Run

Combined CSV only:

```sh
python export_demos.py
```

Combined CSV plus an Excel copy:

```sh
python export_demos.py --excel "../calculation kitchen 260217.xlsm"
```

Use quotes around file paths containing spaces. An absolute Excel path also works on Windows or macOS. Run `python export_demos.py --help` to see options. `--timeout 600` controls seconds of network inactivity; `--alternative-units` switches units.

## Easy settings at the top of export_demos.py

```python
CATEGORIES = [
    (2, 'Category 2'),
    (3, 'Category 3'),
    (4, 'Category 4'),
]
CATEGORY_COLUMN = 'Category'
DATA_SHEET = 'Data'
CSV_FILENAME = 'Demos_combined_{timestamp}.csv'
EXCEL_FILENAME = '{workbook}_with_Data_{timestamp}{extension}'
```

Change each pair's first value to select an ID and its second value to choose the label added to that category's rows. Downloads run concurrently, but the combined CSV follows this list's order. Individual CSVs are temporary and removed automatically.

Outputs go into your terminal's current folder. You can put a path in a filename setting; use forward slashes for portability. `{timestamp}` is replaced with a UTC timestamp. Excel also supports `{workbook}` (source filename without extension) and `{extension}` (`.xlsx` or `.xlsm`). Keep `{extension}` to preserve macros. Existing output files are never overwritten.

## Prepare the Excel template once

1. Create a worksheet named **Data**, preferably on the far left. The script keeps the template's tab order.
2. Put the combined CSV's exact column headers in row 1, starting at A1. The first is **Category**, followed by the original download headers in their original order. Run CSV-only mode first to see the required headers.
3. Leave the rest of Data empty. Ordinary cell formatting is fine; use unmerged cells rather than an Excel Table.
4. Define named ranges such as `ProductNames = Data!$C$2:$C$10000`, using the appropriate column and enough rows for your data.
5. In other sheets, use `=ProductNames` as a List data-validation source. Save the template.

The script checks that Data exists and contains only headers before downloading. It checks exact header agreement after download, then fills rows starting at row 2. If headers differ, the combined CSV is still saved and the workbook is not exported.

Only Data's cell area and used-range dimension are updated. Its original header formatting is retained. Other sheets, validation, named ranges, macros, and package parts remain unchanged. The script does not move tabs, expand named ranges, or resize Excel Tables. Imported values are text so product codes and leading zeros survive. Excel performs any formula recalculation when opened.

Always supply the **empty template**, rather than a previously filled output. The original workbook is never modified. Both `.xlsx` and `.xlsm` are supported; old `.xls` and binary `.xlsb` files are not.

## Troubleshooting and verification

- Missing credentials: set both environment variables in the same terminal used to run Python.
- Missing Data tab or values below its headers: prepare/use the empty template.
- Existing output: keep `{timestamp}` or change the configured filename.
- Close an output workbook in Excel if Windows reports a permission error.
- Network/login failure: check credentials and website access. Direct HTTP login may fail if the website requires browser authentication.

There are no automatic export retries. Server generation may continue after a timeout, and the website may reject concurrent requests. Live authentication and server concurrency still require verification with your account; offline checks do not establish full catalogue coverage.

Offline checks (no credentials or network needed):

```sh
python -m unittest discover -s .
```

## Sequential downloader with subcategory fallback

`download_categories.py` is standalone: it contains its own login, export, and CSV-reading helpers and does not need `export_demos.py`. It still requires the `requests` and `beautifulsoup4` packages and the same credential environment variables. You can copy it to another folder and install its dependencies with:

```sh
python -m pip install "requests>=2.32,<3" "beautifulsoup4>=4.12,<5"
```

Run it with:

```sh
python download_categories.py
```

On macOS/Linux, use `python3` if needed. It starts with IDs **2, 3, and 4**, one at a time. If an export receives an HTTP **5xx server error** (including 504), or the explicit export-selection-limit rejection, it tries each direct child sequentially. Failed children are split again until a download succeeds or there are no children left. A successful parent ends that branch. Failed leaves are reported and the remaining categories continue.

Settings at the top include starting IDs/labels, the Category column name, output folder name, timeout, and the slow-failure threshold. `--alternative-units` and `--timeout 600` are available. This script has no Excel option.

Each new run folder contains:

- `downloads/category_ID.csv`: every successfully downloaded original CSV, including any file later rejected for mismatched headers.
- `combined.csv`: all accepted downloads, with the root label (Category 2/3/4 by default) in the first column. Existing duplicate product/category memberships are retained. No combined file is created when there are no usable downloads.
- `attempts.csv`: timing, outcome, originating root, source category, filename, and error for every completed or interrupted attempt.
- `slow_server_failures.csv`: **only failed server attempts taking more than 30 seconds**, including generation and download. Created only if there are qualifying failures. Successful slow exports are not included.
- `report.json`: all failures, unresolved branches, fallback warnings, successful files, and combined row count.
- `category_map.json`: hierarchy snapshot used for the run.

The hierarchy is read from the authenticated website before exporting. If you have a saved map from an earlier run, you can explicitly use it instead:

```sh
python download_categories.py --category-map "previous_run/category_map.json"
```

Saved maps may become stale. A failure during login or initial hierarchy discovery stops before any category exports. During exports, authentication errors and HTTP 429 rate limits stop new requests and save partial results. Client-side connection/timeouts and local file/CSV errors are reported without expanding their branches: they do not confirm a server rejection. The script does not automatically repeat the same failed category.

Pressing Ctrl+C during exports still saves a report and combines completed downloads. Completed attempt logs and individual CSVs are saved as the run progresses; abrupt process termination or power loss may prevent the final merge/report.

**Coverage caveat:** subcategory exports can omit products assigned only to a failed parent. `fallback_branches` identifies these parents; successful children do not prove complete coverage. `categories_not_individually_attempted` also includes children skipped because their parent succeeded, so that list alone does not indicate missing data. Exit code 2 means at least one attempt failed or the run was interrupted; 0 means all requested root exports succeeded, and 1 indicates a setup/unhandled error.

Offline tests cover nested fallback, terminal failures, retained CSVs, slow-failure logging, rate limits, interruption, and hierarchy parsing. Live server exports still require your account to verify.
