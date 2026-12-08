# Urban Uhlíř: Démos price list and kalkulace workbook

A small desktop app (Czech and English, Mac and Windows) that:

1. downloads the Démos price list,
2. creates the `kalkulace` Excel workbook with that price list in it, and
3. installs the Excel add-in whose side panel searches the price list and inserts products into the workbook.

There are no macros anywhere: the workbooks are plain `.xlsx` files and the search is the add-in.

## What's in this repo

| Path | What it is |
|---|---|
| `app.py` | The desktop app |
| `download_categories.py` | Downloads Démos categories 2, 3 and 4 into one combined CSV |
| `update_workbook.py` | Copies the template and fills its `produkty` tab from that CSV |
| `excel_addin.py` | Installs the add-in for Excel, and makes workbooks open its panel |
| `excel/*.xlsx` | **The templates**: `Kalkulace.xlsx` (empty) and `Kalkulace - Kitchen.xlsx` (the usual kitchen items listed), each with formulas and 20 sample products |
| `excel/sample_products.csv` | The sample products the templates hold |
| `make_template.py` | Makes a template from any workbook (e.g. a filled one), with the sample products |
| `addin/` | The Excel add-in: the search panel (see "Search panel") |
| `build_app.py`, `.github/workflows/build-app.yml` | Package the app as a Mac `.app` and Windows `.exe` |
| `handover/` | The instructions given to users with the app (Czech and English) |
| `DEMOS_EXPORT_CONTEXT.md` | Notes on how the Démos website's export works |

Downloaded CSVs (`Demos_recursive_*/`), generated workbooks (`output/`) and `.env` are not committed. The supplier's price list never goes into git; anyone with an account can download it again.

## Setup

Requires Python 3.9 or newer. In a terminal in this repo's folder:

```sh
python3 -m venv venv
source venv/bin/activate              # Windows: venv\Scripts\activate
python -m pip install -r requirements.txt -r requirements-dev.txt
python -m unittest discover -s .      # offline checks, no account needed
python app.py                         # the desktop app
```

Put your Démos login in a file named `.env` in this folder (or let the app ask for it). It is ignored by git, and the script never prints it:

```
DEMOS_USERNAME=your-username
DEMOS_PASSWORD=your-password
```

## Desktop app

```sh
python app.py
```

One window, three steps, and a **Language** switch (Czech is the default; the choice is remembered):

1. **Price list from Démos.** Shows when the latest price list was downloaded and how many items it has. **Download new price list** signs in to demos24plus.com and downloads everything, showing a percentage and the elapsed time; the same button then reads **Stop download**. Stopping is immediate: a request already sent to Démos finishes in the background and everything downloaded so far is kept. The first download asks for the Démos login and saves it to `.env`; **Change…** changes it.
2. **Excel workbook with the price list.** **Template** chooses the workbook to start from: every `.xlsx` in the templates folder is listed, and **Add…** turns any kalkulace workbook into a template (see "Templates"). **Use price list** lists every complete download (newest first) plus **Download a new price list and use it**. **Create Excel workbook** fills a copy of the chosen template and offers to open it. The last workbook created can be opened or shown in its folder.
3. **Product search in Excel.** **Install add-in** installs the search panel for Excel on this computer (once per computer; Excel must be restarted afterwards).

The line at the bottom says what the app is doing; **Show details** opens the full log.

The **Advanced** menu has: change the Démos login, open the selected template in Excel, open the templates folder, restore the original templates, open the data folder, open the latest download's folder.

A download is *complete* when it finished and has products. If some categories could not be downloaded it is still offered, with a note, and the app asks before using it.

Where the app keeps things:

| | Run from the repo | Packaged app |
|---|---|---|
| Templates | `excel/` | `Documents/Urban Uhlir/Templates` |
| Downloads (`Demos_recursive_*`) | repo folder | `Documents/Urban Uhlir` |
| Created workbooks | `output/` | `Documents/Urban Uhlir/output` |
| Login (`.env`), language and chosen template (`settings.json`), `known_too_big.json` | repo folder | `Documents/Urban Uhlir` |

"Documents" here is the `Documents` folder in the user's home folder. On a Windows PC where OneDrive or the company redirects Documents, that is a different folder from the one Explorer shows; the app's **Show in folder** and Advanced → Open the data folder always lead to the right one.

The packaged app ships with the templates in `excel/`. On first launch it copies them into its Templates folder, where the user can change them (Advanced → Open the selected template in Excel). After that it leaves them alone, with one exception: when a release ships changed templates, raise `TEMPLATES_VERSION` in `app.py` and the shipped templates replace the user's same-named ones once. A template replaced this way is first moved to `Templates/Previous versions`, so nothing is lost. If a template can't be replaced (on Windows, when it is open in Excel), it stays as it is, the app says so, and the update is tried again at the next start. Templates the user added are never touched. Advanced → Restore the original templates does the same on request.

On a Mac with Homebrew Python, Tk is a separate install: `brew install python-tk@3.14` (use your Python version). The python.org installers for Mac and Windows include it.

### How the code fits together

The app is a window on top of the same scripts you can run from the terminal; it doesn't contain its own download or Excel logic.

```
app.py  (Tkinter window, runs each task on a background thread)
 ├─ download_categories.run()         → Demos_recursive_<time>/combined.csv, report.json
 ├─ update_workbook.update_workbook() → output/Kalkulace <date time>.xlsx
 └─ excel_addin.install()             → the add-in's manifest, where Excel looks for it
```

The scripts report progress through a callback, and `download_categories` checks a stop signal between categories. The workbook is edited directly as the zipped XML files an `.xlsx` consists of, so Excel isn't needed and formatting, formulas and validation stay unchanged. All of the app's texts are in the `TEXT` table at the top of `app.py`, Czech and English side by side.

### Installing the add-in

`excel_addin.install()` writes the add-in's manifest (the hosted one, see "Hosting") where Excel reads sideloaded add-ins:

- **Mac:** `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/urban-uhlir-product-search.xml`. That folder belongs to Excel, so macOS asks the user once whether the app may access data from other apps. If they refuse, the app saves the file in its data folder, opens both folders and asks the user to drag it across.
- **Windows:** the manifest goes to `%LOCALAPPDATA%\Urban Uhlir`, and a value under `HKCU\Software\Microsoft\Office\16.0\WEF\Developer` points to it. Nothing needs administrator rights.

Excel only looks for add-ins when it starts, so it must be quit and reopened once.

### Packaged app

The **Build app** GitHub Action builds the app for both systems on every pull request, and on request: **Actions** tab → **Build app** → **Run workflow**. When it finishes, download `Demos-Katalog-mac` (Apple Silicon), `Demos-Katalog-mac-intel` (Intel Macs) or `Demos-Katalog-windows` from the run's **Artifacts** section. Each zip holds the app and the user instructions from `handover/`. Pushing a tag such as `v2.0` also attaches both zips to a GitHub release.

To build locally instead: `python build_app.py` (output in `dist/`). It only builds for the system you run it on. [PyInstaller](https://pyinstaller.org) bundles Python, the scripts, their packages, the template and the add-in's manifest into one app; users don't need Python.

**Making a release** (after merging the changes into `main`): on GitHub open **Releases** → **Draft a new release** → **Choose a tag**, type a new version such as `v2.1` and pick **Create new tag**, keep *Target* as `main`, add a title and notes, and click **Publish release**. Publishing the tag starts **Build app**, which attaches `Demos-Katalog-mac.zip`, `Demos-Katalog-mac-intel.zip` and `Demos-Katalog-windows.zip` to the release about five minutes later. Share the release page link.

The app is not code-signed, so the first launch needs one extra step:

- **Mac:** double-click the app, dismiss the warning, then System Settings → Privacy & Security → **Open Anyway** (macOS 15 and newer; on older versions right-click the app → **Open** → **Open**). macOS may also ask once to allow access to the Documents folder.
- **Windows:** unzip, open the `Demos Katalog` folder and run `Demos Katalog.exe`. If SmartScreen appears, click **More info** → **Run anyway**.

## Templates

A template is a kalkulace workbook with its formulas. The shipped ones hold **20 sample products** in `produkty` (names start with "UKÁZKA", codes 9900xx). Creating a workbook replaces whatever products the template holds with the real price list. The app ships with `Kalkulace.xlsx` (empty order lines) and `Kalkulace - Kitchen.xlsx` (the usual kitchen items already named in the order lines, to be matched to products with the search panel), and lists every `.xlsx` in the templates folder under **Template**; the choice is remembered.

- **To change the layout or formulas:** Advanced → Open the selected template in Excel, edit and save it. Keep the tab names `produkty` and `nastavení`, the `produkty` column headings, and the **kód** and **popis** headings on `kalkulace` (see "How the search finds its data").
- **To add a template:** **Add…** next to the template list, then pick any kalkulace workbook (`.xlsx`, or an old `.xlsm`). The app keeps a copy in the templates folder with its price list replaced by the sample products, without macros and without the results Excel stored for formulas (Excel works them out again on opening), so a filled workbook can be used; the original file is not changed. Everything else in it (layout, formulas, anything already typed into `kalkulace`) is kept. From the terminal: `python make_template.py "filled.xlsx" "excel/New name.xlsx"`.
- A workbook copied into the templates folder by hand is listed too, and is used as it is. It may even hold a whole price list: creating a workbook only ever copies the template, replaces the price list in the copy, and leaves the old list's texts out of it.
- Created workbooks are named after their template: `<template name> <date time>.xlsx`.

## From the terminal

```sh
python download_categories.py                       # creates Demos_recursive_<timestamp>/combined.csv
python update_workbook.py Demos_recursive_<timestamp>/combined.csv
# -> output/Kalkulace <date time>.xlsx
python excel_addin.py install                       # installs the add-in for Excel on this computer
```

`update_workbook.py` never modifies the template (`--template` picks another one). In the copy it:

- replaces the sample products with the real ones, filling `produkty` columns A–M from the CSV's first 13 columns. The other CSV columns (bundle items) are not used by the workbook. The status cells in columns O–P are kept.
- keeps one row per product. Démos repeats a product once per catalogue group and bundle item; rows with the same code **and** name are reduced to the first. In columns A–M those repeats differ only in the catalogue group, never in price. Products that share a name but have **different** codes are all kept, since either could be the current one, and the search shows both codes.
- writes the category names from `CATEGORY_NAMES` (Category 2 → "Kování a doplňkový materiál", ...) into column A, grouping rows by category, as the `produkty!P2` check requires.
- adds any new category names to the `nastavení` dropdown list (A3:A60).
- marks the workbook to recalculate formulas on first open.
- adds the reference that makes the add-in's panel open with the file, and leaves out macros if the template had any.

Formulas, formatting, validation and other sheets are copied unchanged. Whole-number values (product codes, group codes, discounts) are stored as numbers; everything else is stored as text, as in the original. It uses only the Python standard library.

## How the workbook works

On `kalkulace`, the rows under the **kód** and **popis** headings are the order lines: in the shipped templates rows 35–181, in four sections (A: 35–64, B: 66–163, C: 165–174, D: 176–181) with a heading row before each. The recap at the top adds sections A and B as **celkem materiál** and sections C and D as **celkem ostatní**. The search panel writes the product **code** into the kód column (B) and the name into popis (C). Everything else follows from formulas:

- AI (helper) = `MATCH(B, produkty!D:D, 0)`: the product's row in `produkty`
- D (list price), E (my discount) = `INDEX(produkty!I/K, AI)`
- K–AH = prices and totals

Column B is the key, so it stays a typed value rather than a formula: a formula would need to find the code from the name, and names are not unique (see above). You can still type or paste a code into B by hand; D, E and the totals update.

Two things to know about prices: products sold as "KOMPLET" sets have a unit price of 0 in Démos's export, and if two products shared a code the formulas would use the first one's price.

## Search panel (Excel add-in)

`addin/` is an Office add-in: a panel docked at the side of Excel that searches the price list and fills the order lines. It works in Excel for Mac, Windows and Excel on the web, and reads the products from the open workbook, so there is no server-side data. Its texts are Czech or English (⚙ at the bottom of the panel; Czech is the default).

**Using it.** Workbooks made by the app open the panel by themselves. Otherwise: Home tab → **Urban Uhlíř** group → **Product Search** (Czech Excel: **Hledání produktů**). Type keywords in any order (accents and case don't matter, name or code), then:

- Click a product, or choose it with **↑ ↓** and press **Enter**, to insert it. **Esc** clears the box.
- The product goes into the row of the selected cell when that row is an order line (any column); otherwise into the first empty order line. The line under the panel's search box says which. The selection then moves down to the next empty line, so you can keep typing.
- The code goes to column B (codes stored as text, such as `09461`, stay text), the name to C; the formulas do the rest.
- With an empty box the panel lists recently picked products; they also rank higher in results.
- Typos are tolerated when there are few exact matches (shown in italics: "zavs" finds "Závěs"). Dimensions match however they are written: `2800x2070`, `2800 x 2070`, `2800×2070`; also `9.5`/`9,5` and `32mm`/`32 mm`. Product names that start with the first keyword, and exact or leading code matches, are listed first.
- The catalog reloads by itself a moment after the price list tab changes.

### How the search finds its data

By **tab name**, with no named ranges:

- **Price list:** the tab named `produkty`. Row 1 is headings; products start in row 2 with the category in column A, code in D, name in E, price in I and unit in J.
- **Order lines:** the tab named `kalkulace`. The panel looks for the heading cells **kód** and **popis** side by side (accents and capitals don't matter). The order lines are the rows below them whose next cell to the right (the list price) holds a formula. A row there whose price cell is empty or holds text is a section heading or a spacer: it is skipped and never written to, and three of them in a row end the table, as does a row with another pair of these headings. An amount typed over the formula keeps its row an order line (except on the very first or last row of the table). If the headings appear more than once, the table with the most order lines is used.

Both tab names can be changed under ⚙ in the panel (**Price list tab**, **Order tab**). The names are saved in that workbook. The app itself always needs `produkty` and `nastavení` in its template.

### What's in `addin/`

| Path | What it is |
|---|---|
| `manifest.xml` | Tells Excel where the panel lives (`https://localhost:3000` for testing), with the Czech names |
| `web/` | The panel itself: plain HTML, CSS and JavaScript, no build step. `search.js` is the search, `workbook.js` the Excel reading and writing (Office.js), `i18n.js` the Czech and English texts, `taskpane.js` the panel |
| `scripts/server.mjs` | Local https server for testing (`npm start`) |
| `scripts/make-manifest.mjs` | Makes `manifest-hosted.xml` for a hosted copy (`npm run manifest -- <URL>`) |
| `dev/demo.html` | The real panel next to a pretend `kalkulace` sheet, to try in a browser without Excel |
| `test/` | Tests for the search (`search.test.mjs`) and for the Excel reading/writing against a fake workbook (`workbook.test.mjs`) |

### Trying it locally

Requires [Node.js](https://nodejs.org) 20 or newer. In a terminal in `addin/`:

```sh
npm install
npm test                 # search and workbook tests, no Excel needed
npm run certs            # once: makes and trusts a localhost certificate (asks for your password)
npm start                # serves the panel at https://localhost:3000; keep it running
```

Without Excel: `node scripts/server.mjs --http`, then open http://localhost:3000/dev/demo.html (add `?big` for 40,000 made-up products).

**Sideload on a Mac** (Excel for Mac):

1. Copy `addin/manifest.xml` into `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/` (create the `wef` folder if it isn't there). In Finder: Go → Go to Folder…, paste the path. Remove `urban-uhlir-product-search.xml` from there while testing: it is the same add-in, pointing to the hosted panel.
2. Quit and reopen Excel, open a workbook (e.g. `excel/Kalkulace.xlsx`).
3. Home tab → **Add-ins** (or Insert → Add-ins → My Add-ins) → under **Developer Add-ins** choose **Urban Uhlíř Product Search**. The **Product Search** button then appears on the Home tab.

`npm run sideload` does steps 1–2 for you (and `npm run stop` undoes it). On recent macOS, the terminal app may need permission to change Excel's folder (System Settings → Privacy & Security → App Management).

**Sideload on Windows:** `npm run sideload` registers the manifest and opens Excel.

**Excel on the web:** Insert → Add-ins (or Home → Add-ins) → More Add-ins → My Add-ins → **Upload My Add-in** → choose `manifest.xml`. The browser must trust the localhost certificate, so run `npm run certs` on that computer first.

After changing the panel's files, close and reopen the panel (or right-click it → Reload); Excel caches aggressively, so if a change doesn't show, quit Excel. Changing `manifest.xml` needs it sideloaded again, and a new `<Version>` so Excel drops its cached copy.

### Hosting

The panel is just static files, so any https host works and users only receive the manifest file, which the app installs for them.

**GitHub Pages (set up).** The **Publish add-in** workflow (`.github/workflows/pages.yml`) runs the add-in tests and publishes `addin/web/` whenever it changes on `main`, together with a manifest that points there:

- Panel: https://liorschifrin.github.io/urban-uhlir/taskpane.html
- Manifest: https://liorschifrin.github.io/urban-uhlir/manifest.xml
- **Tester kit:** https://liorschifrin.github.io/urban-uhlir/ is a page of step-by-step instructions for Mac and Windows with a download of `test-kit.zip`: the manifest, a test workbook (the template's sample products, panel opens with the file), and `Install for Windows.cmd` / `Uninstall for Windows.cmd`. It is a way to try the panel without the app. `addin/scripts/make_test_kit.py` builds it; the instructions and Windows scripts are in `addin/kit/`. The page must only ever hold sample products: the builder refuses a template whose `produkty` tab differs in any cell from what `sample_products.csv` gives, or that holds stored formula results or unused text (so: make templates with `make_template.py`, not by saving in Excel). The check cannot see everything: text or prices typed elsewhere in a workbook are the template's own content and pass. **A person has to look through a workbook before it is committed as a template**; never make a public template from a real quote, and a test checks every template in `excel/` the same way, since the repository is public too.

Changes to the panel reach users when the hosted files change (Excel may cache the panel until it is restarted). Users need an internet connection for the panel. Publishing needs **Settings → Pages → Source: GitHub Actions** once; **Actions → Publish add-in → Run workflow** publishes by hand.

**Moving to another host:** publish the contents of `addin/web/` there, change `ADDIN_URL` in `excel_addin.py` (and `npm run manifest -- https://<host>/<path>/` for a manifest file), release a new app, and have users press **Install add-in** again.

## Working with git and GitHub

You need [git](https://git-scm.com/downloads) installed and a GitHub account with access to the repo.

**1. Get the repo (once).** On https://github.com/liorschifrin/urban-uhlir, click the green **Code** button and copy the HTTPS link. Then in a terminal, in the folder where you want the project:

```sh
git clone https://github.com/liorschifrin/urban-uhlir.git
cd urban-uhlir
```

The first time you push, git asks you to sign in to GitHub: a browser window opens on Mac and Windows. If it asks for a password in the terminal instead, use a personal access token (GitHub → your picture → **Settings** → **Developer settings** → **Personal access tokens**), not your GitHub password.

**2. Before starting any change, update and make a branch.** A branch is your own line of work; nothing reaches `main` until it is reviewed.

```sh
git switch main
git pull                                  # get everyone's latest changes
git switch -c fix-search-accents          # new branch, named after your change
```

**3. Make your change**, then see what changed:

```sh
git status                                # which files changed
git diff                                  # the exact lines (workbooks just show "binary")
```

**4. Commit** (save a snapshot with a short description):

```sh
git add app.py excel/Kalkulace.xlsx              # or: git add -A for everything
git commit -m "Ignore accents when searching product names"
```

Commit as often as you like; each commit is a checkpoint you can return to.

**5. Push** (upload your branch to GitHub):

```sh
git push -u origin fix-search-accents     # first push of a branch; afterwards just: git push
```

**6. Open a pull request (PR)** so someone can review the change before it goes into `main`:

1. Go to https://github.com/liorschifrin/urban-uhlir. A yellow bar shows your recently pushed branch: click **Compare & pull request**. (If it isn't there, open the **Pull requests** tab → **New pull request**, keep *base* as `main` and choose your branch as *compare*.)
2. Write a title and describe what you changed and how you tested it, e.g. "searched for 'zavesy' in Excel on Mac, the panel found Závěsy".
3. Optionally pick a reviewer under **Reviewers** on the right, then click **Create pull request**.

If the reviewer asks for changes, edit, commit and `git push` again on the same branch; the PR updates itself.

**7. Merge.** Once approved, click **Merge pull request** → **Confirm merge** on the PR page, then **Delete branch**. Back in the terminal:

```sh
git switch main
git pull
```

**Good to know**

- Git can't combine two people's edits to the same `.xlsx`, only keep one of them. Tell the team before editing the template, and keep PRs that touch it small and quick to merge.
- Never commit `.env` or downloaded data; `.gitignore` already blocks them. Check `git status` before committing.
- To throw away uncommitted changes to a file: `git restore <file>`. Ask before using any command with `--force` or `reset`.

## Downloader details

`download_categories.py` is standalone: it has its own login, export and CSV-reading code. Run it with `python download_categories.py`. It starts with IDs **2, 3, and 4**, one at a time. If an export receives an HTTP **5xx server error** (including 504), or the explicit export-selection-limit rejection, it tries each direct child sequentially. Failed children are split again until a download succeeds or there are no children left. A successful parent ends that branch. Failed leaves are reported and the remaining categories continue.

**Categories that are too big.** The Démos server refuses some large categories (HTTP 504 after about 30 seconds). A category refused in 2 runs in a row is remembered in `known_too_big.json` (next to the run folders) and skipped straight to its subcategories, saving that wait. Skipped categories are listed as `skipped_as_too_big` in `report.json` and also count as fallback branches, since a parent can contain products none of its subcategories have. A successful download forgets a category, and remembered ones are tried again after 30 days. Use `--retry-too-big` to try them now. On first use, the list is learned from the earlier runs' reports.

Settings at the top include starting IDs/labels, the Category column name, output folder name, timeout, and the slow-failure threshold. `--alternative-units` and `--timeout 600` are available.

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
