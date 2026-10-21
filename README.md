# Démos category exporter

Install dependencies:

```sh
python3 -m pip install -r demos-python-export/requirements.txt
```

Run from the project folder:

```sh
python3 demos-python-export/export_demos.py
```

The script prompts for your username and hidden password, downloads IDs 2, 3, and 4 separately, then combines them into a UTF-8 CSV. The first column is `Category`, containing `Category 2`, `Category 3`, or `Category 4`. Headers must match across downloads; inconsistent files stop processing.

It also saves a new copy of `calculation kitchen 260217.xlsm` with `Data` as the leftmost sheet. Original worksheets, data validation, styles, formulas, and other existing package parts are copied without reserializing them. Sheet-scoped names and view indices are adjusted for the inserted sheet. Source values are imported as text to retain product codes and leading zeros. The original workbook is unchanged. Both outputs get timestamped filenames alongside the original workbook.

Options:

```sh
python3 demos-python-export/export_demos.py --output combined.csv --excel-output updated.xlsm
python3 demos-python-export/export_demos.py --workbook "another workbook.xlsm" --alternative-units
```

`--username` or `DEMOS_USERNAME` can supply the username. Passwords are not stored. Existing output files are never overwritten; a source already containing a Data sheet is rejected. For refreshes, use the original workbook as the source. Temporary category downloads are removed after the run.

Defaults: customer discounts, all availabilities, basic units, group-code order. `--timeout` defaults to 600 seconds of network inactivity. There are no automatic retries; server generation may continue after a timeout. Direct HTTP login/download still needs live verification with your account. A successful download does not independently establish full catalogue coverage.
