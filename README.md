# Excel Report Comparator

Compare two Excel reports and see exactly what was added, deleted or changed - with a formatted Excel export.

Part of the **Finance Productivity Toolkit**. This app is fully independent - you can copy this folder anywhere and run it on its own.
Built with PySide6 (dark mode by default, light mode toggle top-right). Libraries: pandas, openpyxl, numpy.

## Screenshots
Dark mode (default) and light mode:

![Dark mode](screenshots/dark_mode.png)
![Light mode](screenshots/light_mode.png)

The **Light mode / Dark mode** button is in the top-right corner of the window.

## Features
- Compares worksheets with the same name (case-insensitive). Sheets that exist in only one file are listed in the summary.
- **Key column** (e.g. `Account`) matches rows; rows only in B are **added**, only in A are **deleted**. Without a key, rows are matched by position (Row 2 with Row 2...). Duplicate keys are handled (`x`, `x (#2)`).
- Every changed cell gets old value, new value, **absolute difference**, **% difference** (blank when the old value is 0) and a status: Increase / Decrease / Text changed / Value added / Value removed.
- **Missing values** (blank cells in either file) are reported separately.
- Columns that exist in only one file are noted.
- **Export** creates: *Summary*, *Changes*, *Added rows*, *Deleted rows*, *Missing values*, and a *Diff <sheet>* grid per sheet. Conditional formatting: **green = positive change, red = negative change, grey = unchanged, amber = text change**. The grid shows number differences (new - old) or `old -> new` for text.

## How to use
1. Choose **File A** (older) and **File B** (newer) - try `sample_data/Report_v1.xlsx` and `Report_v2.xlsx`.
2. Pick the key column (the first common column is pre-selected) or *match rows by position*.
3. **Compare**, browse the tabs, then **Export formatted Excel...**.

## Install and run

Requires **Python 3.13** (earlier 3.10+ versions should also work, but 3.13 is what this was tested on).

### Any terminal
```bash
cd Excel_Report_Comparator
pip install -r requirements.txt
python main.py
```

### VS Code
1. **File > Open Folder...** and choose this `Excel_Report_Comparator` folder.
2. Select your Python 3.13 interpreter (`Ctrl+Shift+P` > *Python: Select Interpreter*).
3. In the VS Code terminal run `pip install -r requirements.txt`.
4. Open `main.py` and press the **Run** triangle (or `F5`).

### Spyder
1. In Spyder, open `main.py` (**File > Open**).
2. In the IPython console run: `%pip install -r requirements.txt` (use the file's full path if the console is in another folder).
3. Press `F5` to run the file. Closing the window ends the program.
4. If the window does not appear or the console complains about Qt, use **Run > Configuration per file > "Execute in an external system terminal"** and run again. (Spyder uses its own Qt libraries, which can clash with PySide6 in the built-in console.)

Logs are written to `app.log` in this folder and shown in the console.

## Files
| File | Purpose |
|------|---------|
| `main.py` | Starts the app (sets up logging, creates the window) |
| `gui.py` | The PySide6 window - buttons, tables, dialogs |
| `core.py` | All the real logic. No GUI code, so it is easy to read and test |
| `theme.py` | Dark/Light styling and the theme toggle button (same file in every project) |
| `sample_data/` | `make_samples.py` creates `Report_v1.xlsx`, `Report_v2.xlsx` (planted differences) and `Comparison_Result.xlsx` is an example export |
| `tests/` | pytest tests (`shot_setup.py` is only used to take the screenshots) |

## Run the tests
```bash
python -m pytest tests
```
Tests cover the logic in `core.py` (7 tests). They use temporary files, never your own data.

## Notes and limitations
- Numbers must be real numbers in Excel to get differences; numbers stored as text are compared as text.
- Formulas are compared by their last saved (cached) result, as pandas reads them.
- The on-screen tables show the first 2,000 rows per tab; the export contains everything.
- Screenshots were captured from the real window using synthetic sample data.

See [CHANGELOG.md](../CHANGELOG.md).
