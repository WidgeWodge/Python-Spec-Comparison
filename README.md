# Spec Comparison Tool

A Python script that compares an old and a new material specification (.xlsx) and reports what has changed, item by item.

Built with [pandas](https://pandas.pydata.org/) as a learning project.

## What it does

You pick two spec files. The script matches items by their ID and saves an Excel report with three sheets:

| Sheet | Contents |
|---|---|
| **Spec Changes** | Every value that changed, with one row per change: item ID, which spec changed, the old value and the new value |
| **Gap Data** | Items that are only in the new spec, so they haven't been migrated |
| **Deleted Data** | Items that are only in the old spec, so they were deleted, which shouldn't happen |

It also handles common problems in real exports:

- **Rows in a different order:** items are matched by ID, not by row position.
- **Numbers stored as text:** measurement columns are converted to numbers, so `"45"` and `45.0` aren't reported as a change. Values that can't be converted show up as blank, so bad data is visible.
- **Tiny decimal differences:** differences within a set tolerance (for example 2.8 vs 2.8000000001) are ignored.
- **Blank fields:** a field that's blank in both specs isn't reported, but a value that's been wiped (for example 5.0 changed to blank) is.

## Requirements

- Python 3
- pandas and openpyxl

Install the packages with:

```
py -m pip install -r requirements.txt
```

(If `py` isn't recognised on your machine, try `python` instead.)

## Usage

```
py compare.py
```

1. Pick the **old** spec in the first dialog.
2. Pick the **new** spec in the second dialog.
3. Choose where to save the report.

Cancelling any dialog stops the script cleanly. If the report file is already open in Excel, the script can't save over it. Close the file and run the script again.

## Configuration

Edit the **Settings** section at the top of `compare.py` to match your spec layout:

| Setting | What it does |
|---|---|
| `key` | The column used to match items between specs, e.g. `"ItemID"` |
| `numeric_columns` | Columns that hold measurements and should be compared as numbers, with tolerance |
| `tolerance` | Differences this small or smaller are ignored |

**Only list true measurements in `numeric_columns`.** Codes such as part numbers that have leading zeros (`00123`) must be left out, or they'll be converted to numbers and lose the zeros.

## Input file format

Both files must:

- be .xlsx files
- have the data on the first sheet, with column headings in the first row
- use the same column names
- have a unique ID column (the one set in `key`)