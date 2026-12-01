# Spec comparison tool
# Asks the user to pick an old and a new spec (.xlsx), matches items by the
# ID column set in Settings, and saves a report with three sheets:
#   - Spec Changes: values that changed for items in both specs
#   - Gap Data:     items only in the new spec (not migrated)
#   - Deleted Data: items only in the old spec (deleted, which shouldn't happen)
# To use with a different spec layout, only the Settings section should need changing.

import sys
from tkinter import Tk, filedialog

import pandas as pd

# --- Settings ---
tolerance = 0.01  # Differences this small or smaller are ignored (floating-point noise)
numeric_columns = ["Length", "Width", "Height"]  # Measurements only; never codes with leading zeros
key = "ItemID"  # Column used to match items between specs

# --- Choose input files ---
# Hide tkinter's empty main window so only the file dialogs appear
root = Tk()
root.withdraw()

# Cancel returns an empty string, so stop cleanly instead of crashing in read_excel.
# Check after each dialog so the user isn't asked for a second file after cancelling.
old_file_path = filedialog.askopenfilename(title="Select Old Spec file", filetypes=[("Excel files", "*.xlsx")])
if not old_file_path:
    print("No old spec file selected. Exiting.")
    sys.exit()
new_file_path = filedialog.askopenfilename(title="Select New Spec file", filetypes=[("Excel files", "*.xlsx")])
if not new_file_path:
    print("No new spec file selected. Exiting.")
    sys.exit()

old_spec = pd.read_excel(old_file_path)
new_spec = pd.read_excel(new_file_path)

# --- Clean data types ---
# Exports sometimes store numbers as text, and "45" != 45.0 would show up as a
# false change. Anything that can't be converted becomes NaN, so bad data is
# visible rather than hidden. Only listed columns are converted, so codes with
# leading zeros (e.g. part numbers) are left as text.
for numeric_column in numeric_columns:
    old_spec[numeric_column] = pd.to_numeric(old_spec[numeric_column], errors='coerce')
    new_spec[numeric_column] = pd.to_numeric(new_spec[numeric_column], errors='coerce')

# --- Match items by ID ---
# Use the ID column as the row label so items are matched by ID, not by row
# position. Otherwise a sorted or reordered file would compare the wrong items.
old_spec = old_spec.set_index(key)
new_spec = new_spec.set_index(key)

# Items in only one spec can't be compared, so record them separately
new_only = new_spec.index.difference(old_spec.index)
old_only = old_spec.index.difference(new_spec.index)
common_items = old_spec.index.intersection(new_spec.index)

# Save the full rows for gap and deleted items now. The next step removes them.
gap_data = new_spec.loc[new_only]
deleted_data = old_spec.loc[old_only]

# Keep only items in both specs, in the same order. pandas refuses to
# compare tables unless the row labels match exactly, including order.
old_spec = old_spec.loc[common_items].sort_index()
new_spec = new_spec.loc[common_items].sort_index()

# --- Find changes ---
# Text columns: changed if the values differ AND they aren't both blank.
# The isna part is essential: NaN != NaN is True, so without it every
# field left blank in both specs would be reported as a change.
changes = (old_spec != new_spec) & ~(old_spec.isna() & new_spec.isna())

# Numeric columns: replace the plain comparison with a tolerance check, so
# floating-point noise (2.8 vs 2.8000000001) isn't reported. The tolerance
# check alone would miss a wiped value (5.0 -> blank), because any maths with
# NaN gives False, so also flag cells that are blank on exactly one side.
for numeric_column in numeric_columns:
    gap = (new_spec[numeric_column] - old_spec[numeric_column]).abs()
    column_changes = (gap > tolerance) | (old_spec[numeric_column].isna() != new_spec[numeric_column].isna())
    changes[numeric_column] = column_changes

changed_items = changes.any(axis=1)

# --- Build the change report ---
# One row per changed value, so a colleague can filter by item or by spec
difference = []
for item_id in changed_items[changed_items].index:
    for column in changes.columns:
        if changes.loc[item_id, column]:
            difference.append({
                "ItemID": item_id,
                "Spec Changed": column,
                "Old Value": old_spec.loc[item_id, column],
                "New Value": new_spec.loc[item_id, column],
            })
spec_changes = pd.DataFrame(difference)

# --- Save the report ---
save_path = filedialog.asksaveasfilename(
    title="Save Spec Changes As",
    defaultextension=".xlsx",
    filetypes=[("Excel files", "*.xlsx")],
    initialfile="Spec Changes.xlsx")
if not save_path:
    print("No save path selected. Exiting.")
    sys.exit()

# Windows locks a file while it's open in Excel, so catch that and explain,
# rather than showing a traceback
try:
    with pd.ExcelWriter(save_path) as writer:
        spec_changes.to_excel(writer, sheet_name="Spec Changes", index=False)
        gap_data.to_excel(writer, sheet_name="Gap Data", index=True)
        deleted_data.to_excel(writer, sheet_name="Deleted Data", index=True)
    # Only reached if the save worked. Gives the user a quick summary without opening the file.
    print(f"Report saved to {save_path}")
    print(f"  {len(spec_changes)} changed values, {len(gap_data)} gap items, {len(deleted_data)} deleted items")
except PermissionError:
    print(f"Permission denied: unable to save to {save_path}. Please close the file if it's open and try again.")