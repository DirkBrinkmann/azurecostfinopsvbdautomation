"""
Export Scenario-Module overview from the FinOps Module Repository Excel file.

Joins: VBD -> Map-VBD-Scenario -> VBD Scenarios -> Map-Scenario-Module -> VBD Module
Output columns: VBD Title, Scenario Title, Module Id, Module Title, Suggested Order, Module Type

Usage:
    python export_scenario_modules.py
"""

import csv
import os
import openpyxl

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(SCRIPT_DIR, "FinOpsCost-Module-Repository.xlsx")
OUTPUT_CSV = os.path.join(SCRIPT_DIR, "scenario_modules.csv")


def load_sheet_as_dict(wb, sheet_name, key_column):
    """Load a sheet into a dict keyed by the given column header."""
    ws = wb[sheet_name]
    headers = [cell.value for cell in ws[1]]
    key_idx = headers.index(key_column)
    result = {}
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
        if row[key_idx] is not None:
            result[row[key_idx]] = dict(zip(headers, row))
    return result


def load_bridge_table(wb, sheet_name):
    """Load a bridge table as a list of dicts."""
    ws = wb[sheet_name]
    headers = [cell.value for cell in ws[1]]
    rows = []
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
        if any(v is not None for v in row):
            rows.append(dict(zip(headers, row)))
    return rows


def main():
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)

    # Entity lookups
    vbds = load_sheet_as_dict(wb, "VBD", "VBD Id")
    modules = load_sheet_as_dict(wb, "VBD Module", "Module Id")

    # Bridge tables
    map_vbd_scenario = load_bridge_table(wb, "Map-VBD-Scenario")
    map_scenario_module = load_bridge_table(wb, "Map-Scenario-Module")

    # Build join: VBD -> Scenario -> Module
    output_rows = []
    for vs in map_vbd_scenario:
        vbd_id = vs["VBD Id"]
        scenario_id = vs["Scenario Id"]
        vbd_title = vbds[vbd_id]["VBD Title"] if vbd_id in vbds else vs.get("VBD", "")

        for sm in map_scenario_module:
            if sm["Scenario Id"] != scenario_id:
                continue
            module_id = sm["Module Id"]
            module_title = modules[module_id]["Module Title"] if module_id in modules else sm.get("Module", "")
            scenario_title = sm.get("Scenario", vs.get("Scenario", ""))

            output_rows.append({
                "VBD Title": vbd_title,
                "Scenario Title": scenario_title,
                "Module Id": module_id,
                "Module Title": module_title,
                "Suggested Order": sm.get("Suggested Order", ""),
                "Module Type": sm.get("Module Type", ""),
            })

    # Sort by VBD Title, Scenario Title, Suggested Order
    output_rows.sort(key=lambda r: (
        r["VBD Title"],
        r["Scenario Title"],
        int(r["Suggested Order"]) if str(r["Suggested Order"]).isdigit() else 9999,
    ))

    # Write CSV
    fieldnames = ["VBD Title", "Scenario Title", "Module Id", "Module Title", "Suggested Order", "Module Type"]
    with open(OUTPUT_CSV, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(output_rows)

    print(f"Exported {len(output_rows)} rows to {OUTPUT_CSV}")


if __name__ == "__main__":
    main()
