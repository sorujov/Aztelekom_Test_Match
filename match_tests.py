"""
Montyor Testləri - Match test IDs from IYUN.txt and MAY.txt against ookla raw DB export.
Creates Excel report with: test_id, month, ts_result, isp, download_mbps, upload_mbps,
is_portal_included, region.

Data source: ookla.v_fixed_all (raw/unfiltered) covering Jan-Jun 2026.
Some IDs may be absent from DB entirely and will be logged to missing_ids.txt.

Usage:
    python match_tests.py

Requirements:
    pip install pandas openpyxl
"""

import pandas as pd
from pathlib import Path

# ── Paths ──────────────────────────────────────────────────────────────────────
SCRIPT_DIR   = Path(__file__).parent
IYUN_FILE    = SCRIPT_DIR / "IYUN.txt"
MAY_FILE     = SCRIPT_DIR / "MAY.txt"
CSV_FILE     = Path(r"C:\Users\ookla.user\.claude\mcp-servers\QOS_DATABASE\data\ookla_jan_jun_2026.csv")
OUTPUT_EXCEL = SCRIPT_DIR / "Montyor_Testleri_2026.xlsx"

# ── Load txt IDs ───────────────────────────────────────────────────────────────
def load_ids(filepath, label):
    ids = set()
    with open(filepath, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line:
                try:
                    ids.add(int(line))
                except ValueError:
                    pass
    print(f"  {label}: {len(ids):,} test IDs loaded")
    return ids

print("Loading test ID lists...")
iyun_ids = load_ids(IYUN_FILE, "IYUN (June)")
may_ids  = load_ids(MAY_FILE,  "MAY")

all_ids = iyun_ids | may_ids
print(f"  Total unique IDs: {len(all_ids):,}\n")

# ── Load ookla CSV ─────────────────────────────────────────────────────────────
print(f"Loading ookla CSV: {CSV_FILE}")
df = pd.read_csv(CSV_FILE, dtype={"id_result": "int64"})
df["ts_result"] = pd.to_datetime(df["ts_result"])
print(f"  {len(df):,} rows loaded\n")

# Azerbaijani month names
AZ_MONTHS = {
    1: "YANVAR", 2: "FEVRAL", 3: "MART",
    4: "APREL",  5: "MAY",    6: "IYUN",
    7: "IYUL",   8: "AVQUST", 9: "SENTYABR",
    10: "OKTYABR", 11: "NOYABR", 12: "DEKABR",
}

# ── Match ──────────────────────────────────────────────────────────────────────
print("Matching test IDs...")
matched = df[df["id_result"].isin(all_ids)].copy()

# Month from actual ts_result date
matched["month"] = matched["ts_result"].dt.month.map(AZ_MONTHS)

# Source: which txt file the ID came from
def assign_source(id_val):
    tags = []
    if id_val in iyun_ids: tags.append("IYUN")
    if id_val in may_ids:  tags.append("MAY")
    return " + ".join(tags)

matched["source"] = matched["id_result"].apply(assign_source)

# Sort
matched = matched.sort_values(["month", "ts_result"])

# Rename columns for readability
matched = matched.rename(columns={
    "id_result":           "Test ID",
    "ts_result":           "Test Time",
    "isp":                 "ISP",
    "val_download_mbps":   "Download (Mbps)",
    "val_upload_mbps":     "Upload (Mbps)",
    "is_portal_included":  "Portal Included",
    "attr_place_region":   "Region",
})

col_order = ["Test ID", "month", "source", "Test Time", "ISP", "Download (Mbps)", "Upload (Mbps)", "Portal Included", "Region"]
matched = matched[[c for c in col_order if c in matched.columns]]
matched = matched.rename(columns={"month": "Month", "source": "Source"})

print(f"  Matched: {len(matched):,} rows")
print(f"  Not found in DB: {len(all_ids) - len(matched):,} IDs\n")

# Counts by portal_included
pi_counts = matched["Portal Included"].value_counts()
print("Portal Included breakdown:")
for val, cnt in pi_counts.items():
    print(f"  {val}: {cnt:,}")
print()

# Determine which months are actually present, in calendar order
month_order = list(AZ_MONTHS.values())
present_months = [m for m in month_order if m in matched["Month"].values]
print(f"  Months found in data: {present_months}\n")

# ── Write Excel ─────────────────────────────────────────────────────────────────
print(f"Writing Excel: {OUTPUT_EXCEL}")
with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:

    # Sheet 1 – All matched tests
    matched.to_excel(writer, sheet_name="All Tests", index=False)

    # One sheet per month (calendar order)
    for month_label in present_months:
        sub = matched[matched["Month"] == month_label]
        sub.to_excel(writer, sheet_name=month_label, index=False)

    # Sheet – Not portal included
    not_portal = matched[matched["Portal Included"] == False]
    not_portal.to_excel(writer, sheet_name="NOT Portal Included", index=False)

    # Sheet – Summary
    summary_rows = []
    for month_label in present_months:
        sub = matched[matched["Month"] == month_label]
        portal_true  = (sub["Portal Included"] == True).sum()
        portal_false = (sub["Portal Included"] == False).sum()
        summary_rows.append({
            "Month":                 month_label,
            "Total Tests":           len(sub),
            "Portal Included=True":  portal_true,
            "Portal Included=False": portal_false,
            "Avg Download (Mbps)":   round(sub["Download (Mbps)"].mean(), 2),
            "Min Download (Mbps)":   round(sub["Download (Mbps)"].min(), 2),
            "Max Download (Mbps)":   round(sub["Download (Mbps)"].max(), 2),
        })
    summary_df = pd.DataFrame(summary_rows)
    summary_df.to_excel(writer, sheet_name="Summary", index=False)

    # Auto-fit columns on all sheets
    from openpyxl.utils import get_column_letter
    for sheet in writer.sheets.values():
        for col_cells in sheet.columns:
            max_len = max((len(str(c.value)) for c in col_cells if c.value is not None), default=10)
            sheet.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max_len + 2, 50)

print(f"\nDone! Excel saved to:\n  {OUTPUT_EXCEL}")

# ── IDs not found in DB at all ─────────────────────────────────────────────────
found_ids  = set(matched["Test ID"].tolist())
missing    = sorted(all_ids - found_ids)
print(f"\nIDs in txt files but NOT in ookla DB: {len(missing):,}")
if missing[:10]:
    print("  First 10:", missing[:10])

# Save missing IDs to a txt file for reference
missing_file = SCRIPT_DIR / "missing_ids.txt"
with open(missing_file, "w") as f:
    for mid in missing:
        # tag which file it came from
        tag = []
        if mid in iyun_ids: tag.append("IYUN")
        if mid in may_ids:   tag.append("MAY")
        f.write(f"{mid}\t{','.join(tag)}\n")
print(f"Missing IDs saved to: {missing_file}")
