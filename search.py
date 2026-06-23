import requests, json, pathlib, base64
import pandas as pd

CREDS_FILE = pathlib.Path(r"C:\Users\ookla.user\.speedtest\credentials.json")
EXCEL_FILE = pathlib.Path(r"C:\Users\ookla.user\Claude\Projects\Montyor Testləri\Montyor_Testleri_2026.xlsx")
BASE_URL   = "https://intelligence.speedtest.net"

# ── Auth ───────────────────────────────────────────────────────────────────────
creds = json.loads(CREDS_FILE.read_text())
raw   = f"{creds['client_id']}:{creds['client_secret']}"
token = base64.b64encode(raw.encode()).decode()
headers = {"Authorization": f"Basic {token}"}

def api_get(path):
    r = requests.get(BASE_URL + path, headers=headers)
    try:
        return r.status_code, r.json()
    except Exception:
        return r.status_code, r.text[:2000]

# ── Load June test IDs from Excel ──────────────────────────────────────────────
df = pd.read_excel(EXCEL_FILE, sheet_name="IYUN")
june_ids = df["Test ID"].tolist()
print(f"June tests in Excel: {len(june_ids):,}")
print(f"Sample IDs: {june_ids[:5]}\n")

# ── Download all June zips, filter for IYUN test IDs, save Excel ──────────────
import io, zipfile

print("=== Fetching signed URLs for all June files ===")
status, data = api_get("/extracts/Performance/FixedNetworkPerformance/")
june_files = [item for item in data if "2026-06" in item.get("name", "")]
print(f"June files found: {len(june_files)}\n")

june_id_set = set(june_ids)
all_chunks = []

for i, item in enumerate(june_files, 1):
    fname = item["name"]
    url   = item["url"]
    print(f"[{i:02d}/{len(june_files)}] Downloading {fname} ({item['size']:,} bytes)...", end=" ", flush=True)
    r = requests.get(url)   # signed URL – no auth header needed
    if r.status_code != 200:
        print(f"SKIP (HTTP {r.status_code})")
        continue
    try:
        with zipfile.ZipFile(io.BytesIO(r.content)) as z:
            csv_name = z.namelist()[0]
            with z.open(csv_name) as f:
                chunk = pd.read_csv(f, low_memory=False)
    except Exception as e:
        print(f"SKIP (error: {e})")
        continue

    # Normalise the ID column (try common names)
    id_col = next((c for c in chunk.columns if c.lower() in ("id_result","test_id","id")), None)
    if id_col is None:
        print(f"SKIP (no ID col; cols={list(chunk.columns)[:6]})")
        continue

    chunk = chunk.rename(columns={id_col: "Test ID"})
    chunk["Test ID"] = pd.to_numeric(chunk["Test ID"], errors="coerce").astype("Int64")
    matched_chunk = chunk[chunk["Test ID"].isin(june_id_set)]
    print(f"matched {len(matched_chunk):,} / {len(chunk):,} rows")
    if len(matched_chunk):
        all_chunks.append(matched_chunk)

print()
if not all_chunks:
    print("No matching rows found in any June file.")
else:
    result = pd.concat(all_chunks, ignore_index=True)
    # Strip illegal Excel characters from string columns
    import re
    illegal = re.compile(r'[\x00-\x08\x0b-\x0c\x0e-\x1f]')
    for col in result.select_dtypes(include='object').columns:
        result[col] = result[col].apply(
            lambda v: illegal.sub('', str(v)) if pd.notna(v) else v
        )
    print(f"Total matched rows: {len(result):,}")
    print(f"Columns: {list(result.columns)}\n")
    out = EXCEL_FILE.parent / "IYUN_API_Match.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        result.to_excel(writer, sheet_name="IYUN API Results", index=False)
        from openpyxl.utils import get_column_letter
        for sheet in writer.sheets.values():
            for col_cells in sheet.columns:
                max_len = max((len(str(c.value)) for c in col_cells if c.value is not None), default=10)
                sheet.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max_len + 2, 50)
    print(f"Saved to: {out}")