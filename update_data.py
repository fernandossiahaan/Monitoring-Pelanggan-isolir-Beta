import json
import os
import urllib.request
import pandas as pd

SHEET_URL = "https://docs.google.com/spreadsheets/d/1feHnG_iKyo1qKoxBLhawN-HlJbaUoxc4/edit?usp=sharing&ouid=114718568072584627399&rtpof=true&sd=true"["SHEET_EXPORT_URL"]
TMP_FILE = "latest.xlsx"

urllib.request.urlretrieve(SHEET_URL, TMP_FILE)

summary_df = pd.read_excel(TMP_FILE, sheet_name="Dashboard Summary", header=None)
update_date = str(summary_df.iloc[1, 7])[:10] if pd.notna(summary_df.iloc[1, 7]) else ""

kpi = {
    "total_follow_up": int(summary_df.iloc[4, 0]),
    "total_isolir": int(summary_df.iloc[4, 2]),
    "ready_to_dismantle": int(summary_df.iloc[4, 4]),
    "total_tidak_lanjut": int(summary_df.iloc[4, 6]),
    "update_date": update_date,
}

station_summary = []
for r in range(8, 15):
    row = summary_df.iloc[r]
    if pd.notna(row[0]):
        station_summary.append({
            "stasiun": str(row[0]).strip(),
            "lanjut": int(row[1]) if pd.notna(row[1]) else 0,
            "tidak_lanjut": int(row[2]) if pd.notna(row[2]) else 0,
            "no_respon": int(row[3]) if pd.notna(row[3]) else 0,
            "total_isolir": int(row[4]) if pd.notna(row[4]) else 0,
            "dismantle_rtd": int(row[5]) if pd.notna(row[5]) else 0,
            "aktif": int(row[6]) if pd.notna(row[6]) else 0,
            "total_follow_up": int(row[7]) if pd.notna(row[7]) else 0,
        })

station_sheets = [
    "St. Slawi", "St. Pekalongan Kota", "St. Pekalongan Kab",
    "St. Sragi", "St. Balapulang", "St. Margasari", "St. Butuh"
]

def clean_date(val):
    if pd.isna(val): return ""
    s = str(val).strip()
    return s[:10] if len(s) >= 10 and s[4] == "-" else s

def clean_str(val):
    return "" if pd.isna(val) else str(val).strip()

records = []
for sheet in station_sheets:
    df = pd.read_excel(TMP_FILE, sheet_name=sheet, skiprows=5)
    df.columns = [str(c).strip() for c in df.columns]
    for _, row in df.iterrows():
        wo = clean_str(row.get("No. WO / ID Pelanggan", ""))
        nama = clean_str(row.get("Nama Pelanggan", ""))
        if not wo and not nama:
            continue
        telat_raw = row.get("Telat Bayar (hari)", 0)
        try:
            telat = int(float(telat_raw)) if pd.notna(telat_raw) else 0
        except Exception:
            telat = 0
        records.append({
            "stasiun": sheet,
            "tanggal": clean_date(row.get("Tanggal", "")),
            "id_pelanggan": wo,
            "nama_pelanggan": nama,
            "kontak": clean_str(row.get("Kontak", "")).replace(".0", ""),
            "status": clean_str(row.get("Status", "")),
            "petugas": clean_str(row.get("Petugas", "")),
            "jatuh_tempo": clean_date(row.get("Jatuh Tempo", "")),
            "status_follow_up": clean_str(row.get("Status Follow Up", "")),
            "keterangan": clean_str(row.get("Keterangan / Kendala", "")),
            "telat_hari": telat,
        })

output = {
    "meta": {
        "title": "Dashboard Monitoring Harian Follow Up Status Isolir — All Stasiun",
        "update_date": update_date,
        "total_records": len(records),
    },
    "kpi": kpi,
    "station_summary": station_summary,
    "records": records,
}

with open("data.json", "w", encoding="utf-8") as f:
    json.dump(output, f, ensure_ascii=False, indent=2)
