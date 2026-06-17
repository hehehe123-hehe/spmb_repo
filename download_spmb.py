"""
SPMB Jabar - Klasemen (Ranking) Downloader
Fetches school admission ranking data from the public SPMB Jawa Barat API
and saves it as a neatly formatted Excel file.
 
Usage:
    python download_spmb.py
    (you'll be prompted to enter the School ID, or set the SCHOOL_ID env var)
 
The School ID can be found in the school's page URL, e.g.:
    https://spmb.jabarprov.go.id/sekolah/<SCHOOL_ID>
"""
 
import os
import time
import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
 
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
    "Accept": "application/json",
    "Referer": "https://spmb.jabarprov.go.id/",
    "Origin": "https://spmb.jabarprov.go.id",
}
 
 
def get_school_id() -> str:
    school_id = os.environ.get("SCHOOL_ID")
    if school_id:
        return school_id.strip()
    return input("Enter School ID (from spmb.jabarprov.go.id/sekolah/<ID>): ").strip()
 
 
def fetch_all(base_url: str):
    all_items = []
    r = requests.get(f"{base_url}?tahapan_flag=0&page=1&limit=100", headers=HEADERS)
    r.raise_for_status()
    payload = r.json()["data"]
    meta = payload["meta"]
    total_pages = meta["totalPages"]
 
    print(f"Total records: {meta['totalRows']}, {total_pages} pages")
    all_items.extend(payload["items"])
    print(f"  Page 1/{total_pages} done")
 
    for page in range(2, total_pages + 1):
        r = requests.get(f"{base_url}?tahapan_flag=0&page={page}&limit=100", headers=HEADERS)
        r.raise_for_status()
        all_items.extend(r.json()["data"]["items"])
        print(f"  Page {page}/{total_pages} done ({len(all_items)} rows so far)")
        time.sleep(0.15)
 
    return all_items, meta
 
 
def to_excel(items, meta, filename="klasemen_spmb_jabar.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Klasemen"
 
    header_fill = PatternFill("solid", fgColor="1D9E75")
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    center = Alignment(horizontal="center", vertical="center")
    thin = Border(
        left=Side(style="thin", color="D0D0D0"),
        right=Side(style="thin", color="D0D0D0"),
        bottom=Side(style="thin", color="D0D0D0"),
        top=Side(style="thin", color="D0D0D0"),
    )
 
    cols = [
        ("No", "peringkat", 6),
        ("Choice #", "pilihanKe", 10),
        ("Registration Number", "nomorPendaftaran", 40),
        ("Student Name", "namaSiswa", 30),
        ("NISN", "nisn", 14),
        ("Track (Jalur)", "jalur", 18),
        ("Sub-Track", "subJalur", 26),
        ("District", "namaKecamatan", 16),
        ("Final Score", "nilaiAkhir", 13),
        ("Distance Score", "nilaiJarak", 13),
        ("Ranking Status", "statusKlasemen", 16),
        ("Decile", "desil", 8),
    ]
 
    ws.merge_cells("A1:L1")
    ws["A1"] = (
        f"SPMB Jawa Barat Ranking Data | Total: {meta['totalRows']} | "
        f"Quota: {meta['kuota']} | Passed: {meta['lulus']} | As of: {meta['dataAsOf'][:10]}"
    )
    ws["A1"].font = Font(name="Arial", bold=True, size=10)
    ws["A1"].fill = PatternFill("solid", fgColor="E8F5F0")
    ws["A1"].alignment = center
    ws.row_dimensions[1].height = 20
 
    for col_idx, (label, _, width) in enumerate(cols, 1):
        cell = ws.cell(row=2, column=col_idx, value=label)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = thin
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[2].height = 22
 
    passed_fill = PatternFill("solid", fgColor="F0FAF6")
    normal_font = Font(name="Arial", size=9)
 
    for row_idx, item in enumerate(items, 3):
        is_passed = item.get("statusKlasemen") == "lulus"
        for col_idx, (_, key, _) in enumerate(cols, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=item.get(key, ""))
            cell.font = normal_font
            cell.border = thin
            cell.alignment = center if col_idx in [1, 2, 9, 10, 11, 12] else Alignment(vertical="center")
            if is_passed:
                cell.fill = passed_fill
            if key == "statusKlasemen":
                cell.font = Font(name="Arial", size=9, bold=True, color="0F6E56" if is_passed else "666666")
 
    ws2 = wb.create_sheet("Info")
    info = [
        ["Data Source", "SPMB Jawa Barat"],
        ["Total Applicants", meta["totalPendaftar"]],
        ["Total Ranking Records", meta["totalRows"]],
        ["Quota", meta["kuota"]],
        ["Within Quota", meta["masukKuota"]],
        ["Passed", meta["lulus"]],
        ["Not Passed", meta["tidakLulus"]],
        ["Data As Of", meta["dataAsOf"][:10]],
        ["Mode", meta["mode"]],
    ]
    for r in info:
        ws2.append(r)
    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 40
 
    wb.save(filename)
    print(f"\nFile saved: {filename}")
 
 
if __name__ == "__main__":
    school_id = get_school_id()
    base_url = f"https://api-spmb26.jabar.io/api/v1/school/schools/{school_id}/klasemen"
 
    print("=== SPMB Jabar - Klasemen Downloader ===\n")
    items, meta = fetch_all(base_url)
    to_excel(items, meta)
    print(f"Total rows: {len(items)}")
