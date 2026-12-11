# ============================================================
# FILE: api/main.py
# FUNGSI: Backend FastAPI - Menerima PDF, parsing, dan inject ke Excel
# ============================================================

from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
import PyPDF2
import re
import pandas as pd
import os
import shutil
import xlwings as xw
from datetime import date, datetime
import io
from pathlib import Path

app = FastAPI(title="SAMSAT Data Injector API")

# ---- CORS Policy ----
app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:5173", "http://localhost:5174", "http://localhost:5175",
        "http://127.0.0.1:5173", "http://127.0.0.1:5174", "http://127.0.0.1:5175",
    ],
    allow_methods=["*"],
    allow_headers=["*"],
)

# ============================================================
# KONFIGURASI
# ============================================================
OUTLET_MAP = {
    "Induk Garut":          {"name": "INDUK GARUT",        "pkb": 4,  "denda": 7,  "rekap": 4},
    "Outlet Cikajang":      {"name": "OUTLET CIKAJANG",    "pkb": 12, "denda": 15, "rekap": 5},
    "Outlet Limbangan":     {"name": "OUTLET LIMBANGAN",   "pkb": 20, "denda": 23, "rekap": 6},
    "Outlet Pameungpeuk":   {"name": "OUTLET PAMEUNGPEUK", "pkb": 28, "denda": 31, "rekap": 7},
    "Samades (Samdong 1)":  {"name": "SAMDONG 1 SAMADES",  "pkb": 36, "denda": 39, "rekap": 8},
    "Samdong 2":            {"name": "SAMDONG 2",          "pkb": 44, "denda": 47, "rekap": 9},
    "Samkel 1":             {"name": "SAMKEL 1",           "pkb": 52, "denda": 55, "rekap": 10},
    "Samkel 2":             {"name": "SAMKEL 2",           "pkb": 60, "denda": 63, "rekap": 11},
    "Samkel 3":             {"name": "SAMKEL 3",           "pkb": 68, "denda": 71, "rekap": 12},
    "M-Kios (Kiosk Sakti)": {"name": "M-KIOS",            "pkb": 76, "denda": 79, "rekap": 13},
}

KODE_INSTANSI_MAP = {
    "11020": "WILAYAH KAB. BOGOR CIBINONG",
    "11000": "WILAYAH KAB. KARAWANG",
    "11030": "WILAYAH KOTA BOGOR",
    "11040": "WILAYAH KOTA SUKABUMI",
    "10400": "WILAYAH KOTA SUKABUMI",
    "10510": "WILAYAH KAB. SUKABUMI II, PEL. RATU",
    "11050": "WILAYAH KAB. SUKABUMI I, CIBADAK",
    "11060": "WILAYAH KAB. SUKABUMI II, PEL. RATU",
    "11070": "WILAYAH KAB. CIANJUR",
    "11100": "WILAYAH KAB. KARAWANG",
    "11110": "WILAYAH KAB. PURWAKARTA",
    "11120": "WILAYAH KAB. SUBANG",
    "11130": "WILAYAH KOTA CIREBON",
    "11140": "WILAYAH KAB. CIREBON I SUMBER",
    "11400": "WILAYAH KAB. CIREBON I SUMBER",
    "11150": "WILAYAH KAB. CIREBON II CILEDUG",
    "11160": "WILAYAH KAB. INDRAMAYU I",
    "11600": "WILAYAH KAB. INDRAMAYU I",
    "11170": "WILAYAH KAB. INDRAMAYU II HAURGEULIS",
    "11180": "WILAYAH KAB. KUNINGAN",
    "11190": "WILAYAH KAB. MAJALENGKA",
    "11900": "WILAYAH KAB. MAJALENGKA",
    "12000": "WILAYAH KOTA BANDUNG I PAJAJARAN",
    "12010": "WILAYAH KOTA BANDUNG II KAWALUYAAN",
    "12020": "WILAYAH KOTA BANDUNG III SOEKARNO HATTA",
    "12030": "WILAYAH KAB. BANDUNG BARAT (PDLG)",
    "12300": "WILAYAH KAB. BANDUNG BARAT (PDLG)",
    "12400": "WILAYAH KAB. BANDUNG I RANCAEKEK",
    "12410": "WILAYAH KAB. BANDUNG II SOREANG",
    "12500": "WILAYAH KAB. SUMEDANG",
    "12600": "WILAYAH KAB. GARUT",
    "12700": "WILAYAH KOTA TASIKMALAYA",
    "12800": "WILAYAH KAB. TASIKMALAYA SUKARAJA",
    "13000": "WILAYAH KAB. CIAMIS I",
    "13010": "WILAYAH KAB. CIAMIS II PANGANDARAN",
    "13100": "WILAYAH KOTA CIMAHI",
    "13300": "WILAYAH KOTA BANJAR",
}

KABKOTA_TO_PROV_NAMES = {
    "3201": ["WILAYAH KAB. BOGOR CIBINONG"],
    "3202": ["WILAYAH KAB. SUKABUMI I, CIBADAK", "WILAYAH KAB. SUKABUMI II, PEL. RATU"],
    "3203": ["WILAYAH KAB. CIANJUR"],
    "3204": ["WILAYAH KAB. BANDUNG II SOREANG", "WILAYAH KAB. BANDUNG I RANCAEKEK", "WILAYAH KAB. BANDUNG BARAT (PDLG)"],
    "3205": ["WILAYAH KAB. GARUT"],
    "3206": ["WILAYAH KAB. TASIKMALAYA SUKARAJA"],
    "3207": ["WILAYAH KAB. CIAMIS I", "WILAYAH KAB. CIAMIS II PANGANDARAN"],
    "3208": ["WILAYAH KAB. KUNINGAN"],
    "3209": ["WILAYAH KAB. CIREBON I SUMBER", "WILAYAH KAB. CIREBON II CILEDUG"],
    "3210": ["WILAYAH KAB. MAJALENGKA"],
    "3211": ["WILAYAH KAB. SUMEDANG"],
    "3212": ["WILAYAH KAB. INDRAMAYU I", "WILAYAH KAB. INDRAMAYU II HAURGEULIS"],
    "3213": ["WILAYAH KAB. SUBANG"],
    "3214": ["WILAYAH KAB. PURWAKARTA"],
    "3215": ["WILAYAH KAB. KARAWANG"],
    "3217": ["WILAYAH KAB. BANDUNG BARAT (PDLG)"],
    "3271": ["WILAYAH KOTA BOGOR"],
    "3272": ["WILAYAH KOTA SUKABUMI"],
    "3273": ["WILAYAH KOTA BANDUNG I PAJAJARAN", "WILAYAH KOTA BANDUNG II KAWALUYAAN", "WILAYAH KOTA BANDUNG III SOEKARNO HATTA"],
    "3276": ["WILAYAH KOTA CIREBON"],
    "3277": ["WILAYAH KOTA CIMAHI"],
    "3278": ["WILAYAH KOTA TASIKMALAYA"],
    "3279": ["WILAYAH KOTA BANJAR"],
}

PROJECT_ROOT = Path(__file__).resolve().parents[1]
EXCEL_PATH = os.environ.get(
    "SAMSAT_EXCEL_PATH",
    str(PROJECT_ROOT / "template" / "SISTEM PENDAPATAN TEMPLATE.xlsm"),
)

# ============================================================
# HELPER: PARSING PDF
# ============================================================

def parse_pdf(pdf_bytes: bytes) -> dict:
    reader = PyPDF2.PdfReader(io.BytesIO(pdf_bytes))
    full_text = ""
    for page in reader.pages:
        full_text += page.extract_text() + "\n"

    if not full_text.strip():
        raise ValueError("Teks tidak dapat diekstrak dari PDF. Pastikan bukan hasil scan gambar.")

    # ---- PROV ----
    pattern_prov = r"(\d{5})\s*-([A-Z0-9][A-Z0-9\s\.\,]+?)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)"
    matches_prov = re.findall(pattern_prov, full_text)

    data_prov = []
    for m in matches_prov:
        kode = m[0].strip()
        nama_pdf = m[1].strip()
        if any(skip in nama_pdf.upper() for skip in ["TOTAL", "POLDA", "JASA RAHARJA"]):
            continue
        bbnkb_pokok       = int(m[2].replace(".", ""))
        bbnkb_denda       = int(m[3].replace(".", ""))
        total_bbnkb_denda = int(m[5].replace(".", ""))
        pkb_pokok         = int(m[6].replace(".", ""))
        total_pkb_denda   = int(m[9].replace(".", ""))
        nama_excel      = KODE_INSTANSI_MAP.get(kode, "")
        data_prov.append({
            "Kode":            kode,
            "Nama di PDF":     nama_pdf,
            "Nama di Excel":   nama_excel,
            "BBNKB Pokok":     bbnkb_pokok,
            "BBNKB Denda":     bbnkb_denda,
            "Total BBNKB Denda": total_bbnkb_denda,
            "PKB Pokok":       pkb_pokok,
            "Total PKB Denda": total_pkb_denda,
        })

    # Resolusi ambiguitas KBB
    for i, item in enumerate(data_prov):
        if "BANDUNG BARAT" in item["Nama di PDF"].upper():
            item["Nama di Excel"] = "WILAYAH KAB. BANDUNG BARAT (PDLG)"

    # ---- SWDKLLJ ----
    match_jr = re.search(r"JASA RAHARJA\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)", full_text)
    swdkllj = {"pokok": 0, "denda": 0, "total": 0}
    if match_jr:
        swdkllj["pokok"] = int(match_jr.group(1).replace(".", ""))
        swdkllj["denda"] = int(match_jr.group(2).replace(".", ""))
        swdkllj["total"] = int(match_jr.group(3).replace(".", ""))

    # ---- OPSEN ----
    pattern_kabkota = r"^(\d{4})\s+-([A-Z][A-Z\s\.\,]+?)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)$"
    pattern_opsen_detail = r"^(\d{4})\s*-\s*(\d{5})\s*-.*?\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)$"
    data_opsen = []
    opsen_details = {}
    for line in full_text.split('\n'):
        detail = re.match(pattern_opsen_detail, line.strip().replace('\r', ''))
        if detail:
            opsen_details[detail.group(2)] = {
                "kab_kota": detail.group(1),
                "bbnkb": int(detail.group(3).replace('.', '')),
                "pkb": int(detail.group(4).replace('.', '')),
            }

    for line in full_text.split('\n'):
        line = line.strip().replace('\r', '')
        m = re.match(pattern_kabkota, line)
        if not m:
            continue
        kode_kab     = m.group(1).strip()
        nama_kab_pdf = m.group(2).strip()
        if any(skip in nama_kab_pdf.upper() for skip in ["TOTAL", "POLDA", "PPPD", "JASA"]):
            continue
        opsen_bbnkb = int(m.group(3).replace(".", ""))
        opsen_pkb   = int(m.group(4).replace(".", ""))

        possible_names = KABKOTA_TO_PROV_NAMES.get(kode_kab, [])
        matched_provs  = [p for p in data_prov if p["Nama di Excel"] in possible_names]

        if not matched_provs:
            kata_kunci = nama_kab_pdf.upper().replace("KABUPATEN", "KAB.").replace("KOTA ", "").strip()
            matched_provs = [p for p in data_prov if kata_kunci in p["Nama di Excel"].upper()]

        if matched_provs:
            exact_details = [opsen_details.get(p["Kode"]) for p in matched_provs]
            if all(detail and detail["kab_kota"] == kode_kab for detail in exact_details):
                opsen_names = {p["Kode"] for p in matched_provs}
                merge_bandung_barat = (
                    kode_kab == "3204"
                    and "12300" in opsen_names
                    and "12400" in opsen_names
                    and "12410" in opsen_names
                )
                soreang_total = None
                if merge_bandung_barat:
                    soreang_total = {
                        "bbnkb": opsen_details["12410"]["bbnkb"] + opsen_details["12300"]["bbnkb"],
                        "pkb": opsen_details["12410"]["pkb"] + opsen_details["12300"]["pkb"],
                    }

                for p, detail in zip(matched_provs, exact_details):
                    if merge_bandung_barat and p["Kode"] == "12300":
                        continue
                    if merge_bandung_barat and p["Kode"] == "12410":
                        detail = soreang_total
                    data_opsen.append({
                        "Kode Kab/Kota": kode_kab,
                        "Nama di PDF": nama_kab_pdf,
                        "Nama di Excel": p["Nama di Excel"],
                        "Opsen BBNKB Pokok": detail["bbnkb"],
                        "Opsen PKB Pokok": detail["pkb"],
                    })
                continue

            total_pkb_prov   = sum(p["PKB Pokok"]   for p in matched_provs)
            total_bbnkb_prov = sum(p["BBNKB Pokok"] for p in matched_provs)
            rem_pkb   = opsen_pkb
            rem_bbnkb = opsen_bbnkb

            for idx, p in enumerate(matched_provs):
                if idx == len(matched_provs) - 1:
                    branch_pkb   = rem_pkb
                    branch_bbnkb = rem_bbnkb
                else:
                    branch_pkb   = int(round(opsen_pkb   * (p["PKB Pokok"]   / total_pkb_prov)))   if total_pkb_prov   > 0 else opsen_pkb   // len(matched_provs)
                    branch_bbnkb = int(round(opsen_bbnkb * (p["BBNKB Pokok"] / total_bbnkb_prov))) if total_bbnkb_prov > 0 else opsen_bbnkb // len(matched_provs)
                    rem_pkb   -= branch_pkb
                    rem_bbnkb -= branch_bbnkb

                data_opsen.append({
                    "Kode Kab/Kota":     kode_kab,
                    "Nama di PDF":       nama_kab_pdf,
                    "Nama di Excel":     p["Nama di Excel"],
                    "Opsen BBNKB Pokok": branch_bbnkb,
                    "Opsen PKB Pokok":   branch_pkb,
                })
        else:
            nama_excel = possible_names[0] if possible_names else ""
            data_opsen.append({
                "Kode Kab/Kota":     kode_kab,
                "Nama di PDF":       nama_kab_pdf,
                "Nama di Excel":     nama_excel,
                "Opsen BBNKB Pokok": opsen_bbnkb,
                "Opsen PKB Pokok":   opsen_pkb,
            })

    return {
        "prov":    data_prov,
        "opsen":   data_opsen,
        "swdkllj": swdkllj,
    }


# ============================================================
# HELPER: INJECT KE EXCEL
# ============================================================

def find_region_row_list(vals, start_r, end_r, nama_excel):
    if not nama_excel:
        return None
    for r in range(start_r, end_r):
        if r - 1 < len(vals):
            v = vals[r - 1][1]
            if v and isinstance(v, str):
                if nama_excel.upper() in v.upper() or v.upper() in nama_excel.upper():
                    return r
    return None


def ensure_excel_closed():
    excel_name = os.path.basename(EXCEL_PATH)
    excel_dir = os.path.dirname(EXCEL_PATH)
    lock_path = os.path.join(excel_dir, f"~${excel_name}")
    if os.path.exists(lock_path):
        raise PermissionError(
            f"Workbook '{excel_name}' sedang dibuka. Tutup file tersebut di Microsoft Excel, lalu coba injeksi kembali."
        )


def inject_to_excel(outlet: str, tanggal: date, parsed: dict, adm_stnk: int = 0, adm_tnkb: int = 0) -> dict:
    map_data = OUTLET_MAP[outlet]
    c_pkb    = map_data["pkb"]
    c_denda  = map_data["denda"]
    c_rekap  = map_data["rekap"]
    C_BBNKB_POKOK_RP = 92
    C_BBNKB_DENDA_RP = 95

    data_prov  = parsed["prov"]
    data_opsen = parsed["opsen"]
    swdkllj    = parsed["swdkllj"]

    # Hindari membuat backup atau mengubah workbook saat file masih dibuka di Excel.
    ensure_excel_closed()

    # Backup
    backup_dir  = os.path.join(os.path.dirname(EXCEL_PATH), "BACKUP_OTOMATIS")
    os.makedirs(backup_dir, exist_ok=True)
    ts          = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = os.path.join(backup_dir, f"BACKUP_{ts}_SISTEM_PENDAPATAN_SEPTEMBER_2026.xlsm")
    shutil.copy2(EXCEL_PATH, backup_path)

    xl_app = xw.App(visible=False, add_book=False)
    xl_app.display_alerts  = False
    xl_app.screen_updating = False

    changes        = []
    injected_prov  = 0
    skipped_prov   = []
    injected_opsen = 0
    skipped_opsen  = []
    rekap_done     = False

    try:
        ensure_excel_closed()
        xwb = xl_app.books.open(EXCEL_PATH, update_links=False)
        xl_app.calculation = 'manual'

        # PKB2 PROV
        ws_prov   = xwb.sheets["PKB2 PROV"]
        prov_vals = ws_prov.range("A1:B25000").value
        base_row_prov = None
        if prov_vals:
            for i, row in enumerate(prov_vals):
                if i < 4: continue
                v = row[0]
                if isinstance(v, datetime) and v.date() == tanggal:
                    base_row_prov = i + 1
                    break

        if base_row_prov:
            agg_prov = {}
            for item in data_prov:
                nx = item["Nama di Excel"]
                if not nx:
                    skipped_prov.append(item["Kode"] + " " + item["Nama di PDF"])
                    continue
                if nx not in agg_prov:
                    agg_prov[nx] = {"PKB": 0, "Denda": 0, "BBNKB": 0, "BBNKB_Denda": 0}
                agg_prov[nx]["PKB"]   += item["PKB Pokok"]
                agg_prov[nx]["Denda"] += item["Total PKB Denda"]
                agg_prov[nx]["BBNKB"] += item["BBNKB Pokok"]
                agg_prov[nx]["BBNKB_Denda"] += item["Total BBNKB Denda"]

            for name, vals in agg_prov.items():
                r_reg = find_region_row_list(prov_vals, base_row_prov + 1, base_row_prov + 45, name)
                if r_reg:
                    changes.append((ws_prov, r_reg, c_pkb,   vals["PKB"]))
                    changes.append((ws_prov, r_reg, c_denda, vals["Denda"]))
                    if outlet == "Induk Garut":
                        changes.append((ws_prov, r_reg, C_BBNKB_POKOK_RP, vals["BBNKB"]))
                        changes.append((ws_prov, r_reg, C_BBNKB_DENDA_RP, vals["BBNKB_Denda"]))
                    injected_prov += 1
                else:
                    skipped_prov.append(name)
        else:
            skipped_prov.append(f"Tanggal {tanggal} tidak ditemukan di sheet PKB2 PROV")

        # PKB2 OPSEN
        ws_opsen   = xwb.sheets["PKB2 OPSEN"]
        opsen_vals = ws_opsen.range("A1:B25000").value
        base_row_opsen = None
        if opsen_vals:
            for i, row in enumerate(opsen_vals):
                if i < 4: continue
                v = row[0]
                if isinstance(v, datetime) and v.date() == tanggal:
                    base_row_opsen = i + 1
                    break

        if base_row_opsen:
            agg_opsen = {}
            for item in data_opsen:
                nx = item["Nama di Excel"]
                if not nx:
                    skipped_opsen.append(item["Kode Kab/Kota"] + " " + item["Nama di PDF"])
                    continue
                if nx not in agg_opsen:
                    agg_opsen[nx] = {"PKB": 0, "BBNKB": 0}
                agg_opsen[nx]["PKB"]   += item["Opsen PKB Pokok"]
                agg_opsen[nx]["BBNKB"] += item["Opsen BBNKB Pokok"]

            for name, vals in agg_opsen.items():
                r_reg = find_region_row_list(opsen_vals, base_row_opsen + 1, base_row_opsen + 45, name)
                if r_reg:
                    changes.append((ws_opsen, r_reg, c_pkb,            vals["PKB"]))
                    changes.append((ws_opsen, r_reg, C_BBNKB_POKOK_RP, vals["BBNKB"]))
                    injected_opsen += 1
                else:
                    skipped_opsen.append(name)
        else:
            skipped_opsen.append(f"Tanggal {tanggal} tidak ditemukan di sheet PKB2 OPSEN")

        # REKAP HARIAN PROV
        ws_rekap   = xwb.sheets["REKAP HARIAN PROV"]
        rekap_vals = ws_rekap.range("A1:B25000").value
        if rekap_vals:
            for i, row in enumerate(rekap_vals):
                if i < 4: continue
                v = row[1]
                if isinstance(v, datetime) and v.date() == tanggal:
                    r = i + 1
                    changes.append((ws_rekap, r + 6, c_rekap, swdkllj["total"]))
                    if adm_stnk > 0:
                        changes.append((ws_rekap, r + 7, c_rekap, adm_stnk))
                    if adm_tnkb > 0:
                        changes.append((ws_rekap, r + 8, c_rekap, adm_tnkb))
                    rekap_done = True
                    break

        # Apply all changes
        for sheet_obj, row, col, val in changes:
            sheet_obj.cells(row, col).value = val

        xl_app.calculation = 'automatic'
        xl_app.calculate()
        xwb.save()
        xwb.close()
    finally:
        xl_app.quit()

    return {
        "injected_prov":  injected_prov,
        "injected_opsen": injected_opsen,
        "rekap_done":     rekap_done,
        "skipped_prov":   skipped_prov,
        "skipped_opsen":  skipped_opsen,
        "backup_path":    backup_path,
    }


# ============================================================
# ENDPOINTS
# ============================================================

@app.get("/")
def root():
    return {"pesan": "SAMSAT Data Injector API - Siap digunakan!", "versi": "2.0"}


@app.get("/api/outlets")
def get_outlets():
    return {"outlets": list(OUTLET_MAP.keys())}


@app.post("/api/open-file")
def open_local_excel_file(target: str = Form(...), backup_path: str = Form("")):
    if target == "workbook":
        file_path = EXCEL_PATH
    elif target == "backup":
        backup_dir = os.path.realpath(os.path.join(os.path.dirname(EXCEL_PATH), "BACKUP_OTOMATIS"))
        file_path = os.path.realpath(backup_path)
        if (
            os.path.dirname(file_path) != backup_dir
            or not os.path.basename(file_path).startswith("BACKUP_")
            or os.path.splitext(file_path)[1].lower() != ".xlsm"
        ):
            raise HTTPException(status_code=400, detail="File backup tidak valid atau bukan backup aplikasi.")
    else:
        raise HTTPException(status_code=400, detail="Target file tidak dikenal.")

    if not os.path.isfile(file_path):
        raise HTTPException(status_code=404, detail="File Excel tidak ditemukan.")

    try:
        os.startfile(file_path)
    except OSError as e:
        raise HTTPException(status_code=500, detail=f"Windows gagal membuka file Excel: {e}")

    return {"status": "ok", "pesan": f"File {os.path.basename(file_path)} dibuka."}


@app.post("/api/preview")
async def preview_pdf(
    file: UploadFile = File(...),
    outlet: str = Form(...),
):
    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="File harus berformat PDF.")
    if outlet not in OUTLET_MAP:
        raise HTTPException(status_code=400, detail=f"Outlet '{outlet}' tidak dikenal.")

    pdf_bytes = await file.read()

    try:
        parsed = parse_pdf(pdf_bytes)
    except ValueError as e:
        raise HTTPException(status_code=422, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error saat parsing PDF: {e}")

    total_pkb_pokok   = sum(p["PKB Pokok"]       for p in parsed["prov"])
    total_pkb_denda   = sum(p["Total PKB Denda"] for p in parsed["prov"])
    total_bbnkb_pokok = sum(p["BBNKB Pokok"]     for p in parsed["prov"])
    total_bbnkb_denda = sum(p["Total BBNKB Denda"] for p in parsed["prov"])
    total_opsen_pkb   = sum(o["Opsen PKB Pokok"] for o in parsed["opsen"])
    total_opsen_bbnkb = sum(o["Opsen BBNKB Pokok"] for o in parsed["opsen"])

    return {
        "status":  "ok",
        "outlet":  outlet,
        "prov":    parsed["prov"],
        "opsen":   parsed["opsen"],
        "swdkllj": parsed["swdkllj"],
        "ringkasan": {
            "jumlah_prov":       len(parsed["prov"]),
            "jumlah_opsen":      len(parsed["opsen"]),
            "total_pkb_pokok":   total_pkb_pokok,
            "total_pkb_denda":   total_pkb_denda,
            "total_bbnkb_pokok": total_bbnkb_pokok,
            "total_bbnkb_denda": total_bbnkb_denda,
            "total_opsen_pkb":   total_opsen_pkb,
            "total_opsen_bbnkb": total_opsen_bbnkb,
        }
    }


@app.post("/api/inject")
async def inject_data(
    file: UploadFile = File(...),
    outlet: str = Form(...),
    tanggal: str = Form(...),
    adm_stnk: int = Form(0),
    adm_tnkb: int = Form(0),
):
    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="File harus berformat PDF.")
    if outlet not in OUTLET_MAP:
        raise HTTPException(status_code=400, detail=f"Outlet '{outlet}' tidak dikenal.")

    try:
        tgl = date.fromisoformat(tanggal)
    except ValueError:
        raise HTTPException(status_code=400, detail="Format tanggal harus YYYY-MM-DD.")

    if not os.path.exists(EXCEL_PATH):
        raise HTTPException(status_code=404, detail=f"File Excel tidak ditemukan di: {EXCEL_PATH}")

    try:
        ensure_excel_closed()
    except PermissionError as e:
        raise HTTPException(status_code=409, detail=str(e))

    pdf_bytes = await file.read()

    try:
        parsed = parse_pdf(pdf_bytes)
    except ValueError as e:
        raise HTTPException(status_code=422, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error parsing PDF: {e}")

    try:
        hasil = inject_to_excel(outlet, tgl, parsed, adm_stnk, adm_tnkb)
    except PermissionError:
        raise HTTPException(
            status_code=409,
            detail=f"Workbook '{os.path.basename(EXCEL_PATH)}' sedang dibuka. Tutup file tersebut di Microsoft Excel, lalu coba injeksi kembali."
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error inject ke Excel: {e}")

    return {
        "status": "ok",
        "pesan":  f"Berhasil inject data outlet '{outlet}' tanggal {tanggal} ke Excel Master.",
        "hasil":  hasil,
    }
