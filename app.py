import streamlit as st
import PyPDF2
import re
import pandas as pd
import os
import shutil
import xlwings as xw
from datetime import date, datetime

# ============================================================
# KONFIGURASI HALAMAN
# ============================================================
st.set_page_config(
    page_title="Sistem Ekstraksi STS SAMSAT Garut",
    page_icon="dokumen",
    layout="wide"
)

# ============================================================
# MAPPING KOLOM EXCEL
# Catatan: pkb = kolom RP PKB Pokok, denda = kolom RP PKB Opsen Denda,
# rekap = kolom outlet di sheet REKAP HARIAN PROV
# Struktur tiap outlet: PKB_UNIT(n), PKB_RP(n+1), PKB_TGK(n+2),
#                       DENDA_UNIT(n+3), DENDA_RP(n+4), DENDA_TGK(n+5),
#                       JML_UNIT(n+6), JML_RP(n+7) --> offset 8 per outlet
# INDUK GARUT mulai di kolom C(3): PKB_RP = D(4), DENDA_RP = G(7)
# CIKAJANG mulai di kolom K(11):   PKB_RP = L(12), DENDA_RP = O(15)
# dst. offset 8 kolom per outlet
# ============================================================
OUTLET_MAP = {
    "Induk Garut":         {"name": "INDUK GARUT",        "pkb": 4,  "denda": 7,  "rekap": 4},
    "Outlet Cikajang":     {"name": "OUTLET CIKAJANG",    "pkb": 12, "denda": 15, "rekap": 5},
    "Outlet Limbangan":    {"name": "OUTLET LIMBANGAN",   "pkb": 20, "denda": 23, "rekap": 6},
    "Outlet Pameungpeuk":  {"name": "OUTLET PAMEUNGPEUK", "pkb": 28, "denda": 31, "rekap": 7},
    "Samades (Samdong 1)": {"name": "SAMDONG 1 SAMADES",  "pkb": 36, "denda": 39, "rekap": 8},
    "Samdong 2":           {"name": "SAMDONG 2",          "pkb": 44, "denda": 47, "rekap": 9},
    "Samkel 1":            {"name": "SAMKEL 1",           "pkb": 52, "denda": 55, "rekap": 10},
    "Samkel 2":            {"name": "SAMKEL 2",           "pkb": 60, "denda": 63, "rekap": 11},
    "Samkel 3":            {"name": "SAMKEL 3",           "pkb": 68, "denda": 71, "rekap": 12},
    "M-Kios (Kiosk Sakti)": {"name": "M-KIOS",           "pkb": 76, "denda": 79, "rekap": 13},
}

# Mapping kode instansi (5-digit) dari PDF ke nama wilayah di Excel
# Format di PDF: "12000 -BANDUNG IPDJDJRAN" -> "WILAYAH KOTA BANDUNG I PAJAJARAN"
KODE_INSTANSI_MAP = {
    "11020": "WILAYAH KAB. BOGOR CIBINONG",
    "11000": "WILAYAH KAB. KARAWANG",    # varian kode lain dari PDF lapangan (KARAWANG)
    "11030": "WILAYAH KOTA BOGOR",
    "11040": "WILAYAH KOTA SUKABUMI",
    "10400": "WILAYAH KOTA SUKABUMI",     # varian kode lain dari PDF lapangan
    "10510": "WILAYAH KAB. SUKABUMI II, PEL. RATU",  # muncul di PDF (PEL.RATU)
    "11050": "WILAYAH KAB. SUKABUMI I, CIBADAK",
    "11060": "WILAYAH KAB. SUKABUMI II, PEL. RATU",
    "11070": "WILAYAH KAB. CIANJUR",
    "11100": "WILAYAH KAB. KARAWANG",
    "11110": "WILAYAH KAB. PURWAKARTA",
    "11120": "WILAYAH KAB. SUBANG",
    "11130": "WILAYAH KOTA CIREBON",
    "11140": "WILAYAH KAB. CIREBON I SUMBER",
    "11400": "WILAYAH KAB. CIREBON I SUMBER",   # varian kode dari PDF lapangan (SUMBER)
    "11150": "WILAYAH KAB. CIREBON II CILEDUG",
    "11160": "WILAYAH KAB. INDRAMAYU I",
    "11600": "WILAYAH KAB. INDRAMAYU I",        # varian kode dari PDF lapangan (INDRAMAYU)
    "11170": "WILAYAH KAB. INDRAMAYU II HAURGEULIS",
    "11180": "WILAYAH KAB. KUNINGAN",
    "11190": "WILAYAH KAB. MAJALENGKA",
    "11900": "WILAYAH KAB. MAJALENGKA",   # varian kode lain dari PDF lapangan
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
    "13300": "WILAYAH KOTA BANJAR",  # kode ditemukan dari PDF lapangan tanggal 22
}

# Mapping kode Kab/Kota (4-digit) ke DAFTAR kemungkinan nama wilayah di Excel
# Digunakan untuk mencocokkan baris OPSEN dengan data PROV yang ada di dokumen.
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

EXCEL_PATH = r"d:/Project dan Laporan KP/template/SISTEM PENDAPATAN TEMPLATE.xlsm"

# ============================================================
# HEADER / JUDUL APLIKASI
# ============================================================
st.title("STS SAMSAT Garut - Sistem Ekstraksi PDF ke Excel")
st.markdown("Otomatisasi Input Data dari laporan PDF STS Online ke file Excel Master.")
st.divider()

# ============================================================
# SIDEBAR
# ============================================================
with st.sidebar:
    st.header("Pengaturan Input")

    selected_outlet = st.selectbox(
        "1. Pilih Outlet / Sumber STS:",
        options=list(OUTLET_MAP.keys()),
        help="Pilih outlet yang sesuai dengan file PDF yang akan di-upload."
    )

    selected_date = st.date_input(
        "2. Tanggal STS:",
        value=date(2026, 9, 18),
        help="Pilih tanggal yang tertera di dokumen STS Online."
    )

    uploaded_file = st.file_uploader(
        "3. Upload File PDF STS Online:",
        type=["pdf"],
        help="File PDF hasil cetak/save dari aplikasi web SAMSAT."
    )

    st.divider()
    st.header("Input Manual Tambahan")
    st.caption("Nilai berikut ditulis tangan dari pembimbing lapangan (kosongkan jika tidak ada):")
    in_adm_stnk = st.number_input("ADM STNK (Rp)", min_value=0, value=0, step=100000)
    in_adm_tnkb = st.number_input("ADM TNKB (Rp)", min_value=0, value=0, step=100000)

if uploaded_file is None:
    st.info("Silakan lengkapi pengaturan di sidebar kiri, lalu upload file PDF STS Online.")
    st.stop()

# ============================================================
# 1. BACA PDF
# ============================================================
reader = PyPDF2.PdfReader(uploaded_file)
full_text = ""
for page in reader.pages:
    full_text += page.extract_text() + "\n"

if not full_text.strip():
    st.error("Teks tidak dapat diekstrak dari PDF ini. Pastikan PDF bukan hasil scan gambar.")
    st.stop()

st.success(f"File **{uploaded_file.name}** berhasil dibaca. Outlet: **{selected_outlet}**")

# ============================================================
# 2. REGEX PARSING
# ============================================================

# ---- BAGIAN ATAS: Pemerintah Provinsi (PKB2 PROV) ----
# Format: KODE5 -NAMA BBNKB_Pok BBNKB_Dend Opsen_BBNKB_Dend Total_BBNKB_Dend PKB_Pok PKB_Dend PKB_Opsen_Dend Total_PKB_Dend Jumlah
pattern_prov = r"(\d{5})\s*-([A-Z0-9][A-Z0-9\s\.\,]+?)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)"
matches_prov = re.findall(pattern_prov, full_text)

data_prov = []
for m in matches_prov:
    kode = m[0].strip()
    nama_pdf = m[1].strip()
    # Lewati baris TOTAL, POLDA, JASA RAHARJA, dan baris yang tidak relevan
    if any(skip in nama_pdf.upper() for skip in ["TOTAL", "POLDA", "JASA RAHARJA"]):
        continue
    bbnkb_pokok       = int(m[2].replace(".", ""))
    bbnkb_denda       = int(m[3].replace(".", ""))
    total_bbnkb_denda = int(m[5].replace(".", ""))
    pkb_pokok         = int(m[6].replace(".", ""))
    # m[7]=PKBDenda, m[8]=PKBOpsenDenda, m[9]=Total PKB Denda (nilai gabungan)
    total_pkb_denda = int(m[9].replace(".", ""))

    # Cari nama wilayah Excel berdasarkan kode
    nama_excel = KODE_INSTANSI_MAP.get(kode, "")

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

# --- RESOLUSI AMBIGUITAS KABUPATEN BANDUNG BARAT ---
# Jika ada "BANDUNG BARAT" di PDF, cek apakah ia berada di satu grup (berdekatan) dengan Rancaekek (12400) atau Soreang (12410).
# Jika ya, maka dananya digabungkan ke Soreang. Jika terpisah, maka masuk ke PDLG.
for i, item in enumerate(data_prov):
    if "BANDUNG BARAT" in item["Nama di PDF"].upper():
        item["Nama di Excel"] = "WILAYAH KAB. BANDUNG BARAT (PDLG)"

df_prov = pd.DataFrame(data_prov)

# ---- BAGIAN TENGAH: PT. Jasa Raharja (REKAP HARIAN PROV - SWDKLLJ) ----
match_jr = re.search(r"JASA RAHARJA\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)", full_text)
swdkllj_pokok, swdkllj_denda, swdkllj_total = 0, 0, 0
if match_jr:
    swdkllj_pokok = int(match_jr.group(1).replace(".", ""))
    swdkllj_denda = int(match_jr.group(2).replace(".", ""))
    swdkllj_total = int(match_jr.group(3).replace(".", ""))

# ---- BAGIAN BAWAH: Kabupaten/Kota (PKB2 OPSEN) ----
# Hanya ambil baris induk Kab/Kota (kode 4-digit tanpa sub-kode)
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

opsen_index = 0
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
    
    # KUNCI: Untuk Opsen, nilai seringkali adalah gabungan dari beberapa cabang (misal Kota Bandung)
    # Kita harus mendistribusikan nilai Opsen ke seluruh cabang yang ditemukan di PROV secara proporsional.
    
    possible_names = KABKOTA_TO_PROV_NAMES.get(kode_kab, [])
    
    # Kumpulkan semua cabang yang benar-benar ADA di dokumen PROV
    matched_provs = []
    
    for prov_item in data_prov:
        if prov_item["Nama di Excel"] in possible_names:
            matched_provs.append(prov_item)
            
    # Fallback Ekstra Cerdas: Jika kode 4-digit belum terdaftar di dictionary
    if not matched_provs:
        kata_kunci = nama_kab_pdf.upper().replace("KABUPATEN", "KAB.").replace("KOTA ", "").strip()
        for prov_item in data_prov:
            if kata_kunci in prov_item["Nama di Excel"].upper():
                matched_provs.append(prov_item)
                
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

        # Split nilai secara proporsional berdasarkan kontribusi PKB Pokok di PROV
        total_pkb_prov = sum(p["PKB Pokok"] for p in matched_provs)
        total_bbnkb_prov = sum(p["BBNKB Pokok"] for p in matched_provs)
        
        rem_opsen_pkb = opsen_pkb
        rem_opsen_bbnkb = opsen_bbnkb
        
        for i, p in enumerate(matched_provs):
            if i == len(matched_provs) - 1:
                # Yang terakhir menerima semua sisa agar totalnya bulat pas (menghindari selisih 100 perak)
                branch_pkb = rem_opsen_pkb
                branch_bbnkb = rem_opsen_bbnkb
            else:
                if total_pkb_prov > 0:
                    branch_pkb = int(round(opsen_pkb * (p["PKB Pokok"] / total_pkb_prov)))
                else:
                    branch_pkb = opsen_pkb // len(matched_provs)
                    
                if total_bbnkb_prov > 0:
                    branch_bbnkb = int(round(opsen_bbnkb * (p["BBNKB Pokok"] / total_bbnkb_prov)))
                else:
                    branch_bbnkb = opsen_bbnkb // len(matched_provs)
                
                rem_opsen_pkb -= branch_pkb
                rem_opsen_bbnkb -= branch_bbnkb
                
            data_opsen.append({
                "Kode Kab/Kota":     kode_kab,
                "Nama di PDF":       nama_kab_pdf,
                "Nama di Excel":     p["Nama di Excel"],
                "Opsen BBNKB Pokok": branch_bbnkb,
                "Opsen PKB Pokok":   branch_pkb,
            })
    else:
        # Jika sama sekali tidak ada yang cocok di PROV, fallback 1 baris
        nama_excel = possible_names[0] if possible_names else ""
        data_opsen.append({
            "Kode Kab/Kota":     kode_kab,
            "Nama di PDF":       nama_kab_pdf,
            "Nama di Excel":     nama_excel,
            "Opsen BBNKB Pokok": opsen_bbnkb,
            "Opsen PKB Pokok":   opsen_pkb,
        })
    
    opsen_index += 1

df_opsen = pd.DataFrame(data_opsen)

# ============================================================
# 3. TAMPILKAN HASIL DI UI
# ============================================================
tab1, tab2, tab3 = st.tabs([
    "PKB2 PROV (Data Provinsi)",
    "PKB2 OPSEN (Data Kab/Kota)",
    "REKAP HARIAN PROV (SWDKLLJ)"
])
with tab1:
    st.subheader(f"Data Provinsi untuk Outlet: {selected_outlet}")
    if not df_prov.empty:
        st.dataframe(df_prov, use_container_width=True)
        c1, c2 = st.columns(2)
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("BBNKB Pokok", f"Rp {df_prov['BBNKB Pokok'].sum():,.0f}")
        c2.metric("Total BBNKB Denda", f"Rp {df_prov['Total BBNKB Denda'].sum():,.0f}")
        c3.metric("Total PKB Pokok", f"Rp {df_prov['PKB Pokok'].sum():,.0f}")
        c4.metric("Total PKB Denda", f"Rp {df_prov['Total PKB Denda'].sum():,.0f}")
    else:
        st.warning("Tidak ada data Provinsi yang berhasil diekstrak.")

with tab2:
    st.subheader("Data Kabupaten/Kota untuk PKB2 OPSEN")
    if not df_opsen.empty:
        st.dataframe(df_opsen, use_container_width=True)
        c1, c2 = st.columns(2)
        c1.metric("Total Opsen BBNKB Pokok", f"Rp {df_opsen['Opsen BBNKB Pokok'].sum():,.0f}")
        c2.metric("Total Opsen PKB Pokok", f"Rp {df_opsen['Opsen PKB Pokok'].sum():,.0f}")
    else:
        st.warning("Tidak ada data Kabupaten/Kota yang berhasil diekstrak.")

with tab3:
    st.subheader("Data Jasa Raharja (SWDKLLJ)")
    c1, c2, c3 = st.columns(3)
    c1.metric("SWDKLLJ Pokok", f"Rp {swdkllj_pokok:,.0f}")
    c2.metric("SWDKLLJ Denda", f"Rp {swdkllj_denda:,.0f}")
    c3.metric("Total SWDKLLJ", f"Rp {swdkllj_total:,.0f}")
    st.caption("(POLDA tidak pernah diinput ke dalam Excel)")

st.divider()

# ============================================================
# 4. INJECT KE EXCEL MASTER  (Pilihan C: langsung ke file asli)
# ============================================================
st.info(
    "⚠️ **Sebelum menekan Inject:** Tutup dulu file "
    "`SISTEM PENDAPATAN SEPTEMBER 2026.xlsm` di Microsoft Excel "
    "agar proses penyimpanan tidak bentrok."
)

if st.button("Inject ke Excel Master", type="primary"):
    with st.spinner("Membuka dan menyuntikkan data ke Excel... (mohon tunggu beberapa saat)"):
        try:
            map_data = OUTLET_MAP[selected_outlet]
            c_pkb   = map_data["pkb"]    # Kolom RP PKB Pokok
            c_denda = map_data["denda"]  # Kolom RP PKB Opsen Denda
            c_rekap = map_data["rekap"]  # Kolom outlet di REKAP HARIAN

            # Kolom BBNKB di PKB2 OPSEN (CN = kolom 92)
            C_BBNKB_POKOK_RP = 92
            C_BBNKB_DENDA_RP = 95

            # Helper: cari baris berdasarkan nama wilayah dari data list in-memory (sangat cepat)
            def find_region_row_list(vals, start_r, end_r, nama_excel):
                if not nama_excel:
                    return None
                for r in range(start_r, end_r):
                    if r - 1 < len(vals):
                        v = vals[r - 1][1]  # Kolom ke-2 (B) adalah nama wilayah
                        if v and isinstance(v, str):
                            if nama_excel.upper() in v.upper() or v.upper() in nama_excel.upper():
                                return r
                return None

            # --------------------------------------------------------
            # TAHAP 1: Backup file asli
            # --------------------------------------------------------
            backup_dir  = os.path.join(os.path.dirname(EXCEL_PATH), "BACKUP_OTOMATIS")
            os.makedirs(backup_dir, exist_ok=True)
            ts          = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_path = os.path.join(backup_dir, f"BACKUP_{ts}_SISTEM_PENDAPATAN_SEPTEMBER_2026.xlsm")
            shutil.copy2(EXCEL_PATH, backup_path)

            # --------------------------------------------------------
            # TAHAP 2: Buka dan Modifikasi via xlwings (Single Pass)
            # --------------------------------------------------------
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
                # Buka file tanpa update links eksternal agar tidak tertahan popup
                xwb = xl_app.books.open(EXCEL_PATH, update_links=False)
                xl_app.calculation = 'manual'

                # -- PKB2 PROV --
                ws_prov = xwb.sheets["PKB2 PROV"]
                # Baca range sekaligus ke list untuk pencarian baris ultra-cepat
                prov_vals = ws_prov.range("A1:B2000").value
                
                base_row_prov = None
                if prov_vals:
                    for i, row in enumerate(prov_vals):
                        if i < 4: continue # Lewati baris awal
                        v = row[0] # Kolom A adalah tanggal
                        if isinstance(v, datetime) and v.date() == selected_date:
                            base_row_prov = i + 1
                            break

                if base_row_prov:
                    # Agregasi data (berjaga-jaga jika ada 2 baris PDF yang mengarah ke 1 baris Excel, contoh: Soreang)
                    agg_prov = {}
                    for item in data_prov:
                        nx = item["Nama di Excel"]
                        if not nx:
                            skipped_prov.append(item["Kode"] + " " + item["Nama di PDF"])
                            continue
                        if nx not in agg_prov:
                            agg_prov[nx] = {"PKB": 0, "Denda": 0, "BBNKB": 0, "BBNKB_Denda": 0}
                        agg_prov[nx]["PKB"] += item["PKB Pokok"]
                        agg_prov[nx]["Denda"] += item["Total PKB Denda"]
                        agg_prov[nx]["BBNKB"] += item["BBNKB Pokok"]
                        agg_prov[nx]["BBNKB_Denda"] += item["Total BBNKB Denda"]

                    for name, vals in agg_prov.items():
                        r_reg = find_region_row_list(prov_vals, base_row_prov + 1, base_row_prov + 45, name)
                        if r_reg:
                            changes.append((ws_prov, r_reg, c_pkb,   vals["PKB"]))
                            changes.append((ws_prov, r_reg, c_denda, vals["Denda"]))
                            if selected_outlet == "Induk Garut":
                                changes.append((ws_prov, r_reg, C_BBNKB_POKOK_RP, vals["BBNKB"]))
                                changes.append((ws_prov, r_reg, C_BBNKB_DENDA_RP, vals["BBNKB_Denda"]))
                            injected_prov += 1
                        else:
                            skipped_prov.append(name)
                else:
                    skipped_prov.append(f"Tanggal {selected_date} tidak ditemukan di sheet PKB2 PROV")

                # -- PKB2 OPSEN --
                ws_opsen = xwb.sheets["PKB2 OPSEN"]
                opsen_vals = ws_opsen.range("A1:B2000").value
                
                base_row_opsen = None
                if opsen_vals:
                    for i, row in enumerate(opsen_vals):
                        if i < 4: continue
                        v = row[0]
                        if isinstance(v, datetime) and v.date() == selected_date:
                            base_row_opsen = i + 1
                            break

                if base_row_opsen:
                    # Agregasi data opsen
                    agg_opsen = {}
                    for item in data_opsen:
                        nx = item["Nama di Excel"]
                        if not nx:
                            skipped_opsen.append(item["Kode Kab/Kota"] + " " + item["Nama di PDF"])
                            continue
                        if nx not in agg_opsen:
                            agg_opsen[nx] = {"PKB": 0, "BBNKB": 0}
                        agg_opsen[nx]["PKB"] += item["Opsen PKB Pokok"]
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
                    skipped_opsen.append(f"Tanggal {selected_date} tidak ditemukan di sheet PKB2 OPSEN")

                # -- REKAP HARIAN PROV --
                ws_rekap = xwb.sheets["REKAP HARIAN PROV"]
                rekap_vals = ws_rekap.range("A1:B2000").value
                
                if rekap_vals:
                    for i, row in enumerate(rekap_vals):
                        if i < 4: continue
                        v = row[1] # Kolom B adalah tanggal untuk Rekap
                        if isinstance(v, datetime) and v.date() == selected_date:
                            r = i + 1
                            changes.append((ws_rekap, r + 6,  c_rekap, swdkllj_total))
                            # Hanya inject ADM STNK/TNKB jika nilainya > 0
                            if in_adm_stnk > 0:
                                changes.append((ws_rekap, r + 7,  c_rekap, in_adm_stnk))
                            if in_adm_tnkb > 0:
                                changes.append((ws_rekap, r + 8,  c_rekap, in_adm_tnkb))
                            rekap_done = True
                            break

                # Terapkan semua perubahan sel sekaligus
                for sheet_obj, row, col, val in changes:
                    sheet_obj.cells(row, col).value = val
                
                # Kembalikan kalkulasi ke otomatis lalu simpan
                xl_app.calculation = 'automatic'
                xl_app.calculate()
                
                xwb.save()
                xwb.close()
            finally:
                xl_app.quit()

            # --------------------------------------------------------
            # TAMPILKAN RINGKASAN
            # --------------------------------------------------------
            st.success("✅ Selesai! Data langsung disimpan ke file Excel Master asli.")
            st.info(f"🗂️ Backup otomatis tersimpan di:\n`{backup_path}`")
            col1, col2, col3 = st.columns(3)
            col1.metric("PKB2 PROV (injected)",  f"{injected_prov} wilayah")
            col2.metric("PKB2 OPSEN (injected)", f"{injected_opsen} kab/kota")
            col3.metric("REKAP HARIAN PROV",     "Berhasil" if rekap_done else "Tidak ditemukan tanggal")

            if skipped_prov:
                st.warning(f"PKB2 PROV — tidak cocok / belum di-mapping: {', '.join(skipped_prov)}")
            if skipped_opsen:
                st.warning(f"PKB2 OPSEN — tidak cocok: {', '.join(skipped_opsen)}")

        except PermissionError:
            st.error(
                "❌ **Gagal: File Excel sedang terbuka di Microsoft Excel!**\n\n"
                "Tutup file `SISTEM PENDAPATAN SEPTEMBER 2026.xlsm` di Excel terlebih dahulu, "
                "lalu tekan tombol Inject lagi."
            )
        except Exception as e:
            st.error(f"Terjadi kesalahan: {e}")
