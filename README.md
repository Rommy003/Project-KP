# Sistem Pengolahan STS - SAMSAT Garut

Aplikasi demonstrasi untuk membaca PDF STS, menampilkan hasil parsing, dan menulis data ke workbook Excel melalui Microsoft Excel desktop.

## Komponen

- **Frontend:** React 18 + Vite.
- **Backend:** FastAPI + PyPDF2.
- **Integrasi Excel:** xlwings; proses injeksi memerlukan Windows dan Microsoft Excel desktop terpasang.
- **Workbook demonstrasi:** `template/SISTEM PENDAPATAN TEMPLATE.xlsm`.

## Persyaratan

- Windows 10/11.
- Python 3.10 atau lebih baru.
- Node.js versi LTS yang masih didukung beserta npm.
- Microsoft Excel desktop yang kompatibel dengan instalasi Python dan xlwings.
- PDF STS berbasis teks (PDF hasil scan gambar tidak dapat diparsing tanpa OCR).

## Instalasi awal

Buka PowerShell pada folder proyek.

### 1. Siapkan backend Python

```powershell
py -3 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

Jika PowerShell menolak aktivasi environment, jalankan satu kali untuk sesi terminal ini:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\.venv\Scripts\Activate.ps1
```

### 2. Siapkan frontend

Buka terminal PowerShell kedua:

```powershell
cd frontend
Copy-Item .env.example .env
npm ci
```

Nilai awal `VITE_API_URL` adalah `http://localhost:8000`. Ubah hanya jika backend berjalan pada alamat/port lain. Setelah mengubah `.env`, restart Vite.

## Menjalankan aplikasi

Jalankan backend dari root proyek pada terminal pertama:

```powershell
.\.venv\Scripts\Activate.ps1
python -m uvicorn api.main:app --reload --host 127.0.0.1 --port 8000
```

Jalankan frontend dari folder `frontend` pada terminal kedua:

```powershell
npm run dev -- --host 127.0.0.1
```

Buka alamat yang dicetak Vite, biasanya `http://localhost:5173`.

Jangan tutup kedua terminal selama demonstrasi. Backend dapat diperiksa melalui `http://localhost:8000/`.

## Workbook dan keamanan demonstrasi

Secara default backend menggunakan workbook relatif:

`template/SISTEM PENDAPATAN TEMPLATE.xlsm`

Pastikan file tersebut tersedia di komputer demonstrasi dan **gunakan salinan yang memang disetujui untuk demonstrasi**, bukan workbook produksi atau yang berisi data sensitif. Injeksi mengubah workbook yang dipilih dan membuat backup otomatis di folder `template/BACKUP_OTOMATIS`.

Untuk menunjuk workbook lain tanpa mengubah kode, set environment variable sebelum menyalakan backend:

```powershell
$env:SAMSAT_EXCEL_PATH = "D:\Lokasi Demo\Workbook Demo.xlsm"
python -m uvicorn api.main:app --reload --host 127.0.0.1 --port 8000
```

Pastikan workbook ditutup sebelum menekan tombol injeksi. Sistem akan menolak proses jika mendeteksi workbook sedang terbuka.

## Alur demonstrasi

1. Siapkan workbook demonstrasi dan tutup file tersebut di Excel.
2. Jalankan backend dan frontend.
3. Pilih outlet serta tanggal sesuai PDF STS.
4. Isi ADM STNK/TNKB bila diperlukan.
5. Unggah PDF, lalu pilih **Parsing & Preview Data**.
6. Cocokkan wilayah dan angka preview dengan PDF asli.
7. Tekan **Inject ke Excel Master** hanya setelah data dan workbook tujuan benar.
8. Tinjau hasil injeksi; gunakan tombol buka backup atau workbook jika diperlukan.

Untuk demonstrasi akademik, sebaiknya gunakan salinan workbook yang datanya sudah disanitasi atau data yang memang diizinkan untuk dibagikan. Jangan sertakan PDF STS asli, workbook produksi, atau backup berisi data penerimaan tanpa persetujuan instansi.

## Paket yang dikirim ke pembimbing

Sertakan:

- Source code proyek (`api`, `frontend/src`, file konfigurasi, README, `requirements.txt`, dan `frontend/package-lock.json`).
- PDF laporan atau panduan singkat demonstrasi, jika diminta.
- Screenshot alur aplikasi dan bukti pengujian.
- Workbook demo tersanitasi hanya bila pembimbing perlu menjalankan fitur injeksi.
- Contoh PDF sintetis atau PDF yang telah mendapat izin untuk dibagikan.

Jangan sertakan:

- `.venv`, `frontend/node_modules`, `frontend/dist` (dapat dibuat ulang saat instalasi).
- Isi `BACKUP_OTOMATIS`.
- Workbook produksi atau PDF STS yang memuat informasi operasional/keuangan tanpa izin.
- `.env` lokal; kirim `.env.example` sebagai contoh konfigurasi.

## Validasi sebelum dikirim

Dari root proyek:

```powershell
.\.venv\Scripts\Activate.ps1
python -m py_compile api\main.py
```

Dari folder `frontend`:

```powershell
npm run lint
npm run build
```

Catatan: hasil injeksi ke workbook harus diverifikasi secara manual menggunakan salinan demo sebelum aplikasi didemonstrasikan.
