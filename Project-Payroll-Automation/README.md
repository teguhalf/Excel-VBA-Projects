# 📊 Excel VBA Payroll Automation (`Payroll_PTN_December_Automation`)

Automasi penggajian (*payroll*) karyawan *end-to-end* berbasis **Microsoft Excel & VBA (Macro)** yang mencakup pembersihan data kotor (*data cleaning*), perhitungan gaji & potongan berbasis parameter dinamis, hingga pencetakan slip gaji PDF otomatis per karyawan.

---

## ✨ Fitur Utama

- **Automated Data Cleaning (`Clean_All_Data`)**
  - Menghapus spasi berlebih (*leading/trailing* & spasi ganda) menggunakan `WorksheetFunction.Trim`.
  - Menstandarisasi kapitalisasi teks (Nama, Divisi, Status Kerja, `ID_Karyawan`).
  - Menyeragamkan format tanggal masuk campuran (`YYYY-MM-DD` dan `DD/MM/YYYY`) ke tipe *Date* Excel (`dd-mm-yyyy`).
  - Mendeteksi & menandai email kosong dengan label `"BELUM_ADA_EMAIL"` (*highlight* kuning).
  - Mengonversi nilai kosong atau non-numerik (`"-"`, `"N/A"`) pada kolom `Jam_Lembur` dan `Potongan_Kasbon` menjadi `0`.
  - Menghapus baris duplikat `ID_Karyawan` di `Data_Presensi_Lembur`.
- **Dynamic Payroll Calculation (`Hitung_Payroll_Ke_Rekap`)**
  - Menggabungkan data relasional dari `Master_Karyawan` dan `Data_Presensi_Lembur` secara cepat menggunakan `Scripting.Dictionary`.
  - Membaca seluruh tarif tunjangan, lembur, denda, BPJS, PPh 21, dan insentif KPI langsung dari sheet `Panduan_&_Parameter` (tidak di-*hardcode* di dalam rumus).
  - Menghasilkan tabel rekapitulasi lengkap di sheet `Rekap_Gaji_Bersih`.
- **One-Click PDF Payslip Generator (`Export_Slip_Gaji_PDF`)**
  - Mengisi `Template_Slip_Gaji` secara otomatis untuk setiap karyawan.
  - Mengekspor seluruh slip gaji menjadi file PDF terpisah (1 halaman *Landscape*) ke folder `Slip_Gaji_Des_2026/`.
  - Memperbarui kolom `Status_PDF` pada sheet rekap menjadi `"Tergenerate"`.
- **Safe & Clean VBA Architecture**
  - Menggunakan `Option Explicit`, validasi keberadaan sheet (`GetSheetSafe`), dan *error handling* (`On Error GoTo ErrHandler`).
  - Optimasi performa menggunakan `Application.ScreenUpdating = False` dan `Application.Calculation = xlCalculationManual`.

---

## 🔄 Alur Kerja (Flowchart)

```mermaid
flowchart TD
    A[Mulai: Input Data Mentah] --> B[Clean_All_Data]
    B --> B1[Trim, Proper Case & Format Tanggal]
    B --> B2[Validasi Angka & Hapus Duplikat ID]
    B1 & B2 --> C[Hitung_Payroll_Ke_Rekap]
    C --> C1[Baca Tarif di Panduan_&_Parameter]
    C --> C2[Join via Scripting.Dictionary]
    C1 & C2 --> C3[Hitung Bruto, BPJS TK, PPh 21, Denda & THP]
    C3 --> D[Tulis Output ke Rekap_Gaji_Bersih]
    D --> E[Export_Slip_Gaji_PDF]
    E --> E1[Isi Template_Slip_Gaji per Karyawan]
    E1 --> E2[Export PDF ke Folder Slip_Gaji_Des_2026/]
    E2 --> F[Update Status_PDF: Tergenerate & Selesai]
```

---

## 📁 Struktur Repository

```text
.
├── VBA/                                         # Source code modul VBA (.bas) hasil export
│   ├── modDataCleaning.bas                      # Prosedur Clean_All_Data
│   ├── modPayrollCalc.bas                       # Prosedur Hitung_Payroll_Ke_Rekap
│   └── modExportPDF.bas                         # Prosedur Export_Slip_Gaji_PDF
├── Payroll_PTN_December_Automation.xlsm         # File Excel utama (berisi makro & hasil automasi)
├── Payroll_PTN_December_Automation_Raw.xlsx     # File data mentah awal (sebelum cleaning & hitung)
└── README.md                                    # Dokumentasi proyek
```

---

## 🗂️ Arsitektur Sheet di dalam Workbook

| Nama Sheet | Fungsi | Keterangan Data Dummy |
| :--- | :--- | :--- |
| `Panduan_&_Parameter` | Pusat acuan tarif & aturan hitung | Tarif makan/transport, lembur, denda, BPJS TK, PPh 21, & KPI |
| `Master_Karyawan` | Data induk karyawan | 85 karyawan, 10 divisi, status Tetap & Kontrak (disisipi data kotor) |
| `Data_Presensi_Lembur` | Data absensi & kinerja bulanan | Periode Desember 2026, 88 baris (termasuk 3 duplikat & nilai non-numerik) |
| `Rekap_Gaji_Bersih` | Output hasil perhitungan | Berisi rincian Bruto, Potongan, THP, dan `Status_PDF` |
| `Template_Slip_Gaji` | Cetakan slip gaji siap ekspor | Format 1 halaman *Landscape* (`A1:D16`) |

---

## 🧮 Logika Perhitungan Gaji

| Komponen | Rumus / Aturan Simulasi |
| :--- | :--- |
| **Tunjangan Makan & Transport** | `Hari_Hadir × (Rp35.000 + Rp25.000)` |
| **Uang Lembur** | `Jam_Lembur × Rp35.000` |
| **Insentif KPI** | Skor ≥ 90: `15% × Gaji Pokok` \| Skor 75–89: `8% × Gaji Pokok` \| < 75: `0` |
| **Total Bruto** | `Gaji Pokok + Tunjangan Jabatan + Tunj. Makan/Transport + Uang Lembur + Insentif KPI` |
| **BPJS Ketenagakerjaan** | JHT `2% × (Gapok + Tunj. Jabatan)` + JP `1% × Min(Gapok + Tunj. Jabatan, Rp10.547.400)` |
| **Simulasi PPh 21** | `5% × (Bruto - Rp5.400.000)` (jika Bruto > Rp5.400.000) |
| **Denda Terlambat & Alpha** | Terlambat: `Frekuensi × Rp25.000` \| Alpha: `Hari_Alpha × Rp150.000` |
| **Gaji Bersih (THP)** | `Total Bruto - (BPJS TK + PPh 21 + Terlambat + Alpha + Kasbon)` |

---

## 🚀 Cara Menggunakan

1. Unduh file **`Payroll_PTN_December_Automation.xlsm`** dan simpan di folder lokal (misalnya `C:\Payroll_VBA\`).
2. Buka file tersebut menggunakan **Microsoft Excel** (Windows) lalu klik **Enable Content / Enable Macros**.
3. Pastikan file sudah di-*Save* di lokasi lokal agar `ThisWorkbook.Path` terbaca saat membuat folder PDF.
4. Jalankan makro secara berurutan melalui `Alt + F8`:
   1. `Clean_All_Data` — membersihkan data kotor pada kedua sheet sumber.
   2. `Hitung_Payroll_Ke_Rekap` — menghitung gaji dan mengisi `Rekap_Gaji_Bersih`.
   3. `Export_Slip_Gaji_PDF` — membuat folder `Slip_Gaji_Des_2026` dan mengekspor 85 file PDF.
   *(Catatan: Jika ingin mengulang simulasi dari awal, Anda bisa melihat atau menyalin kembali data mentah dari `Payroll_PTN_December_Automation_Raw.xlsx`.)*

> **Tips Menghindari Error `Document not saved.` saat Ekspor PDF:**
> Pastikan tidak ada file PDF hasil ekspor sebelumnya yang sedang terbuka di *PDF Viewer* atau **Preview Pane** File Explorer (`Alt + P`), karena Windows akan mengunci file sehingga tidak dapat ditimpa oleh VBA.

---

## 👨‍💻 Author

**Muhammad Teguh Alfian**  
- LinkedIn: [linkedin.com/in/teguh-alf](https://www.linkedin.com/in/teguh-alf/)
