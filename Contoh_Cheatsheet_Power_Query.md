# Contoh Praktis — Cheatsheet Power Query

Setiap bagian berisi skenario nyata + langkah UI dan/atau kode M yang dihasilkan. Bisa dicoba langsung lewat **Data → Get Data** atau tempel di **Advanced Editor**.

---

## 1. Sumber Data (Get Data)

**Kasus:** HR punya folder berisi 12 file Excel absensi (1 file per bulan), format sama persis. Daripada import satu-satu, pakai **From Folder**.

Langkah:
1. `Data → Get Data → From File → From Folder`
2. Pilih folder → klik **Combine & Transform**
3. Power Query otomatis gabung semua file jadi 1 tabel

```m
let
    Sumber = Folder.Files("C:\Laporan\Absensi 2026"),
    FilterExcel = Table.SelectRows(Sumber, each Text.EndsWith([Name], ".xlsx")),
    GabungSemua = Table.Combine(FilterExcel[Content])
in
    GabungSemua
```

---

## 2. Tombol Penting di Editor

**Kasus:** Setelah import data penjualan, ternyata step "Changed Type" salah karena kolom Tanggal terbaca sebagai teks. Perbaiki lewat **Applied Steps**.

Langkah:
1. Di panel kanan **Applied Steps**, klik ikon gerigi ⚙ di step "Changed Type"
2. Ubah tipe kolom Tanggal dari `Text` ke `Date`
3. Klik **Close & Load** untuk terapkan ke sheet

```m
= Table.TransformColumnTypes(SumberData, {{"Tanggal", type date}})
```

---

## 3. Transformasi Data Dasar

**Kasus:** Data pelanggan hasil export dari website punya kolom kosong, spasi berlebih di nama, dan huruf tidak konsisten (kadang besar kadang kecil).

```m
let
    Sumber = Excel.CurrentWorkbook(){[Name="DataPelanggan"]}[Content],
    HapusBarisKosong = Table.SelectRows(Sumber, each [Nama] <> null),
    BersihkanNama = Table.TransformColumns(HapusBarisKosong, {{"Nama", Text.Trim}}),
    KapitalDepan = Table.TransformColumns(BersihkanNama, {{"Nama", Text.Proper}}),
    HapusKolomTidakPerlu = Table.RemoveColumns(KapitalDepan, {"KolomSampah1", "KolomSampah2"}),
    HapusDuplikatEmail = Table.Distinct(HapusKolomTidakPerlu, {"Email"})
in
    HapusDuplikatEmail
```

---

## 4. Kolom Kustom (Custom Column)

**Kasus:** Dashboard mahasiswa (mirip proyek Power BI Anda) — butuh kolom **Kategori Kecanduan** berdasarkan skor, dan kolom **Kelompok Usia**.

Langkah: `Add Column → Custom Column`

```m
// Kolom: Kategori Kecanduan
= if [Skor_Kecanduan] >= 8 then "Tinggi"
  else if [Skor_Kecanduan] >= 5 then "Sedang"
  else "Rendah"
```

```m
// Kolom: Kelompok Usia
= if [Usia] < 20 then "Remaja Akhir"
  else if [Usia] <= 22 then "Dewasa Awal"
  else "Dewasa"
```

```m
// Kolom: gabungan Nama + NIM untuk label unik
= [Nama] & " (" & Text.From([NIM]) & ")"
```

---

## 5. Group By (Agregasi Data)

**Kasus:** Dari data transaksi mentah (ribuan baris per transaksi), buat ringkasan total penjualan dan jumlah transaksi per kategori produk.

Langkah: `Home → Group By` → pilih kolom **Kategori**, tambah 2 agregasi.

```m
let
    Sumber = DataTransaksi,
    Diringkas = Table.Group(Sumber, {"Kategori"}, {
        {"Total Penjualan", each List.Sum([Nominal]), type number},
        {"Jumlah Transaksi", each Table.RowCount(_), type number},
        {"Rata-rata per Transaksi", each List.Average([Nominal]), type number}
    })
in
    Diringkas
```

**Hasil:**

| Kategori | Total Penjualan | Jumlah Transaksi | Rata-rata per Transaksi |
|---|---|---|---|
| Elektronik | 150.000.000 | 320 | 468.750 |
| Fashion | 85.000.000 | 610 | 139.344 |

---

## 6. Pivot & Unpivot

**Kasus:** Data penjualan per bulan diekspor dengan format lebar (1 kolom per bulan) — sulit dianalisis di Power BI. Perlu diubah ke format panjang.

**Data awal:**
| Produk | Jan | Feb | Mar |
|---|---|---|---|
| Kopi | 100 | 120 | 90 |

Langkah: pilih kolom **Produk** → klik kanan → `Unpivot Other Columns`

```m
= Table.UnpivotOtherColumns(SumberData, {"Produk"}, "Bulan", "Penjualan")
```

**Hasil:**
| Produk | Bulan | Penjualan |
|---|---|---|
| Kopi | Jan | 100 |
| Kopi | Feb | 120 |
| Kopi | Mar | 90 |

**Kasus kebalikan (Pivot):** ubah data panjang di atas kembali ke format lebar untuk laporan ringkas per bulan.

```m
= Table.Pivot(SumberData, List.Distinct(SumberData[Bulan]), "Bulan", "Penjualan", List.Sum)
```

---

## 7. Merge Query (Setara VLOOKUP/JOIN)

**Kasus:** Tabel transaksi cuma punya `KodeProduk`, tapi laporan butuh `NamaProduk` dan `Kategori` dari tabel master produk.

Langkah: `Home → Merge Queries` → pilih `TabelTransaksi` dan `TabelMasterProduk`, cocokkan kolom `KodeProduk`, pilih `Left Outer`.

```m
let
    Gabung = Table.NestedJoin(TabelTransaksi, {"KodeProduk"}, TabelMasterProduk, {"KodeProduk"}, "DataProduk", JoinKind.LeftOuter),
    Expand = Table.ExpandTableColumn(Gabung, "DataProduk", {"NamaProduk", "Kategori"}, {"NamaProduk", "Kategori"})
in
    Expand
```

**Kasus Left Anti (cari data yang TIDAK match):** cek transaksi yang kode produknya tidak terdaftar di master (kemungkinan data error/produk baru belum didaftarkan).

```m
= Table.NestedJoin(TabelTransaksi, {"KodeProduk"}, TabelMasterProduk, {"KodeProduk"}, "Cek", JoinKind.LeftAnti)
```

---

## 8. Append Query (Setara UNION)

**Kasus:** Data penjualan Januari, Februari, Maret ada di query terpisah (hasil import per bulan), digabung jadi 1 tabel Q1.

```m
let
    GabunganQ1 = Table.Combine({DataJanuari, DataFebruari, DataMaret})
in
    GabunganQ1
```

Lewat UI: `Home → Append Queries → Three or more tables` → pilih ketiga query → OK.

---

## 9. Parameter Query

**Kasus:** Laporan bulanan yang sama dipakai ulang tiap bulan — hanya filter tahun & bulan yang berubah. Daripada edit kode tiap bulan, buat parameter.

Langkah: `Home → Manage Parameters → New Parameter`
- Nama: `BulanLaporan`, Tipe: Number, Current Value: `8`

```m
let
    Sumber = DataTransaksi,
    Filtered = Table.SelectRows(Sumber, each Date.Month([Tanggal]) = BulanLaporan)
in
    Filtered
```

Bulan depan, tinggal ubah nilai parameter `BulanLaporan` dari 8 ke 9 — semua query yang bergantung otomatis ikut ter-filter ulang.

---

## 10. Fungsi M Language

**Kasus gabungan:** Membersihkan kolom nomor telepon pelanggan yang formatnya berantakan (`"0812-3456-7890"`, `" 081234567890 "`, `"+62 812 3456 7890"`).

```m
let
    Sumber = DataPelanggan,
    HapusSpasi = Table.TransformColumns(Sumber, {{"NoHP", Text.Trim}}),
    HapusStrip = Table.TransformColumns(HapusSpasi, {{"NoHP", each Text.Replace(_, "-", "")}}),
    HapusSpasiTengah = Table.TransformColumns(HapusStrip, {{"NoHP", each Text.Replace(_, " ", "")}}),
    NormalisasiAwalan = Table.TransformColumns(HapusSpasiTengah, {{"NoHP", each 
        if Text.StartsWith(_, "+62") then "0" & Text.RemoveRange(_, 0, 3)
        else _
    }})
in
    NormalisasiAwalan
```

**Kasus tanggal:** Hitung umur data (berapa hari sejak transaksi) untuk analisis aging piutang.

```m
= Table.AddColumn(SumberData, "UmurHari", each Duration.Days(DateTime.LocalNow() - [TanggalTransaksi]), Int64.Type)
```

---

## 11. Query Dependency (Reference & Disable Load)

**Kasus:** Query `DataMentah_Absensi` hanya perantara (belum dibersihkan), lalu direferensikan jadi 2 laporan berbeda: `Laporan_Keterlambatan` dan `Laporan_Kehadiran`.

Langkah:
1. Query `DataMentah_Absensi` → klik kanan → **Disable Load** (tidak perlu muncul sebagai tabel di Excel)
2. Klik kanan `DataMentah_Absensi` → **Reference** → beri nama `Laporan_Keterlambatan`
3. Ulangi Reference untuk `Laporan_Kehadiran`
4. Tiap query turunan punya transformasi sendiri-sendiri, tapi sama-sama sumber dari 1 tempat — kalau sumber diperbaiki, otomatis semua laporan turunan ikut ter-update.

```m
// Query: Laporan_Keterlambatan (mereferensikan DataMentah_Absensi)
let
    Sumber = DataMentah_Absensi,
    FilterTerlambat = Table.SelectRows(Sumber, each [Status] = "TERLAMBAT")
in
    FilterTerlambat
```

---

## 12. Refresh Data

**Kasus:** Dashboard KPI harus selalu menampilkan data terbaru setiap file dibuka, tanpa staff harus klik Refresh manual.

Langkah:
1. `Data → Queries & Connections` → klik kanan query → **Properties**
2. Centang **"Refresh data when opening the file"**
3. (Opsional) Centang **"Refresh every X minutes"** kalau sumber data eksternal (database/web) sering berubah real-time

---

## 13. Error Handling

**Kasus:** Kolom `Nominal` di data mentah kadang berisi teks (misal salah input `"lima ratus ribu"` alih-alih angka), menyebabkan error saat convert ke Number.

```m
let
    Sumber = DataTransaksi,
    UbahTipe = Table.TransformColumnTypes(Sumber, {{"Nominal", Int64.Type}}),
    // Tandai baris error tanpa menghentikan proses
    TandaiError = Table.AddColumn(UbahTipe, "StatusData", each 
        try ([Nominal] + 0) otherwise "DATA TIDAK VALID"),
    // Pisahkan baris bermasalah untuk dicek manual oleh staff
    BarisError = Table.SelectRowsWithErrors(UbahTipe)
in
    TandaiError
```

Baris di `BarisError` bisa di-load ke sheet terpisah bernama misalnya **"Data Perlu Dicek"**, supaya staff tahu persis baris mana yang harus diperbaiki manual.

---

## 14. Kombinasi Power Query + VBA (Skenario Nyata)

**Kasus:** Setiap Senin pagi, laporan penjualan mingguan harus: (1) di-refresh dari Power Query, (2) di-export PDF, (3) dikirim email ke manajer.

```vba
Sub LaporanMingguanOtomatis()
    ' 1. Refresh semua Power Query
    ThisWorkbook.RefreshAll
    
    ' Tunggu refresh selesai (Power Query async, kasih jeda)
    Application.Wait Now + TimeValue("0:00:05")
    
    ' 2. Export sheet laporan ke PDF
    Dim namaFile As String
    namaFile = ThisWorkbook.Path & "\Laporan_Mingguan_" & Format(Date, "yyyymmdd") & ".pdf"
    ThisWorkbook.Sheets("Laporan Ringkasan").ExportAsFixedFormat Type:=xlTypePDF, Filename:=namaFile
    
    ' 3. Kirim via Outlook
    Dim OutlookApp As Object, OutlookMail As Object
    Set OutlookApp = CreateObject("Outlook.Application")
    Set OutlookMail = OutlookApp.CreateItem(0)
    With OutlookMail
        .To = "manajer@perusahaan.com"
        .Subject = "Laporan Penjualan Mingguan - " & Format(Date, "dd/mm/yyyy")
        .Body = "Terlampir laporan penjualan minggu ini (data sudah ter-update otomatis)."
        .Attachments.Add namaFile
        .Send
    End With
    
    MsgBox "Laporan mingguan berhasil dibuat dan dikirim!"
End Sub
```
> Ini contoh nyata kombinasi terbaik: **Power Query** untuk transformasi data berat, **VBA** untuk otomatisasi proses & interaksi sistem lain (lihat bagian 14 di cheatsheet).

---

## 15. Tips Praktis (Contoh Penerapan)

**Kasus:** Query jadi lambat karena urutan step tidak efisien — filter dilakukan di step terakhir, padahal seharusnya di awal.

❌ **Kurang efisien** (filter di akhir, setelah semua transformasi berat):
```m
let
    Sumber = DataBesar,               // 500.000 baris
    Transform1 = ..., // proses semua 500rb baris
    Transform2 = ..., // proses semua 500rb baris lagi
    FilterAkhir = Table.SelectRows(Transform2, each [Tahun] = 2026)  // baru difilter di akhir
in
    FilterAkhir
```

✅ **Lebih efisien** (filter di awal, sisa proses cuma untuk data yang relevan):
```m
let
    Sumber = DataBesar,
    FilterAwal = Table.SelectRows(Sumber, each [Tahun] = 2026),  // filter dulu, sisa cuma beberapa ribu baris
    Transform1 = ..., // proses jauh lebih ringan
    Transform2 = ...
in
    Transform2
```

Prinsipnya: **kurangi jumlah baris/kolom sedini mungkin**, supaya step-step berikutnya tidak memproses data yang nantinya toh akan dibuang.
