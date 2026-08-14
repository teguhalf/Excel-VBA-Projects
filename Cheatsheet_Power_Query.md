# Cheatsheet Power Query (Excel)

Power Query = tools untuk **import, bersihkan, dan transformasi data** sebelum masuk ke Excel. Bahasa di baliknya bernama **M Language** (Power Query Formula Language).

Akses: **Data → Get Data / Get & Transform** atau buka Editor lewat **Data → Queries & Connections → klik kanan query → Edit**.

---

## 1. Sumber Data (Get Data)

| Sumber | Lokasi Menu |
|---|---|
| File Excel/CSV/Text | Data → Get Data → From File |
| Folder (gabung banyak file sekaligus) | Data → Get Data → From File → From Folder |
| Database (SQL Server, MySQL, dll) | Data → Get Data → From Database |
| Web (scrape tabel dari halaman web) | Data → Get Data → From Web |
| Data dari tabel/range di sheet yang sama | Data → From Table/Range |

Setelah connect, data masuk ke **Power Query Editor** untuk ditransformasi sebelum di-**Load** ke Excel.

---

## 2. Tombol Penting di Power Query Editor

| Tombol/Menu | Fungsi |
|---|---|
| **Close & Load** | Load hasil transformasi ke sheet baru |
| **Close & Load To...** | Pilih tujuan load (Table, PivotTable, Connection Only) |
| **Refresh** | Update data terbaru dari sumber (Data → Refresh All) |
| **Applied Steps** (panel kanan) | Riwayat semua langkah transformasi, bisa diedit/dihapus/diurutkan ulang |
| **Advanced Editor** | Lihat/edit kode M mentah langsung |

---

## 3. Transformasi Data Dasar

### Hapus & Pilih Kolom
- **Remove Columns** → hapus kolom terpilih
- **Remove Other Columns** → hapus semua KECUALI kolom terpilih (berguna untuk cleanup cepat)
- **Choose Columns** → pilih kolom mana yang ditampilkan

### Filter Baris
- Klik dropdown di header kolom → filter seperti Excel biasa (contains, equals, greater than, dll)
- **Remove Rows → Remove Blank Rows** → hapus baris kosong
- **Remove Rows → Remove Duplicates** → hapus baris duplikat
- **Remove Rows → Remove Errors** → hapus baris yang mengandung error

### Ubah Tipe Data
- Klik ikon tipe data di header kolom (123, ABC, kalender, dll)
- Atau: **Transform → Data Type**

### Split Kolom
- **Transform → Split Column**
  - By Delimiter (misal pisah "Nama;Alamat" berdasarkan `;`)
  - By Number of Characters
  - By Positions

### Gabung Kolom
- Select 2+ kolom → **Transform → Merge Columns** (bisa kasih separator)

### Ganti Nilai
- **Transform → Replace Values** → cari & ganti nilai tertentu di kolom

### Trim, Clean, Case
- **Transform → Format**:
  - `Trim` → hapus spasi berlebih
  - `Clean` → hapus karakter non-printable
  - `UPPERCASE` / `lowercase` / `Capitalize Each Word`

---

## 4. Kolom Kustom (Custom Column)

Menu: **Add Column → Custom Column**

```m
// Contoh: hitung total dari 2 kolom
[Harga] * [Qty]

// Contoh: kategori berdasarkan kondisi
if [Nilai] >= 80 then "A" 
else if [Nilai] >= 60 then "B" 
else "C"

// Contoh: gabung teks
[Nama] & " - " & [Departemen]

// Contoh: ambil tahun dari kolom tanggal
Date.Year([TanggalTransaksi])
```

### Conditional Column (tanpa kode M, via UI)
**Add Column → Conditional Column** → buat aturan IF-THEN-ELSE lewat form, otomatis generate kode M.

---

## 5. Group By (Agregasi Data — mirip PivotTable)

Menu: **Transform → Group By** (atau **Home → Group By**)

```m
= Table.Group(SumberData, {"Kategori"}, {
    {"Total Penjualan", each List.Sum([Nominal]), type number},
    {"Jumlah Transaksi", each Table.RowCount(_), type number},
    {"Rata-rata", each List.Average([Nominal]), type number}
})
```

Lewat UI: pilih kolom group, lalu pilih agregasi (Sum, Average, Count, Max, Min, dll) — sama seperti `GROUP BY` di SQL.

---

## 6. Pivot & Unpivot

### Pivot Column (ubah data panjang → lebar)
**Transform → Pivot Column**
- Pilih kolom yang jadi header baru
- Pilih kolom values, dan cara agregasi (Sum, Count, dll)

### Unpivot Column (ubah data lebar → panjang, kebalikan Pivot)
Select kolom yang mau di-unpivot → **Transform → Unpivot Columns**
- **Unpivot Other Columns** → unpivot semua kecuali kolom terpilih (sangat berguna untuk data hasil export yang kolomnya per-bulan/per-kategori)

```m
= Table.UnpivotOtherColumns(SumberData, {"Nama Produk"}, "Bulan", "Nilai")
```

---

## 7. Merge Query (Setara VLOOKUP/JOIN)

Menu: **Home → Merge Queries**

```m
= Table.NestedJoin(TabelA, {"KodeProduk"}, TabelB, {"KodeProduk"}, "TabelB", JoinKind.LeftOuter)
```

### Jenis Join yang Tersedia
| Join Kind | Setara SQL | Penjelasan |
|---|---|---|
| Left Outer | LEFT JOIN | Semua baris TabelA + data cocok dari TabelB |
| Right Outer | RIGHT JOIN | Semua baris TabelB + data cocok dari TabelA |
| Full Outer | FULL JOIN | Semua baris dari kedua tabel |
| Inner | INNER JOIN | Hanya baris yang cocok di kedua tabel |
| Left Anti | — | Baris di TabelA yang **TIDAK** ada di TabelB |
| Right Anti | — | Baris di TabelB yang **TIDAK** ada di TabelA |

Setelah merge, klik ikon expand (↔) di kolom hasil merge untuk pilih kolom mana dari tabel kedua yang mau ditampilkan.

---

## 8. Append Query (Setara UNION — Gabung Baris)

Menu: **Home → Append Queries**
- **Append Queries** → gabung 2 tabel (hasil jadi query baru)
- **Append Queries as New** → gabung tanpa mengubah query asal

```m
= Table.Combine({TabelJanuari, TabelFebruari, TabelMaret})
```

Berguna untuk gabung data bulanan/cabang yang formatnya identik (lihat juga: **From Folder** di bagian 1 untuk otomatisasi penuh).

---

## 9. Parameter Query (Nilai Dinamis)

Menu: **Home → Manage Parameters → New Parameter**

Berguna untuk bikin query yang bisa diubah nilainya tanpa edit kode (misal path folder, tahun laporan, threshold filter).

```m
// Menggunakan parameter bernama "TahunLaporan" dalam filter
= Table.SelectRows(SumberData, each Date.Year([Tanggal]) = TahunLaporan)
```

---

## 10. Fungsi M Language yang Sering Dipakai

### Teks
```m
Text.Upper([Kolom])
Text.Lower([Kolom])
Text.Trim([Kolom])
Text.Clean([Kolom])
Text.Start([Kolom], 3)         // 3 karakter dari kiri
Text.End([Kolom], 3)           // 3 karakter dari kanan
Text.Middle([Kolom], 2, 4)     // mulai posisi 2, ambil 4 karakter
Text.Replace([Kolom], "lama", "baru")
Text.Combine({"A", "B", "C"}, "-")   // hasil: "A-B-C"
Text.Contains([Kolom], "cari")
Text.Length([Kolom])
```

### Angka
```m
Number.Round([Kolom], 2)
Number.Abs([Kolom])
Number.IsEven([Kolom])
Number.RoundUp([Kolom], 0)
Number.RoundDown([Kolom], 0)
```

### Tanggal
```m
Date.Year([Kolom])
Date.Month([Kolom])
Date.Day([Kolom])
Date.DayOfWeekName([Kolom])
Date.AddDays([Kolom], 30)
Date.From(DateTime.LocalNow())    // tanggal hari ini
Duration.Days([TanggalAkhir] - [TanggalMulai])   // selisih hari
```

### Logika & Kondisi
```m
if [Kolom] = null then "Kosong" else [Kolom]
if [Kolom] > 100 then "Tinggi" else if [Kolom] > 50 then "Sedang" else "Rendah"
```

### List (untuk agregasi manual)
```m
List.Sum({1, 2, 3})
List.Average(TabelData[Nominal])
List.Max(TabelData[Nominal])
List.Min(TabelData[Nominal])
List.Count(TabelData[Nominal])
```

---

## 11. Query Dependency & Best Practice

- **Reference query** (klik kanan query → Reference) → membuat query baru berdasarkan hasil query lain, tanpa duplikasi transformasi. Berguna untuk membuat beberapa laporan turunan dari 1 sumber bersih.
- **Disable Load** (klik kanan query → uncheck "Enable Load") → untuk query perantara yang tidak perlu tampil sebagai tabel di Excel (misal query sumber mentah sebelum digabung).
- **Rename Query & Steps** → beri nama deskriptif di panel Applied Steps (klik kanan step → Rename), memudahkan saat maintenance/debug.

---

## 12. Refresh Data

| Cara | Kapan Dipakai |
|---|---|
| **Data → Refresh All** | Update semua query manual |
| Klik kanan tabel hasil → **Refresh** | Update 1 tabel tertentu saja |
| **Query Properties → Refresh every X minutes** | Auto-refresh berkala (khusus koneksi eksternal) |
| **Query Properties → Refresh data when opening the file** | Auto-refresh saat file dibuka |

Akses Query Properties: **Data → Queries & Connections → klik kanan query → Properties**

---

## 13. Error Handling di Power Query

```m
// Cek dan ganti nilai jika error
= Table.ReplaceErrorValues(SumberData, {{"Kolom", 0}})

// Deteksi apakah baris punya error
try [Kolom] otherwise "Error ditemukan"

// Filter hanya baris yang ERROR (untuk audit)
= Table.SelectRowsWithErrors(SumberData)
```

Error biasanya muncul akibat: tipe data tidak sesuai (misal teks di-convert ke Number), pembagian dengan nol, atau nilai `null` yang tidak ditangani.

---

## 14. Perbandingan Power Query vs VBA vs Formula Excel Biasa

| Kriteria | Power Query | VBA Macro | Formula Excel |
|---|---|---|---|
| Cocok untuk | Transformasi & gabung data besar | Otomatisasi proses/UI/interaksi sistem lain | Kalkulasi cepat skala kecil |
| Kecepatan data besar | ✅ Sangat cepat | ⚠️ Bisa lambat kalau loop | ❌ Lambat & berat file kalau ribuan rumus |
| Refresh otomatis saat data sumber berubah | ✅ Ya (via Refresh) | ⚠️ Perlu trigger manual/macro | ⚠️ Otomatis tapi bisa bikin file berat |
| Butuh coding | ❌ Sebagian besar via UI (M code opsional) | ✅ Wajib | ❌ Tidak (kecuali rumus kompleks) |
| Bisa kirim email, buat PDF, dll | ❌ Tidak bisa | ✅ Bisa | ❌ Tidak bisa |

**Kombinasi terbaik:** pakai Power Query untuk bersihkan & gabung data mentah → hasilnya diproses lebih lanjut (kirim email, generate PDF, dll) pakai VBA.

---

## 15. Tips Praktis

- Selalu **ubah tipe data di step paling awal** (setelah import), supaya step berikutnya tidak error karena Power Query salah tebak tipe data.
- Gunakan **From Folder** kalau rutin menerima banyak file berformat sama (misal laporan bulanan tiap cabang) — cukup drop file baru ke folder, lalu Refresh, tanpa edit query.
- **Jangan hapus step di tengah** kalau tidak yakin — step-step berikutnya sering bergantung pada nama kolom/struktur dari step sebelumnya. Cek dulu di Applied Steps.
- Untuk data yang sangat besar, filter/hapus kolom yang tidak perlu **di awal proses**, bukan di akhir — supaya query berjalan lebih ringan.
- Beri nama query yang jelas (klik kanan di panel Queries → Rename), terutama kalau ada banyak query saling terhubung lewat Reference.
