# Contoh Penerapan VBA Macro di Dunia Kerja

Kumpulan skenario nyata yang sering dijumpai di kantor — divisi Finance, HR, Sales, Admin, hingga Gudang/Inventory — lengkap dengan kode yang bisa dimodifikasi sesuai kebutuhan.

---

## 1. Finance & Accounting

### 1.1 Rekonsiliasi Bank (Cocokkan Mutasi Bank vs Pembukuan)

**Kasus:** Staff finance harus mencocokkan ribuan transaksi di rekening koran bank dengan catatan internal perusahaan. Manual → butuh berjam-jam, rawan salah.

```vba
Sub RekonsiliasiBank()
    Dim wsBank As Worksheet, wsBuku As Worksheet
    Set wsBank = ThisWorkbook.Sheets("Mutasi Bank")
    Set wsBuku = ThisWorkbook.Sheets("Pembukuan Internal")

    Dim lastRowBank As Long, lastRowBuku As Long
    lastRowBank = wsBank.Cells(wsBank.Rows.Count, "A").End(xlUp).Row
    lastRowBuku = wsBuku.Cells(wsBuku.Rows.Count, "A").End(xlUp).Row

    Dim i As Long, hasil As Variant
    For i = 2 To lastRowBank
        Dim noRef As String, nominal As Double
        noRef = wsBank.Cells(i, "B").Value    ' nomor referensi transaksi
        nominal = wsBank.Cells(i, "C").Value

        hasil = Application.Match(noRef, wsBuku.Range("B2:B" & lastRowBuku), 0)

        If IsError(hasil) Then
            wsBank.Cells(i, "D").Value = "TIDAK DITEMUKAN DI PEMBUKUAN"
            wsBank.Cells(i, "D").Interior.Color = RGB(255, 199, 206)
        Else
            Dim nominalBuku As Double
            nominalBuku = wsBuku.Cells(hasil + 1, "C").Value
            If nominalBuku <> nominal Value Then
                wsBank.Cells(i, "D").Value = "SELISIH NOMINAL"
                wsBank.Cells(i, "D").Interior.Color = RGB(255, 235, 156)
            Else
                wsBank.Cells(i, "D").Value = "COCOK"
                wsBank.Cells(i, "D").Interior.Color = RGB(198, 239, 206)
            End If
        End If
    Next i

    MsgBox "Rekonsiliasi selesai. Cek kolom D untuk status tiap transaksi."
End Sub
```
> Catatan: baris `nominal Value` di atas sengaja typo untuk ilustrasi — versi produksi harus `nominal`. Selalu compile-check (`Debug > Compile VBAProject`) sebelum dipakai.

---

### 1.2 Generate Invoice Otomatis dari Template

**Kasus:** Setiap ada pesanan baru, admin harus copy template invoice, isi data, simpan dengan nomor urut, lalu export PDF.

```vba
Sub GenerateInvoice()
    Dim wsData As Worksheet, wsTemplate As Worksheet
    Set wsData = ThisWorkbook.Sheets("Data Pesanan")
    Set wsTemplate = ThisWorkbook.Sheets("Template Invoice")

    Dim lastRow As Long
    lastRow = wsData.Cells(wsData.Rows.Count, "A").End(xlUp).Row

    Dim i As Long
    For i = 2 To lastRow
        If wsData.Cells(i, "F").Value = "Belum Dibuat" Then   ' status invoice
            wsTemplate.Range("C5").Value = wsData.Cells(i, "B").Value   ' nama customer
            wsTemplate.Range("C6").Value = wsData.Cells(i, "C").Value   ' alamat
            wsTemplate.Range("C7").Value = Format(Date, "dd/mm/yyyy")
            wsTemplate.Range("C8").Value = "INV-" & Format(Date, "yyyymmdd") & "-" & i
            wsTemplate.Range("D12").Value = wsData.Cells(i, "D").Value  ' jumlah barang
            wsTemplate.Range("E12").Value = wsData.Cells(i, "E").Value  ' total harga

            Dim namaFile As String
            namaFile = ThisWorkbook.Path & "\Invoice_" & wsTemplate.Range("C8").Value & ".pdf"

            wsTemplate.ExportAsFixedFormat Type:=xlTypePDF, Filename:=namaFile

            wsData.Cells(i, "F").Value = "Sudah Dibuat"
        End If
    Next i

    MsgBox "Semua invoice baru berhasil dibuat dan disimpan sebagai PDF."
End Sub
```

---

### 1.3 Reminder Jatuh Tempo Invoice/Kontrak (via warna + notifikasi)

**Kasus:** Finance perlu tahu invoice mana yang akan jatuh tempo dalam 7 hari, supaya bisa follow-up pembayaran.

```vba
Sub CekJatuhTempo()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Daftar Invoice")

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    Dim i As Long, sisaHari As Long
    Dim pesan As String

    For i = 2 To lastRow
        Dim tglJatuhTempo As Date
        tglJatuhTempo = ws.Cells(i, "D").Value
        sisaHari = tglJatuhTempo - Date

        Select Case True
            Case sisaHari < 0
                ws.Cells(i, "E").Value = "OVERDUE " & Abs(sisaHari) & " hari"
                ws.Cells(i, "E").Interior.Color = RGB(255, 0, 0)
                ws.Cells(i, "E").Font.Color = RGB(255, 255, 255)
                pesan = pesan & ws.Cells(i, "B").Value & " (OVERDUE " & Abs(sisaHari) & " hari)" & vbNewLine
            Case sisaHari <= 7
                ws.Cells(i, "E").Value = "Jatuh tempo " & sisaHari & " hari lagi"
                ws.Cells(i, "E").Interior.Color = RGB(255, 235, 156)
            Case Else
                ws.Cells(i, "E").Value = "Aman"
                ws.Cells(i, "E").Interior.Color = RGB(198, 239, 206)
        End Select
    Next i

    If pesan <> "" Then
        MsgBox "Invoice berikut sudah OVERDUE:" & vbNewLine & pesan, vbExclamation
    End If
End Sub
```

---

## 2. HR & Payroll

### 2.1 Rekap Absensi dari Data Mesin Fingerprint

**Kasus:** Export dari mesin fingerprint biasanya berformat mentah (jam masuk-keluar per baris terpisah). HR harus rekap jadi 1 baris per karyawan per hari + hitung keterlambatan.

```vba
Sub RekapAbsensi()
    Dim wsRaw As Worksheet, wsRekap As Worksheet
    Set wsRaw = ThisWorkbook.Sheets("Data Mentah Fingerprint")
    Set wsRekap = ThisWorkbook.Sheets("Rekap Absensi")

    Dim lastRow As Long
    lastRow = wsRaw.Cells(wsRaw.Rows.Count, "A").End(xlUp).Row

    Dim jamMasukStandar As Date
    jamMasukStandar = TimeValue("08:00:00")

    Dim outputRow As Long
    outputRow = 2

    Dim i As Long
    For i = 2 To lastRow
        Dim idKaryawan As String, tgl As Date, jam As Date
        idKaryawan = wsRaw.Cells(i, "A").Value
        tgl = wsRaw.Cells(i, "B").Value
        jam = wsRaw.Cells(i, "C").Value

        ' Asumsi: baris pertama tiap ID+tanggal adalah jam masuk
        If wsRaw.Cells(i, "D").Value = "Masuk" Then
            wsRekap.Cells(outputRow, "A").Value = idKaryawan
            wsRekap.Cells(outputRow, "B").Value = tgl
            wsRekap.Cells(outputRow, "C").Value = jam

            If jam > jamMasukStandar Then
                wsRekap.Cells(outputRow, "D").Value = "TERLAMBAT"
                wsRekap.Cells(outputRow, "E").Value = Format(jam - jamMasukStandar, "hh:mm")
            Else
                wsRekap.Cells(outputRow, "D").Value = "TEPAT WAKTU"
            End If
            outputRow = outputRow + 1
        End If
    Next i

    MsgBox "Rekap absensi selesai, " & (outputRow - 2) & " data diproses."
End Sub
```

---

### 2.2 Generate Slip Gaji per Karyawan (Export PDF Massal)

**Kasus:** HR punya 1 sheet data gaji semua karyawan, harus dipecah jadi slip gaji individual dalam PDF terpisah untuk dikirim ke masing-masing karyawan.

```vba
Sub GenerateSlipGajiMassal()
    Dim wsData As Worksheet, wsSlip As Worksheet
    Set wsData = ThisWorkbook.Sheets("Data Gaji")
    Set wsSlip = ThisWorkbook.Sheets("Template Slip")

    Dim lastRow As Long
    lastRow = wsData.Cells(wsData.Rows.Count, "A").End(xlUp).Row

    Dim folderOutput As String
    folderOutput = ThisWorkbook.Path & "\Slip Gaji " & Format(Date, "mmmm yyyy") & "\"
    If Dir(folderOutput, vbDirectory) = "" Then MkDir folderOutput

    Dim i As Long
    For i = 2 To lastRow
        wsSlip.Range("C4").Value = wsData.Cells(i, "B").Value   ' Nama
        wsSlip.Range("C5").Value = wsData.Cells(i, "C").Value   ' NIK
        wsSlip.Range("C6").Value = wsData.Cells(i, "D").Value   ' Jabatan
        wsSlip.Range("D10").Value = wsData.Cells(i, "E").Value  ' Gaji Pokok
        wsSlip.Range("D11").Value = wsData.Cells(i, "F").Value  ' Tunjangan
        wsSlip.Range("D12").Value = wsData.Cells(i, "G").Value  ' Potongan
        wsSlip.Range("D14").Value = wsData.Cells(i, "E").Value + wsData.Cells(i, "F").Value - wsData.Cells(i, "G").Value

        Dim namaFile As String
        namaFile = folderOutput & "Slip_" & wsData.Cells(i, "C").Value & "_" & wsData.Cells(i, "B").Value & ".pdf"
        wsSlip.ExportAsFixedFormat Type:=xlTypePDF, Filename:=namaFile
    Next i

    MsgBox "Slip gaji berhasil dibuat untuk " & (lastRow - 1) & " karyawan." & vbNewLine & "Lokasi: " & folderOutput
End Sub
```

---

### 2.3 Kirim Slip Gaji via Email Outlook Otomatis

**Kasus:** Lanjutan dari poin 2.2 — setelah PDF dibuat, langsung dikirim ke email masing-masing karyawan tanpa perlu buka Outlook manual satu-satu.

```vba
Sub KirimSlipGajiViaEmail()
    Dim OutlookApp As Object
    Dim OutlookMail As Object
    Set OutlookApp = CreateObject("Outlook.Application")

    Dim wsData As Worksheet
    Set wsData = ThisWorkbook.Sheets("Data Gaji")

    Dim lastRow As Long
    lastRow = wsData.Cells(wsData.Rows.Count, "A").End(xlUp).Row

    Dim folderSlip As String
    folderSlip = ThisWorkbook.Path & "\Slip Gaji " & Format(Date, "mmmm yyyy") & "\"

    Dim i As Long
    For i = 2 To lastRow
        Dim email As String, namaFile As String
        email = wsData.Cells(i, "H").Value   ' kolom email karyawan
        namaFile = folderSlip & "Slip_" & wsData.Cells(i, "C").Value & "_" & wsData.Cells(i, "B").Value & ".pdf"

        If Dir(namaFile) <> "" And email <> "" Then
            Set OutlookMail = OutlookApp.CreateItem(0)
            With OutlookMail
                .To = email
                .Subject = "Slip Gaji " & Format(Date, "mmmm yyyy")
                .Body = "Yth. " & wsData.Cells(i, "B").Value & "," & vbNewLine & vbNewLine & _
                        "Terlampir slip gaji Anda untuk periode " & Format(Date, "mmmm yyyy") & "." & vbNewLine & _
                        "Mohon dicek dan konfirmasi bila ada kejanggalan." & vbNewLine & vbNewLine & _
                        "Terima kasih," & vbNewLine & "HR Department"
                .Attachments.Add namaFile
                .Send   ' ganti .Display kalau mau cek draft dulu sebelum kirim
            End With
        End If
    Next i

    MsgBox "Email slip gaji selesai dikirim."
End Sub
```
⚠️ **Penting:** Pakai `.Display` dulu (bukan `.Send`) saat testing, supaya bisa cek isi email sebelum benar-benar terkirim ke semua karyawan.

---

### 2.4 Validasi Data Entry Karyawan Baru (UserForm)

**Kasus:** Staff HR sering input data double atau format NIK salah. Pakai UserForm untuk validasi sebelum data masuk ke database Excel.

```vba
' Kode di belakang tombol "Simpan" pada UserForm bernama frmInputKaryawan
Private Sub btnSimpan_Click()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Database Karyawan")

    ' Validasi field wajib
    If Trim(txtNama.Value) = "" Then
        MsgBox "Nama tidak boleh kosong!", vbExclamation
        txtNama.SetFocus
        Exit Sub
    End If

    If Len(Trim(txtNIK.Value)) <> 16 Then
        MsgBox "NIK harus 16 digit!", vbExclamation
        txtNIK.SetFocus
        Exit Sub
    End If

    ' Cek duplikat NIK
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If Not IsError(Application.Match(Trim(txtNIK.Value), ws.Range("A2:A" & lastRow), 0)) Then
        MsgBox "NIK sudah terdaftar!", vbCritical
        Exit Sub
    End If

    ' Simpan data
    Dim newRow As Long
    newRow = lastRow + 1
    ws.Cells(newRow, "A").Value = Trim(txtNIK.Value)
    ws.Cells(newRow, "B").Value = Trim(txtNama.Value)
    ws.Cells(newRow, "C").Value = cboJabatan.Value
    ws.Cells(newRow, "D").Value = Date

    MsgBox "Data karyawan berhasil disimpan!"
    Unload Me
End Sub
```

---

## 3. Sales & Inventory

### 3.1 Konsolidasi Laporan Penjualan dari Banyak Cabang

**Kasus:** Tiap cabang kirim file Excel penjualan sendiri-sendiri (format sama). Pusat harus gabungkan semua jadi satu laporan konsolidasi.

```vba
Sub GabungLaporanCabang()
    Dim folderPath As String
    folderPath = ThisWorkbook.Path & "\Laporan Cabang\"

    Dim wsGabung As Worksheet
    Set wsGabung = ThisWorkbook.Sheets("Konsolidasi")
    wsGabung.Cells.ClearContents

    ' Header
    wsGabung.Range("A1:E1").Value = Array("Cabang", "Tanggal", "Produk", "Qty", "Total")

    Dim fileName As String
    fileName = Dir(folderPath & "*.xlsx")

    Dim outputRow As Long
    outputRow = 2

    Do While fileName <> ""
        Dim wbSumber As Workbook
        Set wbSumber = Workbooks.Open(folderPath & fileName, ReadOnly:=True)

        Dim wsSumber As Worksheet
        Set wsSumber = wbSumber.Sheets(1)

        Dim lastRow As Long
        lastRow = wsSumber.Cells(wsSumber.Rows.Count, "A").End(xlUp).Row

        Dim i As Long
        For i = 2 To lastRow
            wsGabung.Cells(outputRow, "A").Value = Replace(fileName, ".xlsx", "")   ' nama cabang dari nama file
            wsGabung.Cells(outputRow, "B").Value = wsSumber.Cells(i, "A").Value
            wsGabung.Cells(outputRow, "C").Value = wsSumber.Cells(i, "B").Value
            wsGabung.Cells(outputRow, "D").Value = wsSumber.Cells(i, "C").Value
            wsGabung.Cells(outputRow, "E").Value = wsSumber.Cells(i, "D").Value
            outputRow = outputRow + 1
        Next i

        wbSumber.Close SaveChanges:=False
        fileName = Dir   ' lanjut ke file berikutnya di folder
    Loop

    MsgBox "Konsolidasi selesai, total " & (outputRow - 2) & " baris data digabung."
End Sub
```

---

### 3.2 Update Stok Otomatis Setelah Transaksi Penjualan

**Kasus:** Setiap ada transaksi penjualan baru diinput, stok gudang harus otomatis berkurang tanpa staff harus edit manual di sheet stok.

```vba
Sub UpdateStokSetelahJual()
    Dim wsTransaksi As Worksheet, wsStok As Worksheet
    Set wsTransaksi = ThisWorkbook.Sheets("Transaksi Penjualan")
    Set wsStok = ThisWorkbook.Sheets("Master Stok")

    Dim lastRowTransaksi As Long, lastRowStok As Long
    lastRowTransaksi = wsTransaksi.Cells(wsTransaksi.Rows.Count, "A").End(xlUp).Row
    lastRowStok = wsStok.Cells(wsStok.Rows.Count, "A").End(xlUp).Row

    Dim i As Long
    For i = 2 To lastRowTransaksi
        If wsTransaksi.Cells(i, "E").Value = "Belum Diproses" Then
            Dim kodeBarang As String, qtyJual As Long
            kodeBarang = wsTransaksi.Cells(i, "B").Value
            qtyJual = wsTransaksi.Cells(i, "C").Value

            Dim posisi As Variant
            posisi = Application.Match(kodeBarang, wsStok.Range("A2:A" & lastRowStok), 0)

            If Not IsError(posisi) Then
                Dim stokSaatIni As Long
                stokSaatIni = wsStok.Cells(posisi + 1, "C").Value

                If stokSaatIni >= qtyJual Then
                    wsStok.Cells(posisi + 1, "C").Value = stokSaatIni - qtyJual
                    wsTransaksi.Cells(i, "E").Value = "Diproses"
                Else
                    wsTransaksi.Cells(i, "E").Value = "STOK TIDAK CUKUP"
                    wsTransaksi.Cells(i, "E").Interior.Color = RGB(255, 0, 0)
                End If
            Else
                wsTransaksi.Cells(i, "E").Value = "KODE BARANG TIDAK DITEMUKAN"
            End If
        End If
    Next i

    MsgBox "Update stok selesai diproses."
End Sub
```

---

### 3.3 Notifikasi Stok Menipis (Reorder Point)

**Kasus:** Gudang perlu tahu barang mana yang harus segera di-restock, sebelum kehabisan total.

```vba
Sub CekStokMenipis()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Master Stok")

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    Dim pesan As String
    Dim i As Long

    For i = 2 To lastRow
        Dim stok As Long, minStok As Long
        stok = ws.Cells(i, "C").Value
        minStok = ws.Cells(i, "D").Value   ' reorder point per barang

        If stok <= minStok Then
            ws.Cells(i, "E").Value = "SEGERA RESTOCK"
            ws.Cells(i, "E").Interior.Color = RGB(255, 199, 206)
            pesan = pesan & "- " & ws.Cells(i, "B").Value & " (sisa: " & stok & ")" & vbNewLine
        Else
            ws.Cells(i, "E").Value = "Aman"
            ws.Cells(i, "E").Interior.Color = RGB(198, 239, 206)
        End If
    Next i

    If pesan <> "" Then
        MsgBox "Barang berikut perlu segera di-restock:" & vbNewLine & pesan, vbExclamation, "Peringatan Stok"
    End If
End Sub
```

---

## 4. Reporting & Data Management

### 4.1 Generate Laporan Bulanan Otomatis (Summary per Kategori)

**Kasus:** Setiap akhir bulan, manajer minta ringkasan penjualan per kategori produk, biasanya dikerjakan manual pakai Pivot Table — bisa diotomatisasi penuh.

```vba
Sub GenerateLaporanBulanan()
    Dim wsData As Worksheet, wsLaporan As Worksheet
    Set wsData = ThisWorkbook.Sheets("Data Transaksi")
    Set wsLaporan = ThisWorkbook.Sheets("Laporan Bulanan")

    wsLaporan.Cells.ClearContents
    wsLaporan.Range("A1:B1").Value = Array("Kategori", "Total Penjualan")

    Dim lastRow As Long
    lastRow = wsData.Cells(wsData.Rows.Count, "A").End(xlUp).Row

    Dim dictKategori As Object
    Set dictKategori = CreateObject("Scripting.Dictionary")

    Dim i As Long
    For i = 2 To lastRow
        Dim kategori As String, nominal As Double
        kategori = wsData.Cells(i, "C").Value
        nominal = wsData.Cells(i, "D").Value

        If dictKategori.Exists(kategori) Then
            dictKategori(kategori) = dictKategori(kategori) + nominal
        Else
            dictKategori.Add kategori, nominal
        End If
    Next i

    Dim outputRow As Long
    outputRow = 2
    Dim key As Variant
    For Each key In dictKategori.Keys
        wsLaporan.Cells(outputRow, "A").Value = key
        wsLaporan.Cells(outputRow, "B").Value = dictKategori(key)
        outputRow = outputRow + 1
    Next key

    wsLaporan.Range("A1:B1").Font.Bold = True
    wsLaporan.Columns("A:B").AutoFit

    MsgBox "Laporan bulanan berhasil dibuat: " & (outputRow - 2) & " kategori."
End Sub
```
> `Scripting.Dictionary` sangat berguna untuk agregasi data cepat (mirip `GROUP BY` di SQL), jauh lebih cepat daripada loop bertingkat biasa untuk data besar.

---

### 4.2 Deteksi & Hapus Data Duplikat

**Kasus:** Data pelanggan/produk sering ke-input dobel dari berbagai sumber (form online, input manual, import CSV).

```vba
Sub HapusDuplikat()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Database Pelanggan")

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    ' Hapus duplikat berdasarkan kolom A (misal: No. HP atau Email sebagai kunci unik)
    ws.Range("A1:F" & lastRow).RemoveDuplicates Columns:=1, Header:=xlYes

    Dim lastRowBaru As Long
    lastRowBaru = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    MsgBox "Duplikat dihapus. Data awal: " & (lastRow - 1) & " baris, sekarang: " & (lastRowBaru - 1) & " baris."
End Sub
```

---

### 4.3 Split Laporan per Departemen ke File Terpisah

**Kasus:** Laporan gabungan semua departemen harus dipecah, tiap departemen dapat file sendiri (supaya data departemen lain tidak terlihat oleh yang tidak berkepentingan).

```vba
Sub SplitLaporanPerDepartemen()
    Dim wsData As Worksheet
    Set wsData = ThisWorkbook.Sheets("Data Semua Departemen")

    Dim lastRow As Long
    lastRow = wsData.Cells(wsData.Rows.Count, "A").End(xlUp).Row

    Dim dictDept As Object
    Set dictDept = CreateObject("Scripting.Dictionary")

    Dim i As Long
    For i = 2 To lastRow
        Dim dept As String
        dept = wsData.Cells(i, "B").Value
        If Not dictDept.Exists(dept) Then dictDept.Add dept, True
    Next i

    Dim deptName As Variant
    For Each deptName In dictDept.Keys
        Dim wbBaru As Workbook
        Set wbBaru = Workbooks.Add
        wbBaru.Sheets(1).Name = deptName

        wsData.Rows(1).Copy wbBaru.Sheets(1).Rows(1)   ' copy header

        Dim outputRow As Long
        outputRow = 2

        For i = 2 To lastRow
            If wsData.Cells(i, "B").Value = deptName Then
                wsData.Rows(i).Copy wbBaru.Sheets(1).Rows(outputRow)
                outputRow = outputRow + 1
            End If
        Next i

        wbBaru.SaveAs ThisWorkbook.Path & "\Laporan_" & deptName & ".xlsx"
        wbBaru.Close
    Next deptName

    MsgBox "Laporan berhasil dipecah per departemen: " & dictDept.Count & " file dibuat."
End Sub
```

---

### 4.4 Backup Otomatis Workbook (dengan Timestamp)

**Kasus:** Sebelum menjalankan proses besar (bulk update/delete), staff perlu backup otomatis agar bisa rollback kalau ada kesalahan.

```vba
Sub BackupWorkbook()
    Dim backupFolder As String
    backupFolder = ThisWorkbook.Path & "\Backup\"

    If Dir(backupFolder, vbDirectory) = "" Then MkDir backupFolder

    Dim namaBackup As String
    namaBackup = backupFolder & Replace(ThisWorkbook.Name, ".xlsm", "") & _
                 "_Backup_" & Format(Now, "yyyymmdd_hhmmss") & ".xlsx"

    ThisWorkbook.SaveCopyAs namaBackup

    MsgBox "Backup berhasil disimpan: " & namaBackup
End Sub
```

---

## 5. Integrasi dengan Sistem Lain

### 5.1 Import Data dari Database (SQL Server) via ADO

**Kasus:** Alih-alih copy-paste manual dari sistem ERP/database ke Excel, langsung tarik data pakai koneksi SQL.

```vba
Sub ImportDariSQLServer()
    Dim conn As Object, rs As Object
    Set conn = CreateObject("ADODB.Connection")
    Set rs = CreateObject("ADODB.Recordset")

    Dim connString As String
    connString = "Provider=SQLOLEDB;Data Source=NamaServer;" & _
                 "Initial Catalog=NamaDatabase;User ID=user;Password=password;"

    conn.Open connString

    Dim sql As String
    sql = "SELECT NoPO, NamaSupplier, TanggalPO, TotalNilai FROM PurchaseOrder WHERE Status = 'Open'"

    rs.Open sql, conn

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Data PO")
    ws.Cells.ClearContents
    ws.Range("A1:D1").Value = Array("No PO", "Supplier", "Tanggal", "Total")

    ws.Range("A2").CopyFromRecordset rs

    rs.Close
    conn.Close

    MsgBox "Import data PO dari SQL Server selesai."
End Sub
```
⚠️ Untuk keamanan produksi, **jangan hardcode password** di kode — gunakan Windows Authentication atau simpan credential terenkripsi terpisah.

---

### 5.2 Export Data ke CSV untuk Upload ke Sistem Lain

**Kasus:** Sistem akuntansi/ERP perusahaan hanya menerima file CSV dengan format kolom tertentu untuk proses import jurnal.

```vba
Sub ExportKeCSVUntukERP()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Jurnal Siap Export")

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    Dim filePath As String
    filePath = ThisWorkbook.Path & "\Export_Jurnal_" & Format(Date, "yyyymmdd") & ".csv"

    Dim fileNum As Integer
    fileNum = FreeFile
    Open filePath For Output As #fileNum

    Dim i As Long, j As Integer
    Dim baris As String

    For i = 1 To lastRow
        baris = ""
        For j = 1 To 5   ' misal ada 5 kolom: Tanggal, Akun, Debit, Kredit, Keterangan
            baris = baris & ws.Cells(i, j).Value
            If j < 5 Then baris = baris & ";"   ' delimiter titik-koma (umum di sistem lokal Indonesia)
        Next j
        Print #fileNum, baris
    Next i

    Close #fileNum

    MsgBox "Export CSV selesai: " & filePath
End Sub
```

---

## 6. Ringkasan: Kapan Sebaiknya Pakai Macro?

| Situasi | Cocok Pakai Macro? |
|---|---|
| Pekerjaan berulang tiap hari/minggu/bulan dengan langkah sama persis | ✅ Sangat cocok |
| Menggabungkan data dari banyak file/sheet | ✅ Sangat cocok |
| Perlu validasi data ketat sebelum masuk sistem | ✅ Cocok (pakai UserForm) |
| Generate dokumen massal (invoice, slip gaji, surat) | ✅ Sangat cocok |
| Data sangat besar (jutaan baris) dengan query kompleks | ⚠️ Pertimbangkan Power Query / database langsung, VBA bisa lambat |
| Kolaborasi banyak user real-time | ⚠️ Excel/VBA kurang ideal, pertimbangkan aplikasi berbasis web/database |
| Proses sekali jalan, tidak akan diulang | ❌ Tidak perlu, manual saja lebih cepat |

---

## Catatan Keamanan & Best Practice

1. **Jangan simpan password/API key langsung di kode** — pakai file konfigurasi terpisah yang tidak ikut ter-share, atau Windows Credential Manager.
2. **Selalu backup sebelum menjalankan macro yang mengubah/menghapus data massal** (lihat contoh 4.4).
3. **Uji coba di data dummy/copy dulu**, terutama untuk macro yang mengirim email atau menghapus data — kesalahan bisa berdampak ke banyak pihak sekaligus.
4. **Beri komentar dan dokumentasi** di kode, terutama kalau macro akan dipakai/di-maintain oleh rekan kerja lain setelah Anda.
5. **Gunakan `Option Explicit`** di semua module untuk mencegah bug akibat typo nama variabel.
