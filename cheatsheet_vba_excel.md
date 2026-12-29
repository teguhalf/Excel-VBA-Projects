# Cheatsheet VBA Macro Excel

## 1. Struktur Dasar

```vba
Sub NamaMacro()
    ' Kode di sini
End Sub

Function NamaFungsi(param As Tipe) As TipeReturn
    NamaFungsi = hasil
End Function
```

- `Sub` → prosedur, tidak mengembalikan nilai.
- `Function` → mengembalikan nilai, bisa dipakai di sel seperti fungsi Excel biasa.

---

## 2. Deklarasi Variabel

```vba
Dim x As Integer        ' -32768 s.d 32767
Dim y As Long           ' angka besar, aman untuk baris/loop
Dim z As Double         ' desimal presisi tinggi
Dim s As String         ' teks
Dim b As Boolean        ' True / False
Dim d As Date           ' tanggal/waktu
Dim v As Variant        ' tipe apa saja (fleksibel, tapi lebih lambat)
Dim ws As Worksheet
Dim wb As Workbook
Dim rng As Range
Dim arr As Variant      ' untuk array
```

Konstanta:
```vba
Const PAJAK As Double = 0.1
```

Opsi wajib di baris paling atas modul (mencegah typo variabel):
```vba
Option Explicit
```

---

## 3. Referensi Sheet & Workbook

```vba
Set ws = ThisWorkbook.Sheets("NamaSheet")     ' sheet di workbook aktif
Set ws = ThisWorkbook.Sheets(1)               ' berdasarkan index
Set wb = Workbooks("Nama.xlsx")               ' workbook lain yang terbuka
Set wb = Workbooks.Open("C:\path\file.xlsx")  ' buka workbook baru
ActiveSheet.Name = "SheetBaru"
Sheets.Add.Name = "SheetBaru"
```

---

## 4. Mengakses Sel & Range

```vba
ws.Range("A1").Value = 100
ws.Cells(1, 1).Value = 100          ' sama dengan Range("A1")
ws.Range("A1:B10").Value = 0
ws.Cells(i, "B").Value              ' baris i, kolom B (bisa pakai huruf/angka)
ws.Cells(i, 2).Value                ' baris i, kolom ke-2

' Baris/kolom terakhir yang terisi
lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

' Range dinamis
Set rng = ws.Range("A2:A" & lastRow)

' Offset (geser sel)
ws.Range("A1").Offset(1, 0).Value   ' 1 baris ke bawah dari A1
ws.Range("A1").Offset(0, 1).Value   ' 1 kolom ke kanan dari A1

' Resize (ubah ukuran range)
ws.Range("A1").Resize(5, 2)         ' A1:B5
```

---

## 5. Perulangan (Loop)

```vba
' For...Next
For i = 1 To 10
    ' kode
Next i

For i = 10 To 1 Step -1   ' mundur
Next i

' For Each (untuk koleksi/array)
Dim cell As Range
For Each cell In ws.Range("A1:A10")
    Debug.Print cell.Value
Next cell

' Do While
Do While kondisi
    ' kode
Loop

' Do Until
Do Until kondisi
    ' kode
Loop
```

---

## 6. Percabangan (Kondisi)

```vba
If kondisi Then
    ' kode
ElseIf kondisi2 Then
    ' kode
Else
    ' kode
End If

' Satu baris
If x > 0 Then y = 1 Else y = -1

' Select Case (mirip switch)
Select Case nilai
    Case 1
        ' kode
    Case 2, 3
        ' kode untuk 2 atau 3
    Case 4 To 10
        ' kode untuk rentang 4-10
    Case Else
        ' default
End Select
```

---

## 7. Fungsi Excel di VBA (WorksheetFunction)

```vba
Application.WorksheetFunction.Sum(rng)
Application.WorksheetFunction.Average(rng)
Application.WorksheetFunction.Max(rng)
Application.WorksheetFunction.Min(rng)
Application.WorksheetFunction.CountA(rng)
Application.WorksheetFunction.VLookup(cari, tabel, kolom, False)
Application.WorksheetFunction.Match(cari, rng, 0)
Application.WorksheetFunction.Index(rng, baris, kolom)

' Alternatif Match yang tidak crash saat #N/A (pakai Application langsung, bukan WorksheetFunction)
Dim hasil As Variant
hasil = Application.Match(cari, rng, 0)
If IsError(hasil) Then
    ' tidak ditemukan
End If
```

⚠️ **Perbedaan penting:**
- `Application.WorksheetFunction.Fungsi(...)` → jika gagal (misal #N/A), akan memicu **runtime error** dan macro berhenti.
- `Application.Fungsi(...)` (tanpa `WorksheetFunction`) → jika gagal, mengembalikan **nilai Error** yang bisa dicek pakai `IsError()`, macro tidak crash.

---

## 8. Fungsi String

```vba
Left(s, 3)              ' 3 karakter dari kiri
Right(s, 3)              ' 3 karakter dari kanan
Mid(s, 2, 4)             ' mulai posisi 2, ambil 4 karakter
Len(s)                   ' panjang string
Trim(s)                  ' hapus spasi di awal/akhir
UCase(s)                 ' jadi huruf besar
LCase(s)                 ' jadi huruf kecil
Replace(s, "a", "b")     ' ganti teks
InStr(s, "cari")         ' posisi teks ditemukan (0 jika tidak ada)
Split(s, ",")            ' pecah string jadi array
Join(arr, ",")           ' gabung array jadi string
Format(123.456, "0.00")  ' format angka
Format(Date, "dd/mm/yyyy") ' format tanggal
CStr(123)                ' ubah ke string
CInt("123")              ' ubah ke integer
CDbl("123.45")           ' ubah ke double
IsNumeric(s)             ' cek apakah teks berupa angka
```

---

## 9. Array

```vba
Dim arr(1 To 5) As Integer          ' array statis 5 elemen
Dim arr2() As Integer               ' array dinamis
ReDim arr2(1 To 10)
ReDim Preserve arr2(1 To 20)        ' resize tanpa hapus data lama

Dim arr3 As Variant
arr3 = Array("A", "B", "C")         ' array langsung dari nilai

For Each item In arr3
    Debug.Print item
Next item

UBound(arr3)     ' index tertinggi
LBound(arr3)     ' index terendah
```

---

## 10. Error Handling

```vba
On Error Resume Next      ' abaikan error, lanjut baris berikutnya
On Error GoTo 0            ' matikan penanganan error (kembali normal)

On Error GoTo ErrHandler
    ' kode yang mungkin error
    Exit Sub
ErrHandler:
    MsgBox "Error: " & Err.Description
End Sub
```

---

## 11. Interaksi dengan User

```vba
MsgBox "Pesan"
MsgBox "Yakin?", vbYesNo + vbQuestion, "Judul"

Dim jawaban As VbMsgBoxResult
jawaban = MsgBox("Lanjutkan?", vbYesNo)
If jawaban = vbYes Then
    ' lanjut
End If

Dim input As String
input = InputBox("Masukkan nama:", "Judul")
```

---

## 12. Format & Tampilan Sel

```vba
ws.Range("A1").Font.Bold = True
ws.Range("A1").Font.Color = RGB(255, 0, 0)
ws.Range("A1").Interior.Color = RGB(255, 255, 0)   ' warna background
ws.Range("A1").NumberFormat = "#,##0.00"
ws.Range("A1").HorizontalAlignment = xlCenter
ws.Columns("A:C").AutoFit
ws.Range("A1:B10").Borders.LineStyle = xlContinuous
```

---

## 13. Copy, Paste, Delete

```vba
ws.Range("A1:A10").Copy ws.Range("B1")
ws.Range("A1:A10").Copy
ws.Range("B1").PasteSpecial xlPasteValues   ' paste hanya nilai (tanpa rumus/format)
ws.Range("A1:A10").ClearContents            ' hapus isi, format tetap
ws.Range("A1:A10").Clear                    ' hapus isi + format
ws.Rows(5).Delete                           ' hapus baris 5
ws.Columns("C").Delete                      ' hapus kolom C
ws.Rows(5).Insert                           ' sisipkan baris baru di posisi 5
```

---

## 14. Filter, Sort, PivotTable Dasar

```vba
' Sort
ws.Range("A1:D100").Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Header:=xlYes

' AutoFilter
ws.Range("A1:D100").AutoFilter Field:=2, Criteria1:=">100"
ws.AutoFilterMode = False   ' matikan filter
```

---

## 15. Event Otomatis (Worksheet/Workbook)

Ditulis di module sheet (bukan module biasa):

```vba
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address = "$A$1" Then
        MsgBox "A1 berubah!"
    End If
End Sub

Private Sub Workbook_Open()
    MsgBox "Workbook dibuka!"
End Sub
```

---

## 16. Optimasi Performa

```vba
Application.ScreenUpdating = False   ' matikan render layar saat proses
Application.Calculation = xlCalculationManual  ' matikan auto-calculate
Application.EnableEvents = False     ' matikan trigger event lain

' ... kode proses ...

Application.ScreenUpdating = True
Application.Calculation = xlCalculationAutomatic
Application.EnableEvents = True
```

Gunakan ini terutama saat loop besar (ribuan baris), supaya macro jauh lebih cepat.

---

## 17. Kesalahan Umum & Penyebabnya

| Error | Penyebab Umum |
|---|---|
| Run-time error 1004 | Range/Sheet tidak ditemukan, atau VLOOKUP `#N/A` |
| Run-time error 9 | Subscript out of range — nama sheet/workbook salah ketik |
| Run-time error 13 | Type mismatch — mencoba isi teks ke variabel angka |
| Compile error: Variable not defined | Lupa `Dim`, biasanya muncul jika pakai `Option Explicit` |
| Next tanpa For / End If tanpa If | Struktur blok kode tidak lengkap/tidak seimbang |

---

## 18. Tips Praktis

- Selalu pakai `Option Explicit` di awal module agar typo variabel langsung ketahuan.
- Gunakan `Long` bukan `Integer` untuk baris (`Integer` bisa overflow di data besar).
- Hindari `Select`/`Activate` — langsung referensikan objek (`ws.Range(...)`), lebih cepat dan stabil.
- Gunakan `Trim()` saat membandingkan teks dari input/tabel, untuk menghindari masalah spasi tersembunyi.
- Gunakan `Application.Match` + `IsError` sebagai pengganti VLOOKUP biasa agar macro tidak crash saat data tidak ditemukan.
- Tekan `Ctrl + Break` untuk menghentikan macro yang berjalan terlalu lama/infinite loop.
- Buka VBE dengan `Alt + F11`, jalankan macro dengan `F5`, step-by-step debug dengan `F8`.
