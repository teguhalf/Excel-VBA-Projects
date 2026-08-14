# Contoh Praktis — Cheatsheet VBA Excel

Setiap bagian berikut berisi contoh kode nyata yang bisa langsung dicoba di VBE (`Alt+F11`).

---

## 1. Struktur Dasar

```vba
Sub SapaUser()
    MsgBox "Halo, ini contoh Sub!"
End Sub

Function Kuadrat(angka As Double) As Double
    Kuadrat = angka * angka
End Function

Sub TesFungsi()
    MsgBox Kuadrat(5)   ' hasil: 25
End Sub
```

---

## 2. Deklarasi Variabel

```vba
Option Explicit

Sub ContohVariabel()
    Dim nama As String
    Dim umur As Integer
    Dim gaji As Double
    Dim aktif As Boolean
    Dim tglLahir As Date
    Const PAJAK As Double = 0.1

    nama = "Alfonso"
    umur = 23
    gaji = 5000000
    aktif = True
    tglLahir = #1/1/2003#

    MsgBox nama & " berumur " & umur & " tahun, gaji setelah pajak: " & gaji * (1 - PAJAK)
End Sub
```

---

## 3. Referensi Sheet & Workbook

```vba
Sub ContohSheet()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Sheet1")
    ws.Range("A1").Value = "Data dari Sheet1"

    ' Tambah sheet baru
    Sheets.Add.Name = "SheetBaru"
    ThisWorkbook.Sheets("SheetBaru").Range("A1").Value = "Sheet baru dibuat"
End Sub
```

---

## 4. Mengakses Sel & Range

```vba
Sub ContohRange()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Sheet1")

    ws.Range("A1").Value = "Halo"
    ws.Cells(2, 1).Value = "Baris 2"          ' sama dengan Range("A2")

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    MsgBox "Baris terakhir terisi: " & lastRow

    ' Offset & Resize
    ws.Range("A1").Offset(1, 1).Value = "Geser 1 baris, 1 kolom"   ' isi ke B2
    ws.Range("A1").Resize(3, 2).Value = 0                          ' isi A1:B3 dengan 0
End Sub
```

---

## 5. Perulangan (Loop)

```vba
Sub ContohLoop()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Sheet1")
    Dim i As Long

    ' For...Next
    For i = 1 To 5
        ws.Cells(i, "A").Value = "Baris " & i
    Next i

    ' For Each
    Dim cell As Range
    For Each cell In ws.Range("A1:A5")
        cell.Font.Bold = True
    Next cell

    ' Do While
    i = 1
    Do While i <= 3
        ws.Cells(i, "B").Value = "DoWhile " & i
        i = i + 1
    Loop
End Sub
```

---

## 6. Percabangan (Kondisi)

```vba
Sub ContohKondisi()
    Dim nilai As Integer
    nilai = 75

    If nilai >= 80 Then
        MsgBox "A"
    ElseIf nilai >= 60 Then
        MsgBox "B"
    Else
        MsgBox "C"
    End If

    ' Select Case
    Dim hari As Integer
    hari = 3
    Select Case hari
        Case 1
            MsgBox "Senin"
        Case 2, 3
            MsgBox "Selasa atau Rabu"
        Case 4 To 6
            MsgBox "Kamis sampai Sabtu"
        Case Else
            MsgBox "Minggu"
    End Select
End Sub
```

---

## 7. Fungsi Excel di VBA (WorksheetFunction)

```vba
Sub ContohWorksheetFunction()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Sheet1")
    Dim rng As Range
    Set rng = ws.Range("A1:A5")

    MsgBox "Jumlah: " & Application.WorksheetFunction.Sum(rng)
    MsgBox "Rata-rata: " & Application.WorksheetFunction.Average(rng)

    ' VLOOKUP aman dengan Match + IsError
    Dim hasil As Variant
    hasil = Application.Match("X", ws.Range("A1:A5"), 0)
    If IsError(hasil) Then
        MsgBox "Data tidak ditemukan"
    Else
        MsgBox "Ditemukan di baris ke-" & hasil
    End If
End Sub
```

---

## 8. Fungsi String

```vba
Sub ContohString()
    Dim s As String
    s = "  Belajar VBA Excel  "

    MsgBox Trim(s)                  ' "Belajar VBA Excel"
    MsgBox Left(s, 5)               ' "  Bel"
    MsgBox Right(s, 5)              ' "cel  "
    MsgBox UCase(s)                 ' huruf besar semua
    MsgBox Replace(s, "VBA", "Macro")
    MsgBox InStr(s, "Excel")        ' posisi kata "Excel"

    Dim arr As Variant
    arr = Split("A,B,C", ",")
    MsgBox arr(0) & " - " & arr(1) & " - " & arr(2)   ' "A - B - C"
End Sub
```

---

## 9. Array

```vba
Sub ContohArray()
    Dim buah(1 To 3) As String
    buah(1) = "Apel"
    buah(2) = "Jeruk"
    buah(3) = "Mangga"

    Dim i As Integer
    For i = LBound(buah) To UBound(buah)
        MsgBox buah(i)
    Next i

    ' Array langsung
    Dim warna As Variant
    warna = Array("Merah", "Hijau", "Biru")
    For Each w In warna
        Debug.Print w
    Next w
End Sub
```

---

## 10. Error Handling

```vba
Sub ContohErrorHandling()
    On Error GoTo ErrHandler

    Dim hasil As Double
    hasil = 10 / 0   ' akan memicu error

    Exit Sub
ErrHandler:
    MsgBox "Terjadi error: " & Err.Description
End Sub
```

---

## 11. Interaksi dengan User

```vba
Sub ContohInteraksi()
    Dim jawaban As VbMsgBoxResult
    jawaban = MsgBox("Lanjutkan proses?", vbYesNo + vbQuestion, "Konfirmasi")

    If jawaban = vbYes Then
        Dim namaUser As String
        namaUser = InputBox("Masukkan nama Anda:", "Input Nama")
        MsgBox "Halo, " & namaUser & "!"
    Else
        MsgBox "Proses dibatalkan."
    End If
End Sub
```

---

## 12. Format & Tampilan Sel

```vba
Sub ContohFormat()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Sheet1")

    With ws.Range("A1")
        .Value = 1500000
        .Font.Bold = True
        .Font.Color = RGB(255, 0, 0)
        .Interior.Color = RGB(255, 255, 0)
        .NumberFormat = "#,##0.00"
        .HorizontalAlignment = xlCenter
    End With

    ws.Columns("A").AutoFit
    ws.Range("A1:C1").Borders.LineStyle = xlContinuous
End Sub
```

---

## 13. Copy, Paste, Delete

```vba
Sub ContohCopyPaste()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Sheet1")

    ws.Range("A1:A3").Value = 100
    ws.Range("A1:A3").Copy
    ws.Range("B1").PasteSpecial xlPasteValues

    ws.Range("C1:C3").ClearContents   ' hapus isi saja
    ws.Rows(10).Insert                ' sisipkan baris kosong di baris 10
End Sub
```

---

## 14. Filter, Sort

```vba
Sub ContohSortFilter()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Sheet1")

    ' Sort data A1:B10 berdasarkan kolom A, menaik
    ws.Range("A1:B10").Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Header:=xlYes

    ' Filter kolom B, tampilkan hanya nilai > 100
    ws.Range("A1:B10").AutoFilter Field:=2, Criteria1:=">100"
End Sub
```

---

## 15. Event Otomatis (Worksheet/Workbook)

> Catatan: kode ini ditulis di **module sheet** (klik dua kali nama sheet di Project Explorer), bukan di module biasa.

```vba
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address = "$A$1" Then
        MsgBox "Sel A1 baru saja diubah menjadi: " & Target.Value
    End If
End Sub
```

```vba
' Ditulis di "ThisWorkbook"
Private Sub Workbook_Open()
    MsgBox "Selamat datang! Workbook berhasil dibuka."
End Sub
```

---

## 16. Optimasi Performa

```vba
Sub ContohOptimasi()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False

    Dim i As Long
    For i = 1 To 5000
        ThisWorkbook.Sheets("Sheet1").Cells(i, 1).Value = i
    Next i

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True

    MsgBox "Selesai mengisi 5000 baris dengan cepat!"
End Sub
```

---

## 17. Kesalahan Umum (Simulasi)

```vba
Sub ContohError1004()
    ' Akan memicu Run-time error 1004 jika sheet tidak ada
    On Error Resume Next
    ThisWorkbook.Sheets("SheetTidakAda").Range("A1").Value = "Tes"
    If Err.Number <> 0 Then
        MsgBox "Error 1004 terjadi: " & Err.Description
    End If
    On Error GoTo 0
End Sub

Sub ContohError13()
    Dim angka As Integer
    On Error Resume Next
    angka = "Teks"   ' Type mismatch
    If Err.Number <> 0 Then
        MsgBox "Error 13 terjadi: " & Err.Description
    End If
    On Error GoTo 0
End Sub
```

---

## 18. Tips Praktis — Contoh Gabungan

```vba
Option Explicit

Sub ContohLengkapTips()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Sheet1")

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    Dim i As Long
    For i = 1 To lastRow
        Dim kode As String
        kode = Trim(ws.Cells(i, "A").Value)   ' hindari masalah spasi

        Dim posisi As Variant
        posisi = Application.Match(kode, ws.Range("D1:D10"), 0)

        If IsError(posisi) Then
            ws.Cells(i, "B").Value = "Tidak ditemukan"
        Else
            ws.Cells(i, "B").Value = "Ditemukan di baris " & posisi
        End If
    Next i
End Sub
```
