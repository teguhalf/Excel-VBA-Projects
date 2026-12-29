Attribute VB_Name = "Module2"
Option Explicit

Public Sub Hitung_Payroll_Ke_Rekap()
    Dim wb As Workbook
    Dim wsParam As Worksheet, wsEmp As Worksheet, wsAtt As Worksheet, wsRek As Worksheet
    Dim dictAtt As Object
    Dim lastRowEmp As Long, lastRowAtt As Long, lastRowRek As Long
    Dim i As Long, outRow As Long
    
    Dim tunjMakan As Double, tunjTransport As Double, tarifLembur As Double
    Dim dendaTerlambat As Double, potAlpha As Double
    Dim rateJHT As Double, rateJP As Double, ratePPh21 As Double
    Dim rateKPIHigh As Double, rateKPIMid As Double
    Dim capJP As Double
    
    Dim empID As String, nama As String, divisi As String, statusKerja As String
    Dim gapok As Double, tunjJabatan As Double
    Dim arrAtt As Variant
    Dim hadir As Double, alpha As Double, terlambat As Double
    Dim jamLembur As Double, skorKPI As Double, kasbon As Double
    
    Dim tunjMakanTrans As Double, uangLembur As Double, insentifKPI As Double
    Dim bruto As Double, bpjsTK As Double, pph21 As Double
    Dim potTerlambat As Double, potAlphaVal As Double
    Dim totalPot As Double, thp As Double
    Dim tidakKetemu As Long
    
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Set wb = ThisWorkbook
    Set wsParam = GetSheetSafe(wb, "Panduan_&_Parameter")
    Set wsEmp = GetSheetSafe(wb, "Master_Karyawan")
    Set wsAtt = GetSheetSafe(wb, "Data_Presensi_Lembur")
    Set wsRek = GetSheetSafe(wb, "Rekap_Gaji_Bersih")
    
    If wsParam Is Nothing Or wsEmp Is Nothing Or wsAtt Is Nothing Or wsRek Is Nothing Then
        MsgBox "Salah satu sheet tidak ditemukan. Pastikan semua nama sheet sesuai template.", vbCritical, "Sheet Tidak Lengkap"
        GoTo CleanExit
    End If
    
    ' Parameter
    tunjMakan = CDbl(wsParam.Cells(6, 2).Value)
    tunjTransport = CDbl(wsParam.Cells(7, 2).Value)
    tarifLembur = CDbl(wsParam.Cells(8, 2).Value)
    dendaTerlambat = CDbl(wsParam.Cells(9, 2).Value)
    potAlpha = CDbl(wsParam.Cells(10, 2).Value)
    rateJHT = CDbl(wsParam.Cells(11, 2).Value)
    rateJP = CDbl(wsParam.Cells(12, 2).Value)
    ratePPh21 = CDbl(wsParam.Cells(13, 2).Value)
    rateKPIHigh = CDbl(wsParam.Cells(14, 2).Value)
    rateKPIMid = CDbl(wsParam.Cells(15, 2).Value)
    capJP = 10547400
    
    ' Mapping Data_Presensi_Lembur
    Set dictAtt = CreateObject("Scripting.Dictionary")
    dictAtt.CompareMode = vbTextCompare
    lastRowAtt = wsAtt.Cells(wsAtt.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRowAtt
        empID = UCase(Application.WorksheetFunction.Trim(CStr(wsAtt.Cells(i, 1).Value)))
        If empID <> "" And Not dictAtt.Exists(empID) Then
            dictAtt.Add empID, Array( _
                ToDouble(wsAtt.Cells(i, 3).Value), _
                ToDouble(wsAtt.Cells(i, 5).Value), _
                ToDouble(wsAtt.Cells(i, 6).Value), _
                ToDouble(wsAtt.Cells(i, 7).Value), _
                ToDouble(wsAtt.Cells(i, 8).Value), _
                ToDouble(wsAtt.Cells(i, 9).Value) _
            )
        End If
    Next i
    
    lastRowRek = wsRek.Cells(wsRek.Rows.Count, "A").End(xlUp).Row
    If lastRowRek >= 2 Then
        wsRek.Range("A2:R" & lastRowRek).ClearContents
    End If
    
    ' Hitung Payroll
    lastRowEmp = wsEmp.Cells(wsEmp.Rows.Count, "A").End(xlUp).Row
    outRow = 2
    tidakKetemu = 0
    
    For i = 2 To lastRowEmp
        empID = UCase(Application.WorksheetFunction.Trim(CStr(wsEmp.Cells(i, 1).Value)))
        If empID = "" Then GoTo NextEmp
        
        nama = CStr(wsEmp.Cells(i, 2).Value)
        divisi = CStr(wsEmp.Cells(i, 3).Value)
        statusKerja = CStr(wsEmp.Cells(i, 5).Value)
        gapok = ToDouble(wsEmp.Cells(i, 10).Value)
        tunjJabatan = ToDouble(wsEmp.Cells(i, 11).Value)
        
        If dictAtt.Exists(empID) Then
            arrAtt = dictAtt(empID)
            hadir = arrAtt(0)
            alpha = arrAtt(1)
            terlambat = arrAtt(2)
            jamLembur = arrAtt(3)
            skorKPI = arrAtt(4)
            kasbon = arrAtt(5)
        Else
            hadir = 0: alpha = 0: terlambat = 0: jamLembur = 0: skorKPI = 0: kasbon = 0
            tidakKetemu = tidakKetemu + 1
        End If
        
        tunjMakanTrans = hadir * (tunjMakan + tunjTransport)
        uangLembur = jamLembur * tarifLembur
        
        If skorKPI >= 90 Then
            insentifKPI = gapok * rateKPIHigh
        ElseIf skorKPI >= 75 Then
            insentifKPI = gapok * rateKPIMid
        Else
            insentifKPI = 0
        End If
        
        bruto = gapok + tunjJabatan + tunjMakanTrans + uangLembur + insentifKPI
        bpjsTK = ((gapok + tunjJabatan) * rateJHT) + (Application.WorksheetFunction.Min(gapok + tunjJabatan, capJP) * rateJP)
        
        If bruto > 5400000 Then
            pph21 = (bruto - 5400000) * ratePPh21
        Else
            pph21 = 0
        End If
        
        potTerlambat = terlambat * dendaTerlambat
        potAlphaVal = alpha * potAlpha
        totalPot = bpjsTK + pph21 + potTerlambat + potAlphaVal + kasbon
        thp = bruto - totalPot
        
        wsRek.Cells(outRow, 1).Value = empID
        wsRek.Cells(outRow, 2).Value = nama
        wsRek.Cells(outRow, 3).Value = divisi
        wsRek.Cells(outRow, 4).Value = statusKerja
        wsRek.Cells(outRow, 5).Value = gapok
        wsRek.Cells(outRow, 6).Value = tunjJabatan
        wsRek.Cells(outRow, 7).Value = tunjMakanTrans
        wsRek.Cells(outRow, 8).Value = uangLembur
        wsRek.Cells(outRow, 9).Value = insentifKPI
        wsRek.Cells(outRow, 10).Value = bruto
        wsRek.Cells(outRow, 11).Value = bpjsTK
        wsRek.Cells(outRow, 12).Value = pph21
        wsRek.Cells(outRow, 13).Value = potTerlambat
        wsRek.Cells(outRow, 14).Value = potAlphaVal
        wsRek.Cells(outRow, 15).Value = kasbon
        wsRek.Cells(outRow, 16).Value = totalPot
        wsRek.Cells(outRow, 17).Value = thp
        wsRek.Cells(outRow, 18).Value = "Belum Digenerate"
        
        outRow = outRow + 1
NextEmp:
    Next i
    
    If outRow > 2 Then
        wsRek.Range("E2:Q" & (outRow - 1)).NumberFormat = "#,##0"
        wsRek.Range("A2:R" & (outRow - 1)).Font.Italic = False
        wsRek.Range("A2:R" & (outRow - 1)).Font.Color = RGB(0, 0, 0)
        wsRek.Columns("A:R").AutoFit
    End If
    
    MsgBox "Perhitungan Payroll selesai!" & vbCrLf & _
           "- Total karyawan dihitung: " & (outRow - 2) & " orang" & vbCrLf & _
           "- ID tanpa data presensi: " & tidakKetemu & " orang", vbInformation, "VBA Payroll"

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Error pada baris " & i & ": " & Err.Description, vbCritical, "Error Payroll"
    Resume CleanExit
End Sub

Private Function ToDouble(val As Variant) As Double
    If IsNumeric(val) And Trim(CStr(val)) <> "" Then
        ToDouble = CDbl(val)
    Else
        ToDouble = 0
    End If
End Function

Private Function GetSheetSafe(wb As Workbook, sheetName As String) As Worksheet
    On Error Resume Next
    Set GetSheetSafe = wb.Worksheets(sheetName)
    On Error GoTo 0
End Function

