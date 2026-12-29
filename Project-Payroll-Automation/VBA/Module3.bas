Attribute VB_Name = "Module3"
Option Explicit

Public Sub Export_Slip_Gaji_PDF()
    Dim wb As Workbook
    Dim wsRek As Worksheet, wsEmp As Worksheet, wsAtt As Worksheet, wsSlip As Worksheet
    Dim dictEmp As Object, dictAtt As Object
    Dim lastRowRek As Long, lastRowEmp As Long, lastRowAtt As Long
    Dim i As Long, sukses As Long
    
    Dim folderPath As String, fileName As String, pdfPath As String
    Dim empID As String, nama As String, divisi As String, statusKerja As String
    Dim jabatan As String, infoHadirLembur As String
    
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False
    
    Set wb = ThisWorkbook
    Set wsRek = GetSheetSafe(wb, "Rekap_Gaji_Bersih")
    Set wsEmp = GetSheetSafe(wb, "Master_Karyawan")
    Set wsAtt = GetSheetSafe(wb, "Data_Presensi_Lembur")
    Set wsSlip = GetSheetSafe(wb, "Template_Slip_Gaji")
    
    If wsRek Is Nothing Or wsEmp Is Nothing Or wsAtt Is Nothing Or wsSlip Is Nothing Then
        MsgBox "Pastikan sheet Rekap_Gaji_Bersih, Master_Karyawan, Data_Presensi_Lembur, dan Template_Slip_Gaji tersedia.", vbCritical, "Sheet Tidak Lengkap"
        GoTo CleanExit
    End If
    
    If wb.Path = "" Then
        MsgBox "Simpan file Excel (.xlsm) terlebih dahulu sebelum mengekspor PDF.", vbExclamation, "File Belum Disimpan"
        GoTo CleanExit
    End If
    
    folderPath = wb.Path & "\Slip_Gaji_Des_2026"
    If Dir(folderPath, vbDirectory) = "" Then
        MkDir folderPath
    End If
    
    ' Mapping Jabatan & Kehadiran/Lembur
    Set dictEmp = CreateObject("Scripting.Dictionary")
    dictEmp.CompareMode = vbTextCompare
    lastRowEmp = wsEmp.Cells(wsEmp.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRowEmp
        empID = UCase(Application.WorksheetFunction.Trim(CStr(wsEmp.Cells(i, 1).Value)))
        If empID <> "" And Not dictEmp.Exists(empID) Then
            dictEmp.Add empID, CStr(wsEmp.Cells(i, 4).Value)
        End If
    Next i
    
    Set dictAtt = CreateObject("Scripting.Dictionary")
    dictAtt.CompareMode = vbTextCompare
    lastRowAtt = wsAtt.Cells(wsAtt.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRowAtt
        empID = UCase(Application.WorksheetFunction.Trim(CStr(wsAtt.Cells(i, 1).Value)))
        If empID <> "" And Not dictAtt.Exists(empID) Then
            dictAtt.Add empID, CStr(wsAtt.Cells(i, 3).Value) & " hr / " & CStr(wsAtt.Cells(i, 7).Value) & " jam"
        End If
    Next i
    
    lastRowRek = wsRek.Cells(wsRek.Rows.Count, "A").End(xlUp).Row
    If lastRowRek < 2 Then
        MsgBox "Belum ada data di Rekap_Gaji_Bersih. Jalankan perhitungan gaji terlebih dahulu.", vbExclamation, "Data Kosong"
        GoTo CleanExit
    End If
    
    sukses = 0
    For i = 2 To lastRowRek
        empID = UCase(Application.WorksheetFunction.Trim(CStr(wsRek.Cells(i, 1).Value)))
        If empID = "" Then GoTo NextRow
        
        nama = CStr(wsRek.Cells(i, 2).Value)
        divisi = CStr(wsRek.Cells(i, 3).Value)
        statusKerja = CStr(wsRek.Cells(i, 4).Value)
        
        If dictEmp.Exists(empID) Then jabatan = dictEmp(empID) Else jabatan = "-"
        If dictAtt.Exists(empID) Then infoHadirLembur = dictAtt(empID) Else infoHadirLembur = "0 hr / 0 jam"
        
        With wsSlip
            .Range("B4").Value = empID
            .Range("D4").Value = divisi
            .Range("B5").Value = nama
            .Range("D5").Value = statusKerja
            .Range("B6").Value = jabatan
            .Range("D6").Value = infoHadirLembur
            
            .Range("B9").Value = wsRek.Cells(i, 5).Value
            .Range("B10").Value = wsRek.Cells(i, 6).Value
            .Range("B11").Value = wsRek.Cells(i, 7).Value
            .Range("B12").Value = wsRek.Cells(i, 8).Value
            .Range("B13").Value = wsRek.Cells(i, 9).Value
            
            .Range("D9").Value = wsRek.Cells(i, 11).Value
            .Range("D10").Value = wsRek.Cells(i, 12).Value
            .Range("D11").Value = wsRek.Cells(i, 13).Value
            .Range("D12").Value = wsRek.Cells(i, 14).Value
            .Range("D13").Value = wsRek.Cells(i, 15).Value
            
            .Calculate
            
            With .PageSetup
                .Orientation = xlLandscape
                .Zoom = False
                .FitToPagesWide = 1
                .FitToPagesTall = 1
                .PrintArea = "A1:D16"
            End With
            
            fileName = "Slip_" & empID & "_" & CleanFileName(nama) & ".pdf"
            pdfPath = folderPath & "\" & fileName
            
            .ExportAsFixedFormat Type:=xlTypePDF, _
                fileName:=pdfPath, _
                Quality:=xlQualityStandard, _
                IncludeDocProperties:=True, _
                IgnorePrintAreas:=False, _
                OpenAfterPublish:=False
        End With
        
        wsRek.Cells(i, 18).Value = "Tergenerate"
        sukses = sukses + 1
NextRow:
    Next i
    
    MsgBox "Export Slip Gaji PDF selesai!" & vbCrLf & _
           "- Total PDF dibuat: " & sukses & " file" & vbCrLf & _
           "- Lokasi folder: " & folderPath, vbInformation, "Export PDF Berhasil"

CleanExit:
    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Error saat export baris " & i & " (" & empID & "): " & Err.Description, vbCritical, "Error Export PDF"
    Resume CleanExit
End Sub

Private Function CleanFileName(strName As String) As String
    Dim invalidChars As Variant, ch As Variant
    CleanFileName = Trim(strName)
    invalidChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each ch In invalidChars
        CleanFileName = Replace(CleanFileName, ch, "")
    Next ch
    CleanFileName = Replace(CleanFileName, " ", "_")
End Function

Private Function GetSheetSafe(wb As Workbook, sheetName As String) As Worksheet
    On Error Resume Next
    Set GetSheetSafe = wb.Worksheets(sheetName)
    On Error GoTo 0
End Function

