Attribute VB_Name = "Module1"
Option Explicit

Public Sub Clean_All_Data()
    Dim wb As Workbook
    Dim wsEmp As Worksheet, wsAtt As Worksheet
    Dim lastRowEmp As Long, lastRowAtt As Long
    Dim i As Long
    Dim cleanID As String, rawDate As String, parts() As String
    Dim deletedDupes As Long
    
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Set wb = ThisWorkbook
    
    Set wsEmp = GetWorksheetSafe(wb, "Master_Karyawan")
    If wsEmp Is Nothing Then
        MsgBox "Sheet 'Master_Karyawan' tidak ditemukan di workbook '" & wb.Name & "'.", vbCritical, "Sheet Tidak Ditemukan"
        GoTo CleanExit
    End If
    
    Set wsAtt = GetWorksheetSafe(wb, "Data_Presensi_Lembur")
    If wsAtt Is Nothing Then
        MsgBox "Sheet 'Data_Presensi_Lembur' tidak ditemukan di workbook '" & wb.Name & "'.", vbCritical, "Sheet Tidak Ditemukan"
        GoTo CleanExit
    End If
    
    ' 1. Master_Karyawan
    lastRowEmp = wsEmp.Cells(wsEmp.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRowEmp
        wsEmp.Cells(i, 1).Value = UCase(Application.WorksheetFunction.Trim(CStr(wsEmp.Cells(i, 1).Value)))
        wsEmp.Cells(i, 2).Value = Application.WorksheetFunction.Proper(Application.WorksheetFunction.Trim(CStr(wsEmp.Cells(i, 2).Value)))
        wsEmp.Cells(i, 3).Value = Application.WorksheetFunction.Trim(CStr(wsEmp.Cells(i, 3).Value))
        wsEmp.Cells(i, 5).Value = Application.WorksheetFunction.Proper(Application.WorksheetFunction.Trim(CStr(wsEmp.Cells(i, 5).Value)))
        
        rawDate = Trim(CStr(wsEmp.Cells(i, 7).Value))
        If InStr(rawDate, "/") > 0 Then
            parts = Split(rawDate, "/")
            If UBound(parts) = 2 Then
                wsEmp.Cells(i, 7).Value = DateSerial(CLng(parts(2)), CLng(parts(1)), CLng(parts(0)))
            End If
        ElseIf InStr(rawDate, "-") > 0 And Len(rawDate) = 10 Then
            parts = Split(rawDate, "-")
            If UBound(parts) = 2 And Len(parts(0)) = 4 Then
                wsEmp.Cells(i, 7).Value = DateSerial(CLng(parts(0)), CLng(parts(1)), CLng(parts(2)))
            End If
        End If
        wsEmp.Cells(i, 7).NumberFormat = "dd-mm-yyyy"
        
        If Trim(CStr(wsEmp.Cells(i, 8).Value)) = "" Then
            wsEmp.Cells(i, 8).Value = "BELUM_ADA_EMAIL"
            wsEmp.Cells(i, 8).Interior.Color = RGB(255, 242, 204)
        End If
    Next i
    
    ' 2. Data_Presensi_Lembur
    lastRowAtt = wsAtt.Cells(wsAtt.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRowAtt
        cleanID = UCase(Application.WorksheetFunction.Trim(CStr(wsAtt.Cells(i, 1).Value)))
        wsAtt.Cells(i, 1).Value = cleanID
        
        If Not IsNumeric(wsAtt.Cells(i, 7).Value) Or Trim(CStr(wsAtt.Cells(i, 7).Value)) = "" Then
            wsAtt.Cells(i, 7).Value = 0
        End If
        If Not IsNumeric(wsAtt.Cells(i, 9).Value) Or Trim(CStr(wsAtt.Cells(i, 9).Value)) = "" Then
            wsAtt.Cells(i, 9).Value = 0
        End If
    Next i
    
    wsAtt.Range("A1:J" & lastRowAtt).RemoveDuplicates Columns:=1, Header:=xlYes
    deletedDupes = lastRowAtt - wsAtt.Cells(wsAtt.Rows.Count, "A").End(xlUp).Row
    
    MsgBox "Data Cleaning selesai!" & vbCrLf & _
           "- Master Karyawan dirapikan: " & (lastRowEmp - 1) & " baris" & vbCrLf & _
           "- Duplikat Presensi dihapus: " & deletedDupes & " baris", vbInformation, "VBA Payroll"

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Terjadi error pada baris " & i & ": " & Err.Description, vbCritical, "Error Cleaning"
    Resume CleanExit
End Sub

Private Function GetWorksheetSafe(wb As Workbook, sheetName As String) As Worksheet
    On Error Resume Next
    Set GetWorksheetSafe = wb.Worksheets(sheetName)
    On Error GoTo 0
End Function

