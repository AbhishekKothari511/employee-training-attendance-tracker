Attribute VB_Name = "modFilterExport"
Option Explicit

' =============================================================================
' Module: modFilterExport
' Purpose: Fast array-based multi-criteria filtering, dynamic KPI refresh,
'          and Full / Filtered Excel (.xlsx) & UTF-8 CSV (.csv) exports.
' =============================================================================

Public Sub ApplyMasterFilter()
    Dim ws As Worksheet
    Set ws = GetWorksheet(SH_MASTER)
    ApplyMasterFilterCore _
        CStr(ws.Range("A9").Value2), _
        CStr(ws.Range("D9").Value2), _
        CStr(ws.Range("F9").Value2), _
        CStr(ws.Range("H9").Value2), _
        CStr(ws.Range("J9").Value2), _
        CStr(ws.Range("K9").Value2), _
        True
End Sub

' Pure filter core (returns visible row count; testable without UI!)
Public Function ApplyMasterFilterCore(searchText As String, trainType As String, _
                                      sessCat As String, deptFilter As String, _
                                      roleFilter As String, dateFilter As String, _
                                      Optional hideVoided As Boolean = True) As Long
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim arr As Variant
    Dim r As Long, rMax As Long, baseRow As Long, visCnt As Long
    Dim q As String, qType As String, qCat As String, qDept As String, qRole As String, qDate As String
    Dim rowBlob As String, matchRow As Boolean
    Dim dSess As Object, dEmp As Object
    Dim rowDateStr As String, rowMonthStr As String
    Dim recStatus As String, sID As String, eCode As String

    On Error GoTo ErrHandler
    BeginFastMode "Filtering Attendance_Master..."

    Set ws = GetWorksheet(SH_MASTER)
    Set tbl = GetTable(SH_MASTER, TBL_MASTER)
    Set dSess = CreateObject("Scripting.Dictionary")
    Set dEmp = CreateObject("Scripting.Dictionary")

    ApplyMasterFilterCore = 0
    If tbl.DataBodyRange Is Nothing Then
        ws.Range("A5").Value2 = 0
        ws.Range("G5").Value2 = 0
        EndFastMode
        Exit Function
    End If

    If tbl.ShowAutoFilter Then
        If ws.FilterMode Then ws.ShowAllData
    End If

    q = LCase$(Trim$(searchText))
    qType = Trim$(trainType): If StrComp(qType, "All Types", vbTextCompare) = 0 Then qType = ""
    qCat = Trim$(sessCat): If StrComp(qCat, "All Categories", vbTextCompare) = 0 Then qCat = ""
    qDept = Trim$(deptFilter): If StrComp(qDept, "All Departments", vbTextCompare) = 0 Then qDept = ""
    qRole = Trim$(roleFilter): If StrComp(qRole, "All Roles", vbTextCompare) = 0 Then qRole = ""
    qDate = Trim$(dateFilter): If StrComp(qDate, "All Dates", vbTextCompare) = 0 Then qDate = ""

    arr = tbl.DataBodyRange.Value2
    rMax = UBound(arr, 1)
    baseRow = tbl.DataBodyRange.Row
    visCnt = 0

    For r = 1 To rMax
        matchRow = True
        recStatus = UCase$(Trim$(CStr(arr(r, 16))))

        If hideVoided And recStatus = "VOIDED" Then
            matchRow = False
        End If

        If matchRow And q <> "" Then
            rowBlob = LCase$(CStr(arr(r, 1)) & " " & CStr(arr(r, 2)) & " " & _
                             CStr(arr(r, 3)) & " " & CStr(arr(r, 6)) & " " & CStr(arr(r, 13)))
            If InStr(1, rowBlob, q, vbBinaryCompare) = 0 Then matchRow = False
        End If
        If matchRow And qType <> "" Then
            If StrComp(Trim$(CStr(arr(r, 8))), qType, vbTextCompare) <> 0 Then matchRow = False
        End If
        If matchRow And qCat <> "" Then
            If StrComp(Trim$(CStr(arr(r, 9))), qCat, vbTextCompare) <> 0 Then matchRow = False
        End If
        If matchRow And qDept <> "" Then
            If StrComp(Trim$(CStr(arr(r, 5))), qDept, vbTextCompare) <> 0 Then matchRow = False
        End If
        If matchRow And qRole <> "" Then
            If StrComp(Trim$(CStr(arr(r, 10))), qRole, vbTextCompare) <> 0 Then matchRow = False
        End If
        If matchRow And qDate <> "" Then
            rowDateStr = ""
            rowMonthStr = ""
            If IsNumeric(arr(r, 7)) Then
                rowDateStr = Format$(CDate(arr(r, 7)), "dd-mmm-yyyy")
                rowMonthStr = Format$(CDate(arr(r, 7)), "yyyy-mm")
            ElseIf IsDate(arr(r, 7)) Then
                rowDateStr = Format$(CDate(arr(r, 7)), "dd-mmm-yyyy")
                rowMonthStr = Format$(CDate(arr(r, 7)), "yyyy-mm")
            End If
            If StrComp(rowDateStr, qDate, vbTextCompare) <> 0 And _
               StrComp(rowMonthStr, qDate, vbTextCompare) <> 0 And _
               InStr(1, LCase$(rowDateStr), LCase$(qDate), vbBinaryCompare) = 0 Then
                matchRow = False
            End If
        End If

        ws.Rows(baseRow + r - 1).Hidden = Not matchRow
        If matchRow Then
            visCnt = visCnt + 1
            sID = Trim$(CStr(arr(r, 1)))
            eCode = UCase$(Trim$(CStr(arr(r, 2))))
            If sID <> "" And Not dSess.Exists(sID) Then dSess.Add sID, True
            If eCode <> "" And Not dEmp.Exists(eCode) Then dEmp.Add eCode, True
        End If
    Next r

    ws.Range("A5").Value2 = dSess.Count
    ws.Range("G5").Value2 = dEmp.Count
    ApplyMasterFilterCore = visCnt

    EndFastMode
    Application.Calculate
    Exit Function

ErrHandler:
    LogError "ApplyMasterFilterCore", Err.Number, Err.Description
    EndFastMode
End Function

Public Sub ResetMasterFilter()
    Dim ws As Worksheet
    Dim tbl As ListObject
    On Error GoTo ErrHandler

    BeginFastMode "Resetting filters..."
    Set ws = GetWorksheet(SH_MASTER)
    Set tbl = GetTable(SH_MASTER, TBL_MASTER)

    ws.Range("A9").ClearContents
    ws.Range("D9").Value2 = "All Types"
    ws.Range("F9").Value2 = "All Categories"
    ws.Range("H9").Value2 = "All Departments"
    ws.Range("J9").Value2 = "All Roles"
    ws.Range("K9").Value2 = "All Dates"

    If tbl.ShowAutoFilter Then
        If ws.FilterMode Then ws.ShowAllData
    End If
    If Not tbl.DataBodyRange Is Nothing Then
        tbl.DataBodyRange.EntireRow.Hidden = False
    End If

    RefreshUniqueMasterKPIs
    EndFastMode
    Application.Calculate
    Exit Sub

ErrHandler:
    LogError "ResetMasterFilter", Err.Number, Err.Description
    EndFastMode
End Sub

Public Sub ExportMasterToExcel()
    Dim onlyVis As Boolean
    Dim ans As VbMsgBoxResult
    Dim savePath As Variant
    Dim rowsOut As Long

    ans = MsgBox("Export ONLY currently visible/filtered rows?" & vbCrLf & vbCrLf & _
                 "  Yes  = Filtered / visible rows only" & vbCrLf & _
                 "  No   = Full Attendance Master (all rows)" & vbCrLf & _
                 "  Cancel = Abort", vbYesNoCancel + vbQuestion, "Export to Excel (.xlsx)")
    If ans = vbCancel Then Exit Sub
    onlyVis = (ans = vbYes)

    savePath = Application.GetSaveAsFilename( _
        InitialFileName:="Attendance_Master_" & IIf(onlyVis, "Filtered_", "Full_") & Format$(Date, "yyyy-mm-dd") & ".xlsx", _
        FileFilter:="Excel Workbook (*.xlsx), *.xlsx", _
        Title:="Export Attendance Master to Excel")
    If VarType(savePath) = vbBoolean And savePath = False Then Exit Sub

    rowsOut = ExportMasterToExcelCore(CStr(savePath), onlyVis)
    If rowsOut >= 0 Then
        MsgBox "Exported " & rowsOut & " row(s) successfully to:" & vbCrLf & CStr(savePath), vbInformation, "Excel Export Complete"
    Else
        MsgBox "Export failed. Check error_log.txt for details.", vbCritical, "Export Error"
    End If
End Sub

Public Function ExportMasterToExcelCore(filePath As String, onlyVisible As Boolean) As Long
    Dim tbl As ListObject
    Dim wbNew As Workbook, wsNew As Worksheet
    Dim srcArr As Variant, outArr() As Variant
    Dim r As Long, c As Long, rMax As Long, cMax As Long, baseRow As Long, outCnt As Long
    Dim wsM As Worksheet

    On Error GoTo ErrHandler
    ExportMasterToExcelCore = -1
    BeginFastMode "Exporting to Excel (.xlsx)..."

    Set wsM = GetWorksheet(SH_MASTER)
    Set tbl = GetTable(SH_MASTER, TBL_MASTER)
    cMax = tbl.ListColumns.Count

    Set wbNew = Workbooks.Add(xlWBATWorksheet)
    Set wsNew = wbNew.Worksheets(1)
    wsNew.Name = "Attendance_Master"

    ' Copy headers
    wsNew.Range(wsNew.Cells(1, 1), wsNew.Cells(1, cMax)).Value2 = tbl.HeaderRowRange.Value2
    With wsNew.Range(wsNew.Cells(1, 1), wsNew.Cells(1, cMax))
        .Interior.Color = RGB(20, 83, 45)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    wsNew.Rows(1).RowHeight = 28

    outCnt = 0
    If Not tbl.DataBodyRange Is Nothing Then
        srcArr = tbl.DataBodyRange.Value2
        rMax = UBound(srcArr, 1)
        baseRow = tbl.DataBodyRange.Row
        ReDim outArr(1 To rMax, 1 To cMax)

        For r = 1 To rMax
            If (Not onlyVisible) Or (Not wsM.Rows(baseRow + r - 1).Hidden) Then
                outCnt = outCnt + 1
                For c = 1 To cMax
                    outArr(outCnt, c) = srcArr(r, c)
                Next c
            End If
        Next r

        If outCnt > 0 Then
            Dim trimArr() As Variant
            ReDim trimArr(1 To outCnt, 1 To cMax)
            For r = 1 To outCnt
                For c = 1 To cMax
                    trimArr(r, c) = outArr(r, c)
                Next c
            Next r
            wsNew.Range(wsNew.Cells(2, 1), wsNew.Cells(1 + outCnt, cMax)).Value2 = trimArr
            wsNew.Range(wsNew.Cells(2, 7), wsNew.Cells(1 + outCnt, 7)).NumberFormat = "dd-mmm-yyyy"
            wsNew.Range(wsNew.Cells(2, 11), wsNew.Cells(1 + outCnt, 12)).NumberFormat = "#,##0"
            wsNew.Range(wsNew.Cells(2, 14), wsNew.Cells(1 + outCnt, 14)).NumberFormat = "dd-mmm-yyyy hh:mm"
        End If
    End If

    wsNew.Range(wsNew.Cells(1, 1), wsNew.Cells(1 + outCnt, cMax)).AutoFilter
    wsNew.Columns.AutoFit
    wbNew.SaveAs Filename:=filePath, FileFormat:=xlOpenXMLWorkbook
    wbNew.Close SaveChanges:=False

    ExportMasterToExcelCore = outCnt
    EndFastMode
    Exit Function

ErrHandler:
    LogError "ExportMasterToExcelCore", Err.Number, Err.Description
    On Error Resume Next
    If Not wbNew Is Nothing Then wbNew.Close SaveChanges:=False
    EndFastMode
    ExportMasterToExcelCore = -1
End Function

Public Sub ExportMasterToCSV()
    Dim onlyVis As Boolean
    Dim ans As VbMsgBoxResult
    Dim savePath As Variant
    Dim rowsOut As Long

    ans = MsgBox("Export ONLY currently visible/filtered rows to CSV?" & vbCrLf & vbCrLf & _
                 "  Yes  = Filtered / visible rows only" & vbCrLf & _
                 "  No   = Full Attendance Master (all rows)" & vbCrLf & _
                 "  Cancel = Abort", vbYesNoCancel + vbQuestion, "Export to CSV (UTF-8)")
    If ans = vbCancel Then Exit Sub
    onlyVis = (ans = vbYes)

    savePath = Application.GetSaveAsFilename( _
        InitialFileName:="Attendance_Master_" & IIf(onlyVis, "Filtered_", "Full_") & Format$(Date, "yyyy-mm-dd") & ".csv", _
        FileFilter:="CSV UTF-8 (*.csv), *.csv", _
        Title:="Export Attendance Master to CSV")
    If VarType(savePath) = vbBoolean And savePath = False Then Exit Sub

    rowsOut = ExportMasterToCSVCore(CStr(savePath), onlyVis)
    If rowsOut >= 0 Then
        MsgBox "Exported " & rowsOut & " row(s) successfully to:" & vbCrLf & CStr(savePath), vbInformation, "CSV Export Complete"
    Else
        MsgBox "CSV export failed. Check error_log.txt for details.", vbCritical, "Export Error"
    End If
End Sub

Public Function ExportMasterToCSVCore(filePath As String, onlyVisible As Boolean) As Long
    Dim tbl As ListObject
    Dim wbNew As Workbook, wsNew As Worksheet
    Dim srcArr As Variant, outArr() As Variant
    Dim r As Long, c As Long, rMax As Long, cMax As Long, baseRow As Long, outCnt As Long
    Dim wsM As Worksheet

    On Error GoTo ErrHandler
    ExportMasterToCSVCore = -1
    BeginFastMode "Exporting to CSV (UTF-8)..."

    Set wsM = GetWorksheet(SH_MASTER)
    Set tbl = GetTable(SH_MASTER, TBL_MASTER)
    cMax = tbl.ListColumns.Count

    Set wbNew = Workbooks.Add(xlWBATWorksheet)
    Set wsNew = wbNew.Worksheets(1)

    wsNew.Range(wsNew.Cells(1, 1), wsNew.Cells(1, cMax)).Value2 = tbl.HeaderRowRange.Value2
    outCnt = 0

    If Not tbl.DataBodyRange Is Nothing Then
        srcArr = tbl.DataBodyRange.Value2
        rMax = UBound(srcArr, 1)
        baseRow = tbl.DataBodyRange.Row
        ReDim outArr(1 To rMax, 1 To cMax)

        For r = 1 To rMax
            If (Not onlyVisible) Or (Not wsM.Rows(baseRow + r - 1).Hidden) Then
                outCnt = outCnt + 1
                For c = 1 To cMax
                    outArr(outCnt, c) = srcArr(r, c)
                Next c
            End If
        Next r

        If outCnt > 0 Then
            Dim trimArr() As Variant
            ReDim trimArr(1 To outCnt, 1 To cMax)
            For r = 1 To outCnt
                For c = 1 To cMax
                    trimArr(r, c) = outArr(r, c)
                Next c
            Next r
            wsNew.Range(wsNew.Cells(2, 1), wsNew.Cells(1 + outCnt, cMax)).Value2 = trimArr
            wsNew.Range(wsNew.Cells(2, 7), wsNew.Cells(1 + outCnt, 7)).NumberFormat = "yyyy-mm-dd"
            wsNew.Range(wsNew.Cells(2, 14), wsNew.Cells(1 + outCnt, 14)).NumberFormat = "yyyy-mm-dd hh:mm"
        End If
    End If

    wbNew.SaveAs Filename:=filePath, FileFormat:=xlCSVUTF8
    wbNew.Close SaveChanges:=False

    ExportMasterToCSVCore = outCnt
    EndFastMode
    Exit Function

ErrHandler:
    LogError "ExportMasterToCSVCore", Err.Number, Err.Description
    On Error Resume Next
    If Not wbNew Is Nothing Then wbNew.Close SaveChanges:=False
    EndFastMode
    ExportMasterToCSVCore = -1
End Function
