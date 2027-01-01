Attribute VB_Name = "modDashboard"
Option Explicit

' =============================================================================
' Module: modDashboard
' Purpose: Refresh Dashboard KPIs, dynamic Monthly Trend table,
'          Employee Training Transcript lookup, and Admin Clear Sample Data.
' =============================================================================

Public Sub RefreshDashboard()
    Dim wsDash As Worksheet
    Dim tbl As ListObject
    Dim arr As Variant, i As Long
    Dim recStatus As String, mKey As String
    Dim dSessMonth As Object, dRowsMonth As Object, dPresMonth As Object, dAttMonth As Object
    Dim keys() As Variant, k As Long, a As Long, b As Long
    Dim tmp As String
    Dim rowOut As Long

    On Error GoTo ErrHandler
    BeginFastMode "Refreshing Dashboard..."

    RefreshUniqueMasterKPIs

    Set wsDash = GetWorksheet(SH_DASH)
    Set tbl = GetTable(SH_MASTER, TBL_MASTER)

    ' Clear prior Monthly Trend rows (A25:E36)
    wsDash.Range("A25:E36").ClearContents
    wsDash.Range("A25:E36").Borders.LineStyle = xlNone
    wsDash.Range("A25:E36").Interior.ColorIndex = xlNone

    Set dSessMonth = CreateObject("Scripting.Dictionary")
    Set dRowsMonth = CreateObject("Scripting.Dictionary")
    Set dPresMonth = CreateObject("Scripting.Dictionary")
    Set dAttMonth = CreateObject("Scripting.Dictionary")

    If Not tbl.DataBodyRange Is Nothing Then
        arr = tbl.DataBodyRange.Value2
        For i = 1 To UBound(arr, 1)
            recStatus = UCase$(Trim$(CStr(arr(i, 16))))
            If recStatus <> "VOIDED" Then
                If IsNumeric(arr(i, 7)) Or IsDate(arr(i, 7)) Then
                    mKey = Format$(CDate(arr(i, 7)), "yyyy-mm")
                    If Not dRowsMonth.Exists(mKey) Then
                        dRowsMonth.Add mKey, 0
                        dPresMonth.Add mKey, 0#
                        dAttMonth.Add mKey, 0#
                        Set dSessMonth(mKey) = CreateObject("Scripting.Dictionary")
                    End If
                    dRowsMonth(mKey) = CLng(dRowsMonth(mKey)) + 1
                    dSessMonth(mKey)(Trim$(CStr(arr(i, 1)))) = True
                    If IsNumeric(arr(i, 11)) Then dPresMonth(mKey) = CDbl(dPresMonth(mKey)) + CDbl(arr(i, 11))
                    If IsNumeric(arr(i, 12)) Then dAttMonth(mKey) = CDbl(dAttMonth(mKey)) + CDbl(arr(i, 12))
                End If
            End If
        Next i
    End If

    If dRowsMonth.Count > 0 Then
        keys = dRowsMonth.Keys
        ' Sort yyyy-mm ascending
        For a = LBound(keys) To UBound(keys) - 1
            For b = a + 1 To UBound(keys)
                If CStr(keys(b)) < CStr(keys(a)) Then
                    tmp = CStr(keys(a)): keys(a) = keys(b): keys(b) = tmp
                End If
            Next b
        Next a

        rowOut = 25
        For k = LBound(keys) To UBound(keys)
            If rowOut > 36 Then Exit For
            mKey = CStr(keys(k))
            wsDash.Cells(rowOut, 1).Value2 = Format$(DateSerial(CLng(Left$(mKey, 4)), CLng(Mid$(mKey, 6, 2)), 1), "mmm-yyyy")
            wsDash.Cells(rowOut, 2).Value2 = dSessMonth(mKey).Count
            wsDash.Cells(rowOut, 3).Value2 = CDbl(dPresMonth(mKey)) / 60
            wsDash.Cells(rowOut, 4).Value2 = CDbl(dAttMonth(mKey)) / 60
            wsDash.Cells(rowOut, 5).Value2 = CLng(dRowsMonth(mKey))
            wsDash.Cells(rowOut, 3).NumberFormat = "#,##0.0"
            wsDash.Cells(rowOut, 4).NumberFormat = "#,##0.0"
            With wsDash.Range(wsDash.Cells(rowOut, 1), wsDash.Cells(rowOut, 5))
                .Borders.LineStyle = xlContinuous
                .Borders.Color = RGB(226, 232, 240)
                If rowOut Mod 2 = 0 Then
                    .Interior.Color = RGB(248, 250, 252)
                Else
                    .Interior.Color = RGB(255, 255, 255)
                End If
            End With
            wsDash.Rows(rowOut).RowHeight = 19
            rowOut = rowOut + 1
        Next k
    End If

    ' Also update Workforce Trained subtitle dynamically
    Dim uniqTrained As Long, activeStaff As Long
    uniqTrained = CLng(wsDash.Range("E6").Value2)
    activeStaff = GetActiveEmployeeCount()
    If activeStaff > 0 Then
        wsDash.Range("E7").Value2 = Format$(uniqTrained / activeStaff, "0.0%") & " of " & activeStaff & " active"
    End If

    EndFastMode
    Application.Calculate
    Exit Sub

ErrHandler:
    LogError "RefreshDashboard", Err.Number, Err.Description
    EndFastMode
End Sub

Public Sub LookupEmployeeTranscript()
    Dim wsDash As Worksheet
    Dim empCode As String
    Dim cnt As Long

    Set wsDash = GetWorksheet(SH_DASH)
    empCode = Trim$(CStr(wsDash.Range("B39").Value2))
    If empCode = "" Then
        empCode = Trim$(InputBox("Enter an Employee Code (e.g. EMP1018) to view their training transcript:", "Employee Transcript"))
        If empCode = "" Then Exit Sub
        wsDash.Range("B39").Value2 = UCase$(empCode)
    End If

    cnt = LookupEmployeeTranscriptCore(empCode)
    If cnt = 0 Then
        MsgBox "No active training records found for '" & empCode & "'.", vbInformation, "No Records"
    End If
End Sub

Public Function LookupEmployeeTranscriptCore(empCode As String) As Long
    Dim wsDash As Worksheet
    Dim tbl As ListObject
    Dim arr As Variant, i As Long, outCnt As Long, rOut As Long
    Dim target As String, eCode As String, eName As String, eDesig As String
    Dim eDept As String, eEmail As String, eStatus As String
    Dim pHrs As Double, aHrs As Double

    On Error GoTo ErrHandler
    LookupEmployeeTranscriptCore = 0
    target = UCase$(Trim$(empCode))
    If target = "" Then Exit Function

    Set wsDash = GetWorksheet(SH_DASH)
    Set tbl = GetTable(SH_MASTER, TBL_MASTER)
    wsDash.Range("A42:K91").ClearContents
    wsDash.Range("A42:K91").Borders.LineStyle = xlNone
    wsDash.Range("A42:K91").Interior.ColorIndex = xlNone

    If LookupEmployeeByCode(target, eCode, eName, eDesig, eDept, eEmail, eStatus) Then
        wsDash.Range("D39").Value2 = eName & "  |  " & eDesig & "  |  " & eDept & "  (" & eStatus & ")"
    Else
        wsDash.Range("D39").Value2 = "Employee code not found in Employee_Master"
    End If

    If tbl.DataBodyRange Is Nothing Then Exit Function
    arr = tbl.DataBodyRange.Value2
    outCnt = 0: pHrs = 0: aHrs = 0

    For i = 1 To UBound(arr, 1)
        If UCase$(Trim$(CStr(arr(i, 2)))) = target And UCase$(Trim$(CStr(arr(i, 16)))) <> "VOIDED" Then
            outCnt = outCnt + 1
            If outCnt <= 50 Then
                rOut = 41 + outCnt
                wsDash.Cells(rOut, 1).Value2 = CStr(arr(i, 1))      ' Session ID
                wsDash.Cells(rOut, 2).Value2 = arr(i, 7)            ' Date
                wsDash.Cells(rOut, 2).NumberFormat = "dd-mmm-yyyy"
                wsDash.Cells(rOut, 3).Value2 = CStr(arr(i, 6))      ' Topic
                wsDash.Cells(rOut, 7).Value2 = CStr(arr(i, 8))      ' Type
                wsDash.Cells(rOut, 8).Value2 = CStr(arr(i, 9))      ' Category
                wsDash.Cells(rOut, 9).Value2 = CStr(arr(i, 10))     ' Role
                wsDash.Cells(rOut, 10).Value2 = arr(i, 11)          ' Pres Min
                wsDash.Cells(rOut, 11).Value2 = arr(i, 12)          ' Att Min
                wsDash.Range(wsDash.Cells(rOut, 3), wsDash.Cells(rOut, 6)).Merge
                With wsDash.Range(wsDash.Cells(rOut, 1), wsDash.Cells(rOut, 11))
                    .Borders.LineStyle = xlContinuous
                    .Borders.Color = RGB(226, 232, 240)
                    .VerticalAlignment = xlCenter
                End With
                wsDash.Rows(rOut).RowHeight = 19
            End If
            If IsNumeric(arr(i, 11)) Then pHrs = pHrs + CDbl(arr(i, 11)) / 60
            If IsNumeric(arr(i, 12)) Then aHrs = aHrs + CDbl(arr(i, 12)) / 60
        End If
    Next i

    wsDash.Range("I39").Value2 = outCnt & " session(s) | P: " & Format$(pHrs, "0.0") & "h | A: " & Format$(aHrs, "0.0") & "h"
    LookupEmployeeTranscriptCore = outCnt
    Exit Function

ErrHandler:
    LogError "LookupEmployeeTranscriptCore", Err.Number, Err.Description
    LookupEmployeeTranscriptCore = 0
End Function

Public Sub ClearSampleDataForGoLive()
    If IsWorkbookReadOnly() Then
        MsgBox "File is open in Read-Only mode.", vbExclamation, "Read-Only"
        Exit Sub
    End If

    If MsgBox("ADMIN ACTION: Clear ALL rows from Attendance_Master to begin live company tracking?" & vbCrLf & _
              "(An automatic backup will be saved first! Employee_Master will NOT be touched.)", _
              vbYesNo + vbExclamation, "Go-Live Reset") = vbNo Then Exit Sub

    If MsgBox("Are you 100% sure? Confirm one more time to clear Attendance_Master.", _
              vbYesNo + vbCritical, "Final Confirmation") = vbNo Then Exit Sub

    CreateAutoBackup "before_golive_clear"
    Dim tbl As ListObject
    Dim wsM As Worksheet
    Set wsM = GetWorksheet(SH_MASTER)
    Set tbl = GetTable(SH_MASTER, TBL_MASTER)

    BeginFastMode "Clearing Attendance_Master..."
    If Not tbl.DataBodyRange Is Nothing Then
        tbl.DataBodyRange.Delete
    End If
    SetSetting CFG_LAST_SIG_CELL, ""
    SetSetting CFG_LAST_ID_CELL, ""
    RefreshDashboard
    EndFastMode

    MsgBox "Attendance_Master cleared! Backup saved inside your Backups folder.", vbInformation, "Ready for Go-Live"
End Sub
