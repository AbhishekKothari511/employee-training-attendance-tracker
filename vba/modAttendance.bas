Attribute VB_Name = "modAttendance"
Option Explicit

' =============================================================================
' Module: modAttendance
' Purpose: Core daily operations scaled for a 500+ employee company:
'   - Unlimited dynamic Presenter & Attendee entry lists (zero fixed row cap)
'   - Fast auto-fill via modDataCache (in-memory array + Dictionary)
'   - Bulk attendee array add (adds 50, 200, or 500 staff in one write)
'   - Atomic bulk-array SaveAttendance into Excel Table tblMaster
'   - Unique sequence-safe Session ID generator (SES-YYYY-###)
'   - Separate Delivery / Presenter Min vs Attendee Min calculation
'   - Audit snapshot fields: Recorded By, Record Status, Source
'   - Fast KPI refresh for Attendance_Master (Unique Sessions & Employees)
' =============================================================================

Public Sub AddParticipantRow(roleName As String, empCode As String, Optional sourceLabel As String = "Manual")
    Dim codes(1 To 1) As String
    Dim added As Long
    Dim msg As String
    codes(1) = empCode
    AddParticipantsBulk roleName, codes, sourceLabel, added, msg
    If added = 0 And msg <> "" Then
        MsgBox msg, vbExclamation, "Cannot Add Employee"
    End If
End Sub

Public Sub AddParticipantsBulk(roleName As String, codesArr As Variant, sourceLabel As String, _
                               ByRef outAddedCount As Long, ByRef outSkipSummary As String)
    Dim wsEntry As Worksheet
    Dim colStart As Long, nextRow As Long, lr As Long, i As Long
    Dim existingDict As Object
    Dim eCode As String, eName As String, eDesig As String
    Dim eDept As String, eEmail As String, eStatus As String
    Dim buf() As Variant
    Dim srcBuf() As Variant
    Dim k As Long, lowerB As Long, upperB As Long
    Dim inactiveCnt As Long, unknownCnt As Long, dupCnt As Long
    Dim firstReason As String

    outAddedCount = 0
    outSkipSummary = ""
    If IsEmpty(codesArr) Then Exit Sub

    Set wsEntry = GetWorksheet(SH_ENTRY)
    EnsureCacheLoaded

    If UCase$(Trim$(roleName)) = "PRESENTER" Then
        colStart = PRES_COL_START
    Else
        colStart = ATT_COL_START
    End If

    ' Build dictionary of codes already in this role's list
    Set existingDict = CreateObject("Scripting.Dictionary")
    lr = GetLastDataRowInCol(wsEntry, colStart, ENTRY_HDR_ROW)
    If lr >= ENTRY_START_ROW Then
        For i = ENTRY_START_ROW To lr
            eCode = UCase$(Trim$(CStr(wsEntry.Cells(i, colStart).Value2)))
            If eCode <> "" And Not existingDict.Exists(eCode) Then
                existingDict.Add eCode, True
            End If
        Next i
    End If

    lowerB = LBound(codesArr)
    upperB = UBound(codesArr)
    ReDim buf(1 To (upperB - lowerB + 1), 1 To 5)
    ReDim srcBuf(1 To (upperB - lowerB + 1), 1 To 1)

    For i = lowerB To upperB
        Dim reqCode As String
        reqCode = UCase$(Trim$(CStr(codesArr(i))))
        If reqCode <> "" Then
            If Not LookupEmployeeByCode(reqCode, eCode, eName, eDesig, eDept, eEmail, eStatus) Then
                unknownCnt = unknownCnt + 1
                If firstReason = "" Then firstReason = "Unknown Emp Code: " & reqCode
            ElseIf UCase$(eStatus) <> "ACTIVE" Then
                inactiveCnt = inactiveCnt + 1
                If firstReason = "" Then firstReason = eName & " (" & eCode & ") is Inactive and cannot be added."
            ElseIf existingDict.Exists(eCode) Then
                dupCnt = dupCnt + 1
                If firstReason = "" Then firstReason = eName & " (" & eCode & ") is already in the " & roleName & " list."
            Else
                existingDict.Add eCode, True
                outAddedCount = outAddedCount + 1
                buf(outAddedCount, 1) = eCode
                buf(outAddedCount, 2) = eName
                buf(outAddedCount, 3) = eDesig
                buf(outAddedCount, 4) = eDept
                buf(outAddedCount, 5) = eStatus
                srcBuf(outAddedCount, 1) = sourceLabel
            End If
        End If
    Next i

    If outAddedCount > 0 Then
        BeginFastMode "Adding " & outAddedCount & " " & roleName & "(s)..."
        nextRow = lr + 1
        Dim outTrim() As Variant
        Dim srcTrim() As Variant
        Dim c As Long
        ReDim outTrim(1 To outAddedCount, 1 To 5)
        ReDim srcTrim(1 To outAddedCount, 1 To 1)
        For k = 1 To outAddedCount
            For c = 1 To 5
                outTrim(k, c) = buf(k, c)
            Next c
            srcTrim(k, 1) = srcBuf(k, 1)
        Next k

        With wsEntry.Range(wsEntry.Cells(nextRow, colStart), wsEntry.Cells(nextRow + outAddedCount - 1, colStart + 4))
            .Value2 = outTrim
            .Font.Name = "Calibri"
            .Font.Size = 10
            .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(203, 213, 225)
        End With
        If colStart = ATT_COL_START Then
            With wsEntry.Range(wsEntry.Cells(nextRow, ATT_SOURCE_COL), wsEntry.Cells(nextRow + outAddedCount - 1, ATT_SOURCE_COL))
                .Value2 = srcTrim
                .Font.Name = "Calibri"
                .Font.Size = 8
                .Font.Color = RGB(148, 163, 184)
                .VerticalAlignment = xlCenter
            End With
        End If
        wsEntry.Rows(nextRow & ":" & (nextRow + outAddedCount - 1)).RowHeight = 20
        UpdateEntryHeaders
        EndFastMode
    End If

    If (unknownCnt + inactiveCnt + dupCnt) = 1 Then
        outSkipSummary = firstReason
    ElseIf (unknownCnt + inactiveCnt + dupCnt) > 1 Then
        outSkipSummary = "Skipped -> Duplicates: " & dupCnt & ", Inactive: " & inactiveCnt & ", Unknown: " & unknownCnt
    End If
End Sub

Public Sub RemoveSelectedPresenter()
    RemoveSelectedFromList PRES_COL_START, "Presenter"
End Sub

Public Sub RemoveSelectedAttendee()
    RemoveSelectedFromList ATT_COL_START, "Attendee"
End Sub

Private Sub RemoveSelectedFromList(colStart As Long, roleLabel As String)
    Dim wsEntry As Worksheet
    Dim selRow As Long, lr As Long, rowCnt As Long
    Dim remainArr As Variant

    Set wsEntry = GetWorksheet(SH_ENTRY)
    If ActiveSheet.Name <> SH_ENTRY Then
        wsEntry.Activate
        MsgBox "Click a row in the " & roleLabel & " list first, then click Remove.", vbInformation, "Select Row"
        Exit Sub
    End If

    selRow = ActiveCell.Row
    lr = GetLastDataRowInCol(wsEntry, colStart, ENTRY_HDR_ROW)
    If selRow < ENTRY_START_ROW Or selRow > lr Or _
       ActiveCell.Column < colStart Or ActiveCell.Column > colStart + 4 Then
        MsgBox "Please click on the " & roleLabel & " row you want to remove.", vbInformation, "Select " & roleLabel
        Exit Sub
    End If

    BeginFastMode
    If selRow < lr Then
        rowCnt = lr - selRow
        remainArr = wsEntry.Range(wsEntry.Cells(selRow + 1, colStart), wsEntry.Cells(lr, colStart + 4)).Value2
        wsEntry.Range(wsEntry.Cells(selRow, colStart), wsEntry.Cells(lr - 1, colStart + 4)).Value2 = remainArr
        If colStart = ATT_COL_START Then
            wsEntry.Range(wsEntry.Cells(selRow, ATT_SOURCE_COL), wsEntry.Cells(lr - 1, ATT_SOURCE_COL)).Value2 = _
                wsEntry.Range(wsEntry.Cells(selRow + 1, ATT_SOURCE_COL), wsEntry.Cells(lr, ATT_SOURCE_COL)).Value2
        End If
    End If

    wsEntry.Range(wsEntry.Cells(lr, colStart), wsEntry.Cells(lr, colStart + 4)).Clear
    If colStart = ATT_COL_START Then
        wsEntry.Cells(lr, ATT_SOURCE_COL).Clear
    End If

    UpdateEntryHeaders
    EndFastMode
End Sub

Public Sub UpdateEntryHeaders()
    Dim wsEntry As Worksheet
    Dim pLast As Long, aLast As Long, pCnt As Long, aCnt As Long

    Set wsEntry = GetWorksheet(SH_ENTRY)
    pLast = GetLastDataRowInCol(wsEntry, PRES_COL_START, ENTRY_HDR_ROW)
    aLast = GetLastDataRowInCol(wsEntry, ATT_COL_START, ENTRY_HDR_ROW)
    pCnt = IIf(pLast >= ENTRY_START_ROW, pLast - ENTRY_HDR_ROW, 0)
    aCnt = IIf(aLast >= ENTRY_START_ROW, aLast - ENTRY_HDR_ROW, 0)

    wsEntry.Range("A14").Value2 = "  PRESENTERS  (" & pCnt & " added - no limit)"
    wsEntry.Range("G14").Value2 = "  ATTENDEES  (" & aCnt & " added - no limit)"
End Sub

Public Function GenerateNextSessionID(sessYear As Long) As String
    Dim tbl As ListObject
    Dim arr As Variant
    Dim prefix As String, sID As String, numPart As String
    Dim i As Long, maxNum As Long, curNum As Long

    prefix = GetSessionPrefix() & "-" & CStr(sessYear) & "-"
    maxNum = 0

    Set tbl = GetTable(SH_MASTER, TBL_MASTER)
    If Not tbl.DataBodyRange Is Nothing Then
        arr = tbl.DataBodyRange.Columns(1).Value2
        If IsArray(arr) Then
            For i = 1 To UBound(arr, 1)
                sID = UCase$(Trim$(CStr(arr(i, 1))))
                If Left$(sID, Len(prefix)) = prefix Then
                    numPart = Mid$(sID, Len(prefix) + 1)
                    If IsNumeric(numPart) Then
                        curNum = CLng(numPart)
                        If curNum > maxNum Then maxNum = curNum
                    End If
                End If
            Next i
        Else
            sID = UCase$(Trim$(CStr(arr)))
            If Left$(sID, Len(prefix)) = prefix Then
                numPart = Mid$(sID, Len(prefix) + 1)
                If IsNumeric(numPart) Then maxNum = CLng(numPart)
            End If
        End If
    End If

    GenerateNextSessionID = prefix & Format$(maxNum + 1, "000")
End Function

Public Sub SaveAttendance()
    Dim wsEntry As Worksheet, wsMaster As Worksheet
    Dim tblMaster As ListObject
    Dim topic As String, trainType As String, sessCat As String, remarks As String
    Dim sessDate As Date, totalMins As Long
    Dim presCodes() As String, attCodes() As String, attSources() As String
    Dim presCount As Long, attCount As Long, totalRows As Long
    Dim dupDict As Object
    Dim errMsg As String, conflictMsg As String
    Dim sig As String, lastSig As String
    Dim sessionID As String, recordedAt As Date, recordedBy As String
    Dim outArr() As Variant
    Dim rIdx As Long, k As Long
    Dim eCode As String, eName As String, eDesig As String
    Dim eDept As String, eEmail As String, eStatus As String
    Dim startRow As Long, endRow As Long, newTableLastRow As Long
    Dim prevShowTotals As Boolean

    On Error GoTo ErrHandler

    ' 1. Shared-drive / Read-Only lock guard
    If IsWorkbookReadOnly() Then
        MsgBox "This workbook is currently open in Read-Only mode (another user may have it open)." & vbCrLf & _
               "Saving is disabled to prevent losing records. Please close and reopen when available.", _
               vbExclamation, "File Locked (Read-Only)"
        Exit Sub
    End If

    Set wsEntry = GetWorksheet(SH_ENTRY)
    Set wsMaster = GetWorksheet(SH_MASTER)
    Set tblMaster = GetTable(SH_MASTER, TBL_MASTER)

    ' 2. Validate session header
    If Not ValidateSessionHeader(wsEntry, topic, sessDate, totalMins, trainType, sessCat, remarks, errMsg) Then
        MsgBox errMsg, vbExclamation, "Session Validation Failed"
        Exit Sub
    End If

    ' 3. Validate all presenters & attendees
    If Not ValidateParticipantLists(wsEntry, presCodes, presCount, attCodes, attSources, attCount, dupDict, errMsg) Then
        MsgBox errMsg, vbExclamation, "Participant Validation Failed"
        Exit Sub
    End If

    ' 4. Prevent accidental double-save (signature check)
    sig = BuildSessionSignature(topic, sessDate, totalMins, trainType, sessCat, presCodes, presCount, attCodes, attCount)
    lastSig = GetSetting(CFG_LAST_SIG_CELL, "")
    If sig = lastSig And lastSig <> "" Then
        MsgBox "This exact session was already saved (Session ID: " & GetSetting(CFG_LAST_ID_CELL, "") & ")." & vbCrLf & _
               "No duplicate entries were created." & vbCrLf & vbCrLf & _
               "Click 'Clear Form' to start recording a new session.", vbInformation, "Duplicate Save Prevented"
        Exit Sub
    End If

    ' 5. Prevent duplicate Topic + Date + Emp Code + Role already inside Attendance_Master
    If FindExistingMasterConflict(topic, sessDate, dupDict, conflictMsg) Then
        MsgBox conflictMsg, vbExclamation, "Already Saved in Master"
        Exit Sub
    End If

    ' 6. Build single bulk output array in memory (17 columns: 14 approved + 3 audit)
    totalRows = presCount + attCount
    ReDim outArr(1 To totalRows, 1 To 17)
    sessionID = GenerateNextSessionID(Year(sessDate))
    recordedAt = Now
    recordedBy = GetCurrentUser()
    rIdx = 0

    For k = 1 To presCount
        LookupEmployeeByCode presCodes(k), eCode, eName, eDesig, eDept, eEmail, eStatus
        rIdx = rIdx + 1
        outArr(rIdx, 1) = sessionID
        outArr(rIdx, 2) = eCode
        outArr(rIdx, 3) = eName
        outArr(rIdx, 4) = eDesig
        outArr(rIdx, 5) = eDept
        outArr(rIdx, 6) = topic
        outArr(rIdx, 7) = sessDate
        outArr(rIdx, 8) = trainType
        outArr(rIdx, 9) = sessCat
        outArr(rIdx, 10) = "Presenter"
        outArr(rIdx, 11) = totalMins
        outArr(rIdx, 12) = 0
        outArr(rIdx, 13) = remarks
        outArr(rIdx, 14) = recordedAt
        outArr(rIdx, 15) = recordedBy
        outArr(rIdx, 16) = "Active"
        outArr(rIdx, 17) = "Manual"
    Next k

    For k = 1 To attCount
        LookupEmployeeByCode attCodes(k), eCode, eName, eDesig, eDept, eEmail, eStatus
        rIdx = rIdx + 1
        outArr(rIdx, 1) = sessionID
        outArr(rIdx, 2) = eCode
        outArr(rIdx, 3) = eName
        outArr(rIdx, 4) = eDesig
        outArr(rIdx, 5) = eDept
        outArr(rIdx, 6) = topic
        outArr(rIdx, 7) = sessDate
        outArr(rIdx, 8) = trainType
        outArr(rIdx, 9) = sessCat
        outArr(rIdx, 10) = "Attendee"
        outArr(rIdx, 11) = 0
        outArr(rIdx, 12) = totalMins
        outArr(rIdx, 13) = remarks
        outArr(rIdx, 14) = recordedAt
        outArr(rIdx, 15) = recordedBy
        outArr(rIdx, 16) = "Active"
        outArr(rIdx, 17) = attSources(k)
    Next k

    ' 7. Atomic bulk write into tblMaster (temporarily toggle Totals row off so it shifts down cleanly!)
    BeginFastMode "Saving " & totalRows & " attendance rows..."

    If tblMaster.ShowAutoFilter Then
        If wsMaster.FilterMode Then wsMaster.ShowAllData
    End If

    prevShowTotals = tblMaster.ShowTotals
    tblMaster.ShowTotals = False

    startRow = tblMaster.Range.Row + tblMaster.Range.Rows.Count
    endRow = startRow + totalRows - 1
    wsMaster.Range(wsMaster.Cells(startRow, 1), wsMaster.Cells(endRow, 17)).Value2 = outArr

    ' Format new rows cleanly in bulk (Conditional Formatting handles all badges automatically!)
    With wsMaster.Range(wsMaster.Cells(startRow, 1), wsMaster.Cells(endRow, 17))
        .Font.Name = "Calibri"
        .Font.Size = 10
        .VerticalAlignment = xlCenter
    End With
    wsMaster.Range(wsMaster.Cells(startRow, 1), wsMaster.Cells(endRow, 2)).Font.Bold = True
    wsMaster.Range(wsMaster.Cells(startRow, 7), wsMaster.Cells(endRow, 7)).NumberFormat = "dd-mmm-yyyy"
    wsMaster.Range(wsMaster.Cells(startRow, 8), wsMaster.Cells(endRow, 10)).HorizontalAlignment = xlCenter
    wsMaster.Range(wsMaster.Cells(startRow, 11), wsMaster.Cells(endRow, 12)).NumberFormat = "#,##0"
    wsMaster.Range(wsMaster.Cells(startRow, 11), wsMaster.Cells(endRow, 12)).HorizontalAlignment = xlRight
    wsMaster.Range(wsMaster.Cells(startRow, 14), wsMaster.Cells(endRow, 14)).NumberFormat = "dd-mmm-yyyy hh:mm"
    wsMaster.Range(wsMaster.Cells(startRow, 15), wsMaster.Cells(endRow, 17)).Font.Color = RGB(100, 116, 139)
    wsMaster.Range(wsMaster.Cells(startRow, 15), wsMaster.Cells(endRow, 17)).Font.Size = 9
    wsMaster.Range(wsMaster.Cells(startRow, 16), wsMaster.Cells(endRow, 17)).HorizontalAlignment = xlCenter
    wsMaster.Rows(startRow & ":" & endRow).RowHeight = 20

    ' Resize tblMaster & restore Totals row
    newTableLastRow = endRow
    tblMaster.Resize wsMaster.Range(wsMaster.Cells(tblMaster.HeaderRowRange.Row, 1), wsMaster.Cells(newTableLastRow, 17))
    If prevShowTotals Then
        tblMaster.ShowTotals = True
        tblMaster.ListColumns("Delivery / Presenter Min").TotalsCalculation = xlTotalsCalculationSum
        tblMaster.ListColumns("Attendee Min").TotalsCalculation = xlTotalsCalculationSum
        tblMaster.TotalsRowRange.Cells(1, 10).Value2 = "Total Min:"
        tblMaster.TotalsRowRange.Interior.Color = RGB(241, 245, 249)
        tblMaster.TotalsRowRange.Font.Bold = True
    End If

    ' Record last-saved signature & ID in Config
    SetSetting CFG_LAST_SIG_CELL, sig
    SetSetting CFG_LAST_ID_CELL, sessionID

    ' Refresh fast KPI totals on Attendance_Master & Dashboard
    RefreshDashboard
    If IsAutoBackupEnabled() Then
        CreateAutoBackup "save_" & sessionID
    End If
    EndFastMode
    Application.Calculate

    MsgBox "Attendance saved successfully!" & vbCrLf & vbCrLf & _
           "Session ID: " & sessionID & vbCrLf & _
           "Topic: " & topic & vbCrLf & _
           "Type / Category: " & trainType & "  |  " & sessCat & vbCrLf & _
           "Duration: " & totalMins & " mins" & vbCrLf & _
           "Saved: " & presCount & " Presenter(s) + " & attCount & " Attendee(s)  (" & totalRows & " rows)", _
           vbInformation, "Saved - " & sessionID

    If MsgBox("Clear the form now to record another session?", vbYesNo + vbQuestion, "Next Session") = vbYes Then
        ClearEntryForm True
    End If
    Exit Sub

ErrHandler:
    EndFastMode
    MsgBox "Could not save attendance: " & Err.Description, vbCritical, "Save Error"
End Sub

Public Sub RefreshUniqueMasterKPIs()
    Dim tbl As ListObject
    Dim wsMaster As Worksheet, wsDash As Worksheet
    Dim arr As Variant, i As Long
    Dim dSess As Object, dEmp As Object
    Dim sID As String, eCode As String, recStatus As String

    Set wsMaster = GetWorksheet(SH_MASTER)
    Set wsDash = GetWorksheet(SH_DASH)
    Set tbl = GetTable(SH_MASTER, TBL_MASTER)
    Set dSess = CreateObject("Scripting.Dictionary")
    Set dEmp = CreateObject("Scripting.Dictionary")

    If Not tbl.DataBodyRange Is Nothing Then
        arr = tbl.DataBodyRange.Value2
        For i = 1 To UBound(arr, 1)
            recStatus = UCase$(Trim$(CStr(arr(i, 16))))
            If recStatus <> "VOIDED" Then
                sID = Trim$(CStr(arr(i, 1)))
                eCode = UCase$(Trim$(CStr(arr(i, 2))))
                If sID <> "" And Not dSess.Exists(sID) Then dSess.Add sID, True
                If eCode <> "" And Not dEmp.Exists(eCode) Then dEmp.Add eCode, True
            End If
        Next i
    End If

    wsMaster.Range("A5").Value2 = dSess.Count
    wsMaster.Range("G5").Value2 = dEmp.Count
    wsDash.Range("A6").Value2 = dSess.Count
    wsDash.Range("E6").Value2 = dEmp.Count
End Sub

Public Sub ClearEntryForm(Optional skipConfirm As Boolean = False)
    Dim wsEntry As Worksheet
    Dim pLast As Long, aLast As Long

    Set wsEntry = GetWorksheet(SH_ENTRY)
    If Not skipConfirm Then
        If MsgBox("Clear all session fields and participant lists?", vbYesNo + vbQuestion, "Clear Form") = vbNo Then Exit Sub
    End If

    BeginFastMode
    wsEntry.Range(CELL_TOPIC).ClearContents
    wsEntry.Range(CELL_DATE).Value = Date
    wsEntry.Range(CELL_HOURS).Value2 = 1
    wsEntry.Range(CELL_MINS).Value2 = 0
    wsEntry.Range(CELL_TYPE).Value2 = "Internal"
    wsEntry.Range(CELL_CAT).Value2 = "Training Session"
    wsEntry.Range(CELL_REMARKS).ClearContents
    SetSetting CFG_LAST_SIG_CELL, ""

    pLast = GetLastDataRowInCol(wsEntry, PRES_COL_START, ENTRY_HDR_ROW)
    If pLast >= ENTRY_START_ROW Then
        wsEntry.Range(wsEntry.Cells(ENTRY_START_ROW, PRES_COL_START), wsEntry.Cells(pLast, PRES_COL_START + 4)).Clear
    End If

    aLast = GetLastDataRowInCol(wsEntry, ATT_COL_START, ENTRY_HDR_ROW)
    If aLast >= ENTRY_START_ROW Then
        wsEntry.Range(wsEntry.Cells(ENTRY_START_ROW, ATT_COL_START), wsEntry.Cells(aLast, ATT_SOURCE_COL)).Clear
    End If

    UpdateEntryHeaders
    EndFastMode
End Sub

' Navigation Helpers
Public Sub GoToDashboard()
    RefreshUniqueMasterKPIs
    GetWorksheet(SH_DASH).Activate
End Sub

Public Sub GoToEntrySheet()
    UpdateReadOnlyBanner
    GetWorksheet(SH_ENTRY).Activate
End Sub

Public Sub GoToMasterSheet()
    RefreshUniqueMasterKPIs
    GetWorksheet(SH_MASTER).Activate
End Sub

Public Sub GoToEmployeeMaster()
    GetWorksheet(SH_EMP).Activate
End Sub

' Day 2 Smoke Test (callable from Immediate Window or PowerShell COM!)
Public Function RunDay2SmokeTest() As String
    Dim t0 As Double
    Dim eCode As String, eName As String, eDesig As String
    Dim eDept As String, eEmail As String, eStatus As String
    Dim found As Boolean, nextID As String

    t0 = Timer
    LoadEmployeeCache True
    found = LookupEmployeeByCode("EMP1018", eCode, eName, eDesig, eDept, eEmail, eStatus)
    nextID = GenerateNextSessionID(2026)

    RunDay2SmokeTest = "TotalEmp=" & GetTotalEmployeeCount() & _
                       "|ActiveEmp=" & GetActiveEmployeeCount() & _
                       "|RohitMatches=" & GetNameMatchCount("Rohit Sharma") & _
                       "|EMP1018Found=" & found & "(" & eName & "," & eDept & ")" & _
                       "|NextSessionID=" & nextID & _
                       "|CacheMs=" & Format$((Timer - t0) * 1000, "0.0")
End Function
