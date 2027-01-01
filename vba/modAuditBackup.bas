Attribute VB_Name = "modAuditBackup"
Option Explicit

' =============================================================================
' Module: modAuditBackup
' Purpose: Company-grade audit trail, safe Void Session workflow (never
'          hard-deletes history!), rolling timestamped backups, and error log.
' =============================================================================

Public Sub VoidPastSession()
    Dim sID As String, reason As String
    Dim voidedCnt As Long

    If IsWorkbookReadOnly() Then
        MsgBox "File is open in Read-Only mode. Voiding is disabled until released.", vbExclamation, "Read-Only"
        Exit Sub
    End If

    sID = Trim$(InputBox("Enter the Session ID to mark as Voided (e.g. SES-2026-003):" & vbCrLf & _
                         "Note: Rows are kept for audit history and excluded from active KPIs & Dashboard.", _
                         "Void Past Session"))
    If sID = "" Then Exit Sub

    reason = Trim$(InputBox("Enter a brief reason for voiding '" & sID & "':", "Void Reason"))
    If reason = "" Then
        MsgBox "A reason is required to void a session.", vbExclamation, "Reason Required"
        Exit Sub
    End If

    If MsgBox("Mark ALL active rows for '" & UCase$(sID) & "' as VOIDED?" & vbCrLf & _
              "Reason: " & reason, vbYesNo + vbExclamation, "Confirm Void") = vbNo Then Exit Sub

    voidedCnt = VoidSessionCore(sID, reason)
    If voidedCnt > 0 Then
        MsgBox "Marked " & voidedCnt & " row(s) of " & UCase$(sID) & " as Voided." & vbCrLf & _
               "You can now re-enter the corrected session safely.", vbInformation, "Session Voided"
    Else
        MsgBox "No active rows were found for Session ID '" & sID & "'.", vbInformation, "Not Found"
    End If
End Sub

Public Function VoidSessionCore(sessionID As String, reason As String) As Long
    Dim tbl As ListObject
    Dim arr As Variant
    Dim r As Long, rMax As Long, cnt As Long
    Dim targetID As String, curStatus As String, curRem As String
    Dim stamp As String

    On Error GoTo ErrHandler
    VoidSessionCore = 0
    targetID = UCase$(Trim$(sessionID))
    If targetID = "" Then Exit Function

    BeginFastMode "Voiding session " & targetID & "..."
    Set tbl = GetTable(SH_MASTER, TBL_MASTER)
    If tbl.DataBodyRange Is Nothing Then
        EndFastMode
        Exit Function
    End If

    arr = tbl.DataBodyRange.Value2
    rMax = UBound(arr, 1)
    stamp = " [VOIDED by " & GetCurrentUser() & " on " & Format$(Now, "dd-mmm-yyyy hh:mm") & ": " & reason & "]"
    cnt = 0

    For r = 1 To rMax
        If UCase$(Trim$(CStr(arr(r, 1)))) = targetID Then
            curStatus = UCase$(Trim$(CStr(arr(r, 16))))
            If curStatus <> "VOIDED" Then
                arr(r, 16) = "Voided"
                curRem = Trim$(CStr(arr(r, 13)))
                arr(r, 13) = curRem & stamp
                cnt = cnt + 1
            End If
        End If
    Next r

    If cnt > 0 Then
        tbl.DataBodyRange.Value2 = arr
        RefreshDashboard
    End If

    VoidSessionCore = cnt
    EndFastMode
    Exit Function

ErrHandler:
    LogError "VoidSessionCore", Err.Number, Err.Description
    EndFastMode
    VoidSessionCore = 0
End Function

Public Sub BackupNowClick()
    Dim pathOut As String
    pathOut = CreateAutoBackup("manual")
    If pathOut <> "" Then
        MsgBox "Backup created successfully:" & vbCrLf & pathOut, vbInformation, "Backup Complete"
    Else
        MsgBox "Backup could not be created. Ensure the workbook is saved locally.", vbExclamation, "Backup Skipped"
    End If
End Sub

Public Function CreateAutoBackup(Optional tagLabel As String = "auto") As String
    Dim fso As Object
    Dim baseDir As String, bkupFolderName As String, bkupDir As String
    Dim maxKeep As Long, ext As String, bkupFile As String
    Dim safeTag As String

    On Error GoTo ErrHandler
    CreateAutoBackup = ""

    If ThisWorkbook.Path = "" Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")

    bkupFolderName = GetSetting(CFG_BACKUP_DIR_CELL, "Backups")
    If bkupFolderName = "" Then bkupFolderName = "Backups"
    bkupDir = ThisWorkbook.Path & "\" & bkupFolderName

    If Not fso.FolderExists(bkupDir) Then
        fso.CreateFolder bkupDir
    End If

    maxKeep = 20
    If IsNumeric(GetSetting(CFG_MAX_BACKUP_CELL, "20")) Then
        maxKeep = CLng(GetSetting(CFG_MAX_BACKUP_CELL, "20"))
        If maxKeep < 1 Then maxKeep = 1
    End If

    safeTag = Replace$(Replace$(tagLabel, " ", "_"), "-", "")
    ext = fso.GetExtensionName(ThisWorkbook.Name)
    bkupFile = bkupDir & "\Attendance_Backup_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & safeTag & "." & ext

    ThisWorkbook.SaveCopyAs bkupFile
    PruneOldBackups bkupDir, maxKeep

    CreateAutoBackup = bkupFile
    Exit Function

ErrHandler:
    LogError "CreateAutoBackup", Err.Number, Err.Description
    CreateAutoBackup = ""
End Function

Private Sub PruneOldBackups(bkupDir As String, maxKeep As Long)
    On Error Resume Next
    Dim fso As Object, folderObj As Object, fileObj As Object
    Dim filesArr() As String, datesArr() As Date
    Dim cnt As Long, i As Long, j As Long
    Dim tmpS As String, tmpD As Date

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folderObj = fso.GetFolder(bkupDir)
    cnt = folderObj.Files.Count
    If cnt <= maxKeep Then Exit Sub

    ReDim filesArr(1 To cnt)
    ReDim datesArr(1 To cnt)
    i = 0
    For Each fileObj In folderObj.Files
        If Left$(fileObj.Name, 18) = "Attendance_Backup_" Then
            i = i + 1
            filesArr(i) = fileObj.Path
            datesArr(i) = fileObj.DateLastModified
        End If
    Next fileObj
    cnt = i
    If cnt <= maxKeep Then Exit Sub

    ' Simple oldest-first sort
    For i = 1 To cnt - 1
        For j = i + 1 To cnt
            If datesArr(j) < datesArr(i) Then
                tmpD = datesArr(i): datesArr(i) = datesArr(j): datesArr(j) = tmpD
                tmpS = filesArr(i): filesArr(i) = filesArr(j): filesArr(j) = tmpS
            End If
        Next j
    Next i

    For i = 1 To (cnt - maxKeep)
        fso.DeleteFile filesArr(i), True
    Next i
    On Error GoTo 0
End Sub

Public Sub LogError(procName As String, errNum As Long, errDesc As String)
    On Error Resume Next
    If ThisWorkbook.Path = "" Then Exit Sub
    Dim ff As Integer
    ff = FreeFile
    Open ThisWorkbook.Path & "\error_log.txt" For Append As #ff
    Print #ff, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & GetCurrentUser() & " | " & _
               procName & " | Err " & errNum & ": " & errDesc
    Close #ff
    On Error GoTo 0
End Sub
