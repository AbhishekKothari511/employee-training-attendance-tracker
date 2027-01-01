Attribute VB_Name = "modBulkImport"
Option Explicit

' =============================================================================
' Module: modBulkImport
' Purpose: Day 3 productivity tools scaled for a 500+ employee company:
'   1. Live-search multi-select Employee Picker launcher (Presenters/Attendees)
'   2. Bulk Paste / CSV import with safe classification (never guesses dup names)
'   3. Quick Add whole Department or All Active (townhall mode)
'   4. HR Employee Master Sync (add joiners, update promotions, deactivate exits)
' =============================================================================

Public gPickerRole As String

Public Sub OpenPresenterPicker()
    gPickerRole = "Presenter"
    frmEmployeePicker.Show
End Sub

Public Sub OpenAttendeePicker()
    gPickerRole = "Attendee"
    frmEmployeePicker.Show
End Sub

Public Sub OpenBulkPasteDialog()
    frmBulkPaste.Show
End Sub

Public Sub OpenQuickAddDepartment()
    frmDeptAdd.Show
End Sub

' Smart parser for Emp Codes, Emails, or Unique Names (supports CSV/TSV/newlines)
' REFUSES to guess ambiguous duplicate names (e.g., Rohit Sharma x3)!
Public Sub ParseAndClassifyBulkInput(rawText As String, _
                                     ByRef outMatchedCodes() As String, _
                                     ByRef outMatchedCount As Long, _
                                     ByRef outReport As String)
    Dim lines() As String
    Dim i As Long, j As Long
    Dim lineStr As String, tokens() As String, tok As String
    Dim cleanTok As String
    Dim eCode As String, eName As String, eDesig As String
    Dim eDept As String, eEmail As String, eStatus As String
    Dim seenMatched As Object
    Dim dupCnt As Long, inactCnt As Long, ambigCnt As Long, unkCnt As Long
    Dim ambigList As String, unkList As String, inactList As String
    Dim matchCount As Long, resolved As String
    Dim normalized As String
    Dim tmpMatched() As String
    Dim maxCap As Long

    EnsureCacheLoaded
    Set seenMatched = CreateObject("Scripting.Dictionary")
    outMatchedCount = 0
    dupCnt = 0: inactCnt = 0: ambigCnt = 0: unkCnt = 0
    ambigList = "": unkList = "": inactList = ""

    normalized = Replace$(rawText, vbCrLf, vbLf)
    normalized = Replace$(normalized, vbCr, vbLf)
    If Trim$(normalized) = "" Then
        outReport = "Nothing to check. Paste Emp Codes, emails, or load a CSV file."
        Exit Sub
    End If

    lines = Split(normalized, vbLf)
    maxCap = (UBound(lines) - LBound(lines) + 1) * 6 + 10
    ReDim tmpMatched(1 To maxCap)

    For i = LBound(lines) To UBound(lines)
        lineStr = Trim$(lines(i))
        If lineStr <> "" Then
            ' Skip common CSV header rows
            Dim lowLine As String
            lowLine = LCase$(lineStr)
            If (InStr(1, lowLine, "emp code", vbBinaryCompare) > 0 Or _
                InStr(1, lowLine, "employee id", vbBinaryCompare) > 0 Or _
                InStr(1, lowLine, "full name", vbBinaryCompare) > 0) And _
                InStr(1, lowLine, "emp1", vbBinaryCompare) = 0 Then
                GoTo NextLine
            End If

            ' Split line on tab, comma, or semicolon
            lineStr = Replace$(lineStr, vbTab, ",")
            lineStr = Replace$(lineStr, ";", ",")
            tokens = Split(lineStr, ",")

            ' Try to find the best identifier in this line (Code first, then Email, then Name)
            Dim foundInLine As Boolean
            foundInLine = False

            For j = LBound(tokens) To UBound(tokens)
                tok = Trim$(Replace$(tokens(j), """", ""))
                If tok <> "" Then
                    cleanTok = tok
                    ' Priority 1: Exact Emp Code
                    If LookupEmployeeByCode(cleanTok, eCode, eName, eDesig, eDept, eEmail, eStatus) Then
                        ClassifyResolvedEmployee eCode, eName, eStatus, seenMatched, tmpMatched, _
                                                 outMatchedCount, dupCnt, inactCnt, inactList
                        foundInLine = True
                        ' If user pasted multiple Emp Codes on ONE line (e.g. "EMP1001, EMP1002"), keep scanning!
                    ' Priority 2: Exact Email
                    ElseIf InStr(1, cleanTok, "@", vbBinaryCompare) > 0 Then
                        If LookupEmployeeByEmail(cleanTok, resolved) Then
                            LookupEmployeeByCode resolved, eCode, eName, eDesig, eDept, eEmail, eStatus
                            ClassifyResolvedEmployee eCode, eName, eStatus, seenMatched, tmpMatched, _
                                                     outMatchedCount, dupCnt, inactCnt, inactList
                            foundInLine = True
                        End If
                    End If
                End If
            Next j

            ' Priority 3: If no Code/Email matched on the line, try exact Name (single token or full line)
            If Not foundInLine Then
                Dim cand As String
                Dim handledName As Boolean
                handledName = False

                For j = LBound(tokens) To UBound(tokens)
                    cand = Trim$(Replace$(tokens(j), """", ""))
                    If cand <> "" Then
                        resolved = ResolveUniqueEmpCodeByName(cand, matchCount)
                        If matchCount = 1 Then
                            LookupEmployeeByCode resolved, eCode, eName, eDesig, eDept, eEmail, eStatus
                            ClassifyResolvedEmployee eCode, eName, eStatus, seenMatched, tmpMatched, _
                                                     outMatchedCount, dupCnt, inactCnt, inactList
                            handledName = True
                            Exit For
                        ElseIf matchCount > 1 Then
                            ambigCnt = ambigCnt + 1
                            If Len(ambigList) < 260 Then ambigList = ambigList & "  - " & cand & " (" & matchCount & " matches - use Emp Code)" & vbCrLf
                            handledName = True
                            Exit For
                        End If
                    End If
                Next j

                If Not handledName Then
                    Dim unkSample As String
                    unkSample = Trim$(Replace$(tokens(LBound(tokens)), """", ""))
                    If unkSample <> "" Then
                        unkCnt = unkCnt + 1
                        If Len(unkList) < 260 Then unkList = unkList & "  - " & unkSample & vbCrLf
                    End If
                End If
            End If
        End If
NextLine:
    Next i

    If outMatchedCount > 0 Then
        ReDim outMatchedCodes(1 To outMatchedCount)
        For i = 1 To outMatchedCount
            outMatchedCodes(i) = tmpMatched(i)
        Next i
    End If

    outReport = "MATCH PREVIEW SUMMARY" & vbCrLf & _
                "-------------------------------" & vbCrLf & _
                "Matched (Active): " & outMatchedCount & vbCrLf & _
                "Duplicates skipped: " & dupCnt & vbCrLf & _
                "Inactive (blocked): " & inactCnt & vbCrLf & _
                "Ambiguous names: " & ambigCnt & vbCrLf & _
                "Unknown entries: " & unkCnt & vbCrLf

    If ambigList <> "" Then
        outReport = outReport & vbCrLf & "Ambiguous (please use Emp Code):" & vbCrLf & ambigList
    End If
    If inactList <> "" Then
        outReport = outReport & vbCrLf & "Inactive (blocked):" & vbCrLf & inactList
    End If
    If unkList <> "" Then
        outReport = outReport & vbCrLf & "Unknown:" & vbCrLf & unkList
    End If
End Sub

Private Sub ClassifyResolvedEmployee(eCode As String, eName As String, eStatus As String, _
                                     seenMatched As Object, tmpMatched() As String, _
                                     ByRef outMatchedCount As Long, ByRef dupCnt As Long, _
                                     ByRef inactCnt As Long, ByRef inactList As String)
    If UCase$(eStatus) <> "ACTIVE" Then
        inactCnt = inactCnt + 1
        If Len(inactList) < 260 Then inactList = inactList & "  - " & eCode & " (" & eName & ")" & vbCrLf
    ElseIf seenMatched.Exists(eCode) Then
        dupCnt = dupCnt + 1
    Else
        seenMatched.Add eCode, True
        outMatchedCount = outMatchedCount + 1
        If outMatchedCount > UBound(tmpMatched) Then
            ReDim Preserve tmpMatched(1 To UBound(tmpMatched) + 200)
        End If
        tmpMatched(outMatchedCount) = eCode
    End If
End Sub

' =============================================================================
' HR Employee Master Sync (Adds Joiners, Updates Changes, Deactivates Exits)
' Never deletes existing employee rows so historical logs remain traceable.
' =============================================================================
Public Sub SyncEmployeeMasterFromFile()
    Dim fPath As Variant
    Dim deactMissing As Boolean
    Dim summary As String

    If IsWorkbookReadOnly() Then
        MsgBox "File is open in Read-Only mode. HR Sync is disabled until released.", vbExclamation, "Read-Only"
        Exit Sub
    End If

    fPath = Application.GetOpenFilename( _
        FileFilter:="HR Export Files (*.xlsx;*.csv),*.xlsx;*.csv", _
        Title:="Select Updated HR Employee Master Export")
    If VarType(fPath) = vbBoolean And fPath = False Then Exit Sub

    deactMissing = (MsgBox("If an employee currently in Employee_Master is MISSING from this HR file," & vbCrLf & _
                           "should they be marked 'Inactive' (never deleted)?", _
                           vbYesNo + vbQuestion, "Handle Exits") = vbYes)

    summary = SyncEmployeeMasterCore(CStr(fPath), deactMissing)
    MsgBox summary, vbInformation, "HR Sync Complete"
End Sub

Public Function SyncEmployeeMasterCore(filePath As String, deactivateMissing As Boolean) As String
    Dim wbSrc As Workbook, wsSrc As Worksheet
    Dim tblEmp As ListObject
    Dim wsEmp As Worksheet
    Dim srcArr As Variant, empArr As Variant
    Dim srcLastRow As Long, srcLastCol As Long
    Dim cCode As Long, cName As Long, cDesig As Long, cDept As Long, cEmail As Long, cStatus As Long
    Dim i As Long, c As Long, hdrVal As String
    Dim existingIdx As Object, seenInFile As Object
    Dim addedCnt As Long, updatedCnt As Long, deactCnt As Long
    Dim sCode As String, sName As String, sDesig As String
    Dim sDept As String, sEmail As String, sStatus As String
    Dim curRows As Long, rIdx As Long
    Dim newBuf() As Variant

    On Error GoTo ErrHandler
    BeginFastMode "Syncing Employee_Master from HR file..."

    Set wbSrc = Workbooks.Open(Filename:=filePath, ReadOnly:=True)
    Set wsSrc = wbSrc.Worksheets(1)
    srcLastRow = wsSrc.Cells(wsSrc.Rows.Count, 1).End(xlUp).Row
    srcLastCol = wsSrc.Cells(1, wsSrc.Columns.Count).End(xlToLeft).Column
    If srcLastRow < 2 Then
        wbSrc.Close SaveChanges:=False
        EndFastMode
        SyncEmployeeMasterCore = "HR file appears empty (no data rows found)."
        Exit Function
    End If

    srcArr = wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(srcLastRow, srcLastCol)).Value2
    wbSrc.Close SaveChanges:=False

    ' Flexible header detection
    For c = 1 To srcLastCol
        hdrVal = LCase$(Trim$(CStr(srcArr(1, c))))
        If InStr(hdrVal, "code") > 0 Or hdrVal = "emp id" Or hdrVal = "employee id" Then
            cCode = c
        ElseIf InStr(hdrVal, "name") > 0 Then
            cName = c
        ElseIf InStr(hdrVal, "desig") > 0 Or InStr(hdrVal, "title") > 0 Or InStr(hdrVal, "role") > 0 Then
            cDesig = c
        ElseIf InStr(hdrVal, "dept") > 0 Or InStr(hdrVal, "depart") > 0 Then
            cDept = c
        ElseIf InStr(hdrVal, "mail") > 0 Then
            cEmail = c
        ElseIf InStr(hdrVal, "stat") > 0 Then
            cStatus = c
        End If
    Next c

    If cCode = 0 Or cName = 0 Then
        EndFastMode
        SyncEmployeeMasterCore = "HR Sync cancelled: File must have at least 'Emp Code' and 'Emp Name' headers in Row 1."
        Exit Function
    End If

    Set wsEmp = GetWorksheet(SH_EMP)
    Set tblEmp = GetTable(SH_EMP, TBL_EMP)
    Set existingIdx = CreateObject("Scripting.Dictionary")
    Set seenInFile = CreateObject("Scripting.Dictionary")

    If Not tblEmp.DataBodyRange Is Nothing Then
        empArr = tblEmp.DataBodyRange.Value2
        curRows = UBound(empArr, 1)
        For i = 1 To curRows
            sCode = UCase$(Trim$(CStr(empArr(i, 1))))
            If sCode <> "" And Not existingIdx.Exists(sCode) Then existingIdx.Add sCode, i
        Next i
    Else
        curRows = 0
    End If

    ReDim newBuf(1 To srcLastRow, 1 To 6)
    addedCnt = 0: updatedCnt = 0: deactCnt = 0

    For i = 2 To srcLastRow
        sCode = UCase$(Trim$(CStr(srcArr(i, cCode))))
        If sCode <> "" Then
            sName = Trim$(CStr(srcArr(i, cName)))
            sDesig = IIf(cDesig > 0, Trim$(CStr(srcArr(i, cDesig))), "")
            sDept = IIf(cDept > 0, Trim$(CStr(srcArr(i, cDept))), "")
            sEmail = IIf(cEmail > 0, LCase$(Trim$(CStr(srcArr(i, cEmail)))), "")
            If cStatus > 0 And Trim$(CStr(srcArr(i, cStatus))) <> "" Then
                sStatus = IIf(UCase$(Trim$(CStr(srcArr(i, cStatus)))) = "INACTIVE", "Inactive", "Active")
            Else
                sStatus = "Active"
            End If

            seenInFile(sCode) = True
            If existingIdx.Exists(sCode) Then
                rIdx = CLng(existingIdx(sCode))
                Dim changed As Boolean
                changed = False
                If Trim$(CStr(empArr(rIdx, 2))) <> sName And sName <> "" Then empArr(rIdx, 2) = sName: changed = True
                If cDesig > 0 And Trim$(CStr(empArr(rIdx, 3))) <> sDesig Then empArr(rIdx, 3) = sDesig: changed = True
                If cDept > 0 And Trim$(CStr(empArr(rIdx, 4))) <> sDept Then empArr(rIdx, 4) = sDept: changed = True
                If cEmail > 0 And LCase$(Trim$(CStr(empArr(rIdx, 5)))) <> sEmail Then empArr(rIdx, 5) = sEmail: changed = True
                If Trim$(CStr(empArr(rIdx, 6))) <> sStatus Then empArr(rIdx, 6) = sStatus: changed = True
                If changed Then updatedCnt = updatedCnt + 1
            Else
                addedCnt = addedCnt + 1
                newBuf(addedCnt, 1) = sCode
                newBuf(addedCnt, 2) = sName
                newBuf(addedCnt, 3) = sDesig
                newBuf(addedCnt, 4) = sDept
                newBuf(addedCnt, 5) = sEmail
                newBuf(addedCnt, 6) = sStatus
            End If
        End If
    Next i

    If deactivateMissing And curRows > 0 Then
        For i = 1 To curRows
            sCode = UCase$(Trim$(CStr(empArr(i, 1))))
            If sCode <> "" And Not seenInFile.Exists(sCode) Then
                If UCase$(Trim$(CStr(empArr(i, 6)))) = "ACTIVE" Then
                    empArr(i, 6) = "Inactive"
                    deactCnt = deactCnt + 1
                End If
            End If
        Next i
    End If

    ' Write updated existing rows back in bulk
    If curRows > 0 Then
        tblEmp.DataBodyRange.Value2 = empArr
    End If

    ' Append new joiners cleanly in bulk & resize tblEmployees
    If addedCnt > 0 Then
        Dim startR As Long, endR As Long, k As Long
        Dim trimNew() As Variant
        ReDim trimNew(1 To addedCnt, 1 To 6)
        For k = 1 To addedCnt
            For c = 1 To 6
                trimNew(k, c) = newBuf(k, c)
            Next c
        Next k
        startR = tblEmp.Range.Row + tblEmp.Range.Rows.Count
        endR = startR + addedCnt - 1
        wsEmp.Range(wsEmp.Cells(startR, 1), wsEmp.Cells(endR, 6)).Value2 = trimNew
        wsEmp.Range(wsEmp.Cells(startR, 1), wsEmp.Cells(startR + addedCnt - 1, 1)).Font.Bold = True
        wsEmp.Range(wsEmp.Cells(startR, 1), wsEmp.Cells(endR, 1)).HorizontalAlignment = xlCenter
        wsEmp.Range(wsEmp.Cells(startR, 6), wsEmp.Cells(endR, 6)).HorizontalAlignment = xlCenter
        wsEmp.Rows(startR & ":" & endR).RowHeight = 19
        tblEmp.Resize wsEmp.Range(wsEmp.Cells(tblEmp.HeaderRowRange.Row, 1), wsEmp.Cells(endR, 6))
    End If

    ' Refresh in-memory cache & status banner
    LoadEmployeeCache True
    UpdateReadOnlyBanner
    EndFastMode
    Application.Calculate

    SyncEmployeeMasterCore = "HR Sync Complete!" & vbCrLf & _
                             "Added (new joiners): " & addedCnt & vbCrLf & _
                             "Updated (changes): " & updatedCnt & vbCrLf & _
                             "Marked Inactive (exits): " & deactCnt & vbCrLf & _
                             "Total Employees Cached: " & GetTotalEmployeeCount() & " (" & GetActiveEmployeeCount() & " Active)"
    Exit Function

ErrHandler:
    On Error Resume Next
    If Not wbSrc Is Nothing Then wbSrc.Close SaveChanges:=False
    EndFastMode
    SyncEmployeeMasterCore = "HR Sync Error: " & Err.Description
End Function
