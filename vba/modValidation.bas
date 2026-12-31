Attribute VB_Name = "modValidation"
Option Explicit

' =============================================================================
' Module: modValidation
' Purpose: Complete validation engine protecting Attendance_Master integrity.
'   - Checks mandatory session fields (Topic, Date, Type, Category, 1+ P, 1+ A)
'   - Validates duration (positive numeric hours/minutes)
'   - Verifies every participant exists & is Active (via fast in-memory cache)
'   - Prevents duplicate Emp Code + Role inside same session
'   - Optionally blocks same employee as both Presenter & Attendee (via Config)
'   - Prevents accidental double-save (signature + fast bulk scan of tblMaster)
'   - NOTE: Allows same employee across DIFFERENT sessions/topics/dates!
' =============================================================================

Public Function GetTotalDurationMinutes(wsEntry As Worksheet) As Long
    Dim hVal As Variant, mVal As Variant
    Dim hrs As Double, mins As Double

    hVal = wsEntry.Range(CELL_HOURS).Value2
    mVal = wsEntry.Range(CELL_MINS).Value2

    If IsEmpty(hVal) Or Trim$(CStr(hVal)) = "" Then
        hrs = 0
    ElseIf Not IsNumeric(hVal) Then
        GetTotalDurationMinutes = -1
        Exit Function
    Else
        hrs = CDbl(hVal)
    End If

    If IsEmpty(mVal) Or Trim$(CStr(mVal)) = "" Then
        mins = 0
    ElseIf Not IsNumeric(mVal) Then
        GetTotalDurationMinutes = -1
        Exit Function
    Else
        mins = CDbl(mVal)
    End If

    If hrs < 0 Or mins < 0 Then
        GetTotalDurationMinutes = -1
        Exit Function
    End If

    GetTotalDurationMinutes = CLng(Application.WorksheetFunction.Round((hrs * 60) + mins, 0))
End Function

Public Function ValidateSessionHeader(wsEntry As Worksheet, _
                                      ByRef outTopic As String, _
                                      ByRef outDate As Date, _
                                      ByRef outMins As Long, _
                                      ByRef outType As String, _
                                      ByRef outCat As String, _
                                      ByRef outRemarks As String, _
                                      ByRef outErr As String) As Boolean
    Dim missing As String
    Dim dVal As Variant

    ValidateSessionHeader = False
    outErr = ""
    missing = ""

    outTopic = Trim$(CStr(wsEntry.Range(CELL_TOPIC).Value))
    dVal = wsEntry.Range(CELL_DATE).Value
    outType = Trim$(CStr(wsEntry.Range(CELL_TYPE).Value))
    outCat = Trim$(CStr(wsEntry.Range(CELL_CAT).Value))
    outRemarks = Trim$(CStr(wsEntry.Range(CELL_REMARKS).Value))
    outMins = GetTotalDurationMinutes(wsEntry)

    If outTopic = "" Then missing = missing & vbCrLf & "  - Training Topic"
    If IsEmpty(dVal) Or Trim$(CStr(dVal)) = "" Or Not IsDate(dVal) Then
        missing = missing & vbCrLf & "  - Valid Delivery Date"
    Else
        outDate = CDate(dVal)
    End If
    If outType <> "Internal" And outType <> "External" Then
        missing = missing & vbCrLf & "  - Training Type (Internal or External)"
    End If
    If outCat <> "Training Session" And outCat <> "Impact Session" Then
        missing = missing & vbCrLf & "  - Session Category (Training Session or Impact Session)"
    End If

    If missing <> "" Then
        outErr = "Please fill in the following required field(s):" & missing
        Exit Function
    End If

    If outMins <= 0 Then
        outErr = "Invalid Duration: Enter positive Hours and/or Minutes (total must be greater than 0)."
        Exit Function
    End If

    ValidateSessionHeader = True
End Function

' Validates Presenter and Attendee lists & builds normalized 1-based arrays
Public Function ValidateParticipantLists(wsEntry As Worksheet, _
                                         ByRef presCodes() As String, _
                                         ByRef presCount As Long, _
                                         ByRef attCodes() As String, _
                                         ByRef attSources() As String, _
                                         ByRef attCount As Long, _
                                         ByRef outDupDict As Object, _
                                         ByRef outErr As String) As Boolean
    Dim pLast As Long, aLast As Long, i As Long
    Dim code As String, src As String
    Dim eCode As String, eName As String, eDesig As String
    Dim eDept As String, eEmail As String, eStatus As String
    Dim allowBoth As Boolean
    Dim seenAny As Object

    ValidateParticipantLists = False
    outErr = ""
    presCount = 0
    attCount = 0
    allowBoth = AllowSameEmployeeBothRoles()

    Set outDupDict = CreateObject("Scripting.Dictionary")
    Set seenAny = CreateObject("Scripting.Dictionary")
    EnsureCacheLoaded

    pLast = GetLastDataRowInCol(wsEntry, PRES_COL_START, ENTRY_HDR_ROW)
    aLast = GetLastDataRowInCol(wsEntry, ATT_COL_START, ENTRY_HDR_ROW)

    If pLast >= ENTRY_START_ROW Then
        ReDim presCodes(1 To (pLast - ENTRY_HDR_ROW))
        For i = ENTRY_START_ROW To pLast
            code = UCase$(Trim$(CStr(wsEntry.Cells(i, PRES_COL_START).Value2)))
            If code <> "" Then
                If Not LookupEmployeeByCode(code, eCode, eName, eDesig, eDept, eEmail, eStatus) Then
                    outErr = "Unknown Presenter Emp Code on row " & i & ": " & code
                    Exit Function
                End If
                If UCase$(eStatus) <> "ACTIVE" Then
                    outErr = "Inactive Presenter blocked: " & eName & " (" & eCode & ")."
                    Exit Function
                End If
                If outDupDict.Exists(eCode & "|PRESENTER") Then
                    outErr = "Duplicate Presenter in this session: " & eName & " (" & eCode & ")."
                    Exit Function
                End If
                outDupDict.Add eCode & "|PRESENTER", True
                seenAny(eCode) = "Presenter"
                presCount = presCount + 1
                presCodes(presCount) = eCode
            End If
        Next i
    End If

    If aLast >= ENTRY_START_ROW Then
        ReDim attCodes(1 To (aLast - ENTRY_HDR_ROW))
        ReDim attSources(1 To (aLast - ENTRY_HDR_ROW))
        For i = ENTRY_START_ROW To aLast
            code = UCase$(Trim$(CStr(wsEntry.Cells(i, ATT_COL_START).Value2)))
            If code <> "" Then
                If Not LookupEmployeeByCode(code, eCode, eName, eDesig, eDept, eEmail, eStatus) Then
                    outErr = "Unknown Attendee Emp Code on row " & i & ": " & code
                    Exit Function
                End If
                If UCase$(eStatus) <> "ACTIVE" Then
                    outErr = "Inactive Attendee blocked: " & eName & " (" & eCode & ")."
                    Exit Function
                End If
                If outDupDict.Exists(eCode & "|ATTENDEE") Then
                    outErr = "Duplicate Attendee in this session: " & eName & " (" & eCode & ")."
                    Exit Function
                End If
                If Not allowBoth And seenAny.Exists(eCode) Then
                    outErr = eName & " (" & eCode & ") is already listed as a Presenter in this session." & vbCrLf & _
                             "To allow one employee in both roles, set 'Allow Same Emp Both Roles' to Yes on the Config sheet."
                    Exit Function
                End If
                outDupDict.Add eCode & "|ATTENDEE", True
                src = Trim$(CStr(wsEntry.Cells(i, ATT_SOURCE_COL).Value2))
                If src = "" Then src = "Manual"
                attCount = attCount + 1
                attCodes(attCount) = eCode
                attSources(attCount) = src
            End If
        Next i
    End If

    If presCount = 0 And attCount = 0 Then
        outErr = "Please add at least 1 Presenter and at least 1 Attendee."
        Exit Function
    ElseIf presCount = 0 Then
        outErr = "Please add at least 1 Presenter before saving."
        Exit Function
    ElseIf attCount = 0 Then
        outErr = "Please add at least 1 Attendee before saving."
        Exit Function
    End If

    ReDim Preserve presCodes(1 To presCount)
    ReDim Preserve attCodes(1 To attCount)
    ReDim Preserve attSources(1 To attCount)
    ValidateParticipantLists = True
End Function

Public Function BuildSessionSignature(topic As String, sessDate As Date, mins As Long, _
                                      trainType As String, sessCat As String, _
                                      presCodes() As String, presCount As Long, _
                                      attCodes() As String, attCount As Long) As String
    Dim i As Long, pStr As String, aStr As String
    For i = 1 To presCount
        pStr = pStr & presCodes(i) & ","
    Next i
    For i = 1 To attCount
        aStr = aStr & attCodes(i) & ","
    Next i
    BuildSessionSignature = LCase$(Trim$(topic)) & "|" & Format$(sessDate, "yyyy-mm-dd") & "|" & _
                            CStr(mins) & "|" & LCase$(trainType) & "|" & LCase$(sessCat) & "|" & _
                            pStr & "|" & aStr
End Function

' Fast single-array scan of tblMaster for Active collisions on same Topic + Date + Emp Code + Role
Public Function FindExistingMasterConflict(topic As String, sessDate As Date, _
                                           dupDict As Object, ByRef outConflictMsg As String) As Boolean
    Dim tbl As ListObject
    Dim arr As Variant
    Dim r As Long, rMax As Long
    Dim mTopic As String, mDate As String, mStatus As String
    Dim mCode As String, mRole As String, targetTopic As String, targetDate As String

    FindExistingMasterConflict = False
    outConflictMsg = ""

    Set tbl = GetTable(SH_MASTER, TBL_MASTER)
    If tbl.DataBodyRange Is Nothing Then Exit Function

    arr = tbl.DataBodyRange.Value2
    rMax = UBound(arr, 1)
    targetTopic = LCase$(Trim$(topic))
    targetDate = Format$(sessDate, "yyyy-mm-dd")

    For r = 1 To rMax
        mStatus = UCase$(Trim$(CStr(arr(r, 16))))
        If mStatus <> "VOIDED" Then
            mTopic = LCase$(Trim$(CStr(arr(r, 6))))
            If mTopic = targetTopic Then
                If IsNumeric(arr(r, 7)) Then
                    mDate = Format$(CDate(arr(r, 7)), "yyyy-mm-dd")
                ElseIf IsDate(arr(r, 7)) Then
                    mDate = Format$(CDate(arr(r, 7)), "yyyy-mm-dd")
                Else
                    mDate = ""
                End If
                If mDate = targetDate Then
                    mCode = UCase$(Trim$(CStr(arr(r, 2))))
                    mRole = UCase$(Trim$(CStr(arr(r, 10))))
                    If dupDict.Exists(mCode & "|" & mRole) Then
                        outConflictMsg = "Duplicate found in Attendance_Master (Session ID: " & CStr(arr(r, 1)) & "):" & vbCrLf & _
                                         mCode & " is already recorded as " & mRole & " for '" & topic & "' on " & _
                                         Format$(sessDate, "dd-mmm-yyyy") & "." & vbCrLf & vbCrLf & _
                                         "Note: The same employee CAN attend other sessions with a different topic or date."
                        FindExistingMasterConflict = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next r
End Function
