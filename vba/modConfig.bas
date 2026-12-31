Attribute VB_Name = "modConfig"
Option Explicit

' =============================================================================
' Module: modConfig
' Purpose: Centralized constants, Config sheet reader, app-state performance
'          guards, sheet protection helpers, and Read-Only concurrency check.
' =============================================================================

' Sheet Names
Public Const SH_DASH   As String = "Dashboard"
Public Const SH_ENTRY  As String = "Attendance_Entry"
Public Const SH_MASTER As String = "Attendance_Master"
Public Const SH_EMP    As String = "Employee_Master"
Public Const SH_CONFIG As String = "Config"
Public Const SH_GUIDE  As String = "Instructions_&_Tests"

' Excel Table (ListObject) Names
Public Const TBL_EMP    As String = "tblEmployees"
Public Const TBL_MASTER As String = "tblMaster"

' Attendance_Entry Form Cell Map
Public Const CELL_TOPIC   As String = "C6"
Public Const CELL_DATE    As String = "C7"
Public Const CELL_HOURS   As String = "C8"
Public Const CELL_MINS    As String = "E8"
Public Const CELL_TYPE    As String = "C9"     ' Internal / External
Public Const CELL_CAT     As String = "C10"    ' Training Session / Impact Session
Public Const CELL_REMARKS As String = "C11"
Public Const CELL_STATUS  As String = "H6"     ' Visible status banner

' Attendance_Entry Dynamic Lists (NO FIXED ROW LIMIT)
Public Const ENTRY_HDR_ROW   As Long = 16
Public Const ENTRY_START_ROW As Long = 17
Public Const PRES_COL_START  As Long = 1       ' A:E (Code, Name, Desig, Dept, Status)
Public Const ATT_COL_START   As Long = 7       ' G:K (Code, Name, Desig, Dept, Status)
Public Const ATT_SOURCE_COL  As Long = 12      ' L (discreet Source tag per attendee row)

' Config Sheet Settings Map
Public Const CFG_PREFIX_CELL     As String = "I5"
Public Const CFG_BACKUP_DIR_CELL As String = "I6"
Public Const CFG_MAX_BACKUP_CELL As String = "I7"
Public Const CFG_ALLOW_BOTH_CELL As String = "I8"
Public Const CFG_AUTO_BKUP_CELL  As String = "I9"
Public Const CFG_LAST_SIG_CELL   As String = "I14"
Public Const CFG_LAST_ID_CELL    As String = "I15"

' Saved app state for clean restore
Private mPrevScreenUpdating As Boolean
Private mPrevEnableEvents   As Boolean
Private mPrevCalcMode       As XlCalculation
Private mPrevDisplayAlerts  As Boolean
Private mInFastMode         As Boolean

Public Function GetWorksheet(sheetName As String) As Worksheet
    Set GetWorksheet = ThisWorkbook.Worksheets(sheetName)
End Function

Public Function GetTable(sheetName As String, tableName As String) As ListObject
    Set GetTable = GetWorksheet(sheetName).ListObjects(tableName)
End Function

Public Function GetSetting(cellAddress As String, defaultVal As String) As String
    On Error GoTo Fallback
    Dim v As Variant
    v = GetWorksheet(SH_CONFIG).Range(cellAddress).Value2
    If IsEmpty(v) Or Trim$(CStr(v)) = "" Then
        GetSetting = defaultVal
    Else
        GetSetting = Trim$(CStr(v))
    End If
    Exit Function
Fallback:
    GetSetting = defaultVal
End Function

Public Sub SetSetting(cellAddress As String, newVal As String)
    On Error Resume Next
    GetWorksheet(SH_CONFIG).Range(cellAddress).Value2 = newVal
    On Error GoTo 0
End Sub

Public Function GetSessionPrefix() As String
    Dim p As String
    p = UCase$(GetSetting(CFG_PREFIX_CELL, "SES"))
    If p = "" Then p = "SES"
    GetSessionPrefix = p
End Function

Public Function AllowSameEmployeeBothRoles() As Boolean
    Dim v As String
    v = UCase$(GetSetting(CFG_ALLOW_BOTH_CELL, "NO"))
    AllowSameEmployeeBothRoles = (v = "YES" Or v = "TRUE" Or v = "1")
End Function

Public Function IsAutoBackupEnabled() As Boolean
    Dim v As String
    v = UCase$(GetSetting(CFG_AUTO_BKUP_CELL, "YES"))
    IsAutoBackupEnabled = (v = "YES" Or v = "TRUE" Or v = "1")
End Function

Public Function IsWorkbookReadOnly() As Boolean
    IsWorkbookReadOnly = ThisWorkbook.ReadOnly
End Function

Public Sub UpdateReadOnlyBanner()
    On Error Resume Next
    Dim wsEntry As Worksheet
    Set wsEntry = GetWorksheet(SH_ENTRY)
    If ThisWorkbook.ReadOnly Then
        wsEntry.Range(CELL_STATUS).Value2 = "  READ-ONLY MODE  |  Another user has this file open. Saving is disabled until released."
        wsEntry.Range(CELL_STATUS).Interior.Color = RGB(254, 226, 226)
        wsEntry.Range(CELL_STATUS).Font.Color = RGB(153, 27, 27)
    Else
        wsEntry.Range(CELL_STATUS).Value2 = "  Ready  |  Connected to Employee_Master (" & GetTotalEmployeeCount() & " employees cached)"
        wsEntry.Range(CELL_STATUS).Interior.Color = RGB(240, 253, 244)
        wsEntry.Range(CELL_STATUS).Font.Color = RGB(15, 81, 50)
    End If
    On Error GoTo 0
End Sub

Public Sub BeginFastMode(Optional statusMsg As String = "")
    If Not mInFastMode Then
        mPrevScreenUpdating = Application.ScreenUpdating
        mPrevEnableEvents = Application.EnableEvents
        mPrevCalcMode = Application.Calculation
        mPrevDisplayAlerts = Application.DisplayAlerts
        mInFastMode = True
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False
    If statusMsg <> "" Then Application.StatusBar = statusMsg
End Sub

Public Sub EndFastMode()
    On Error Resume Next
    If mInFastMode Then
        Application.ScreenUpdating = mPrevScreenUpdating
        Application.EnableEvents = mPrevEnableEvents
        Application.Calculation = mPrevCalcMode
        Application.DisplayAlerts = mPrevDisplayAlerts
        mInFastMode = False
    Else
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Application.Calculation = xlCalculationAutomatic
        Application.DisplayAlerts = True
    End If
    Application.StatusBar = False
    On Error GoTo 0
End Sub

Public Function GetLastDataRowInCol(ws As Worksheet, colNum As Long, minRow As Long) As Long
    Dim lr As Long
    lr = ws.Cells(ws.Rows.Count, colNum).End(xlUp).Row
    If lr < minRow Then lr = minRow
    GetLastDataRowInCol = lr
End Function

Public Function GetCurrentUser() As String
    Dim u As String
    u = Trim$(Environ$("USERNAME"))
    If u = "" Then u = Trim$(Application.UserName)
    If u = "" Then u = "unknown"
    GetCurrentUser = u
End Function
