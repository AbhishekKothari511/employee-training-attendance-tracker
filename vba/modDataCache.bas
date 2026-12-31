Attribute VB_Name = "modDataCache"
Option Explicit

' =============================================================================
' Module: modDataCache
' Purpose: High-speed in-memory cache for Employee_Master (500+ employees).
'          Reads tblEmployees ONCE into a VBA 2D array + Scripting.Dictionaries
'          so lookups and live-search filtering run in milliseconds.
'
' Column layout of tblEmployees:
'   1 = Emp Code | 2 = Emp Name | 3 = Designation | 4 = Department
'   5 = Email    | 6 = Active Status
' =============================================================================

Private mEmpData       As Variant   ' 1-based 2D array from tblEmployees.DataBodyRange
Private mEmpCount      As Long
Private mActiveCount   As Long
Private mDictByCode    As Object    ' UCASE(EmpCode) -> row index (1..mEmpCount)
Private mDictByEmail   As Object    ' LCASE(Email)   -> row index
Private mDictNameCount As Object    ' LCASE(EmpName) -> count (detects duplicate names)
Private mDictDepts     As Object    ' Department     -> count of active staff
Private mCacheLoaded   As Boolean

Public Sub LoadEmployeeCache(Optional forceReload As Boolean = False)
    If mCacheLoaded And Not forceReload Then Exit Sub

    Dim tbl As ListObject
    Dim i As Long
    Dim eCode As String, eName As String, eDept As String
    Dim eEmail As String, eStatus As String
    Dim nameKey As String

    Set tbl = GetTable(SH_EMP, TBL_EMP)
    Set mDictByCode = CreateObject("Scripting.Dictionary")
    Set mDictByEmail = CreateObject("Scripting.Dictionary")
    Set mDictNameCount = CreateObject("Scripting.Dictionary")
    Set mDictDepts = CreateObject("Scripting.Dictionary")

    mEmpCount = 0
    mActiveCount = 0

    If tbl.DataBodyRange Is Nothing Then
        mCacheLoaded = True
        Exit Sub
    End If

    ' Single bulk read (instant even for 5,000+ employees)
    mEmpData = tbl.DataBodyRange.Value2
    mEmpCount = UBound(mEmpData, 1)

    For i = 1 To mEmpCount
        eCode = UCase$(Trim$(CStr(mEmpData(i, 1))))
        If eCode <> "" Then
            eName = Trim$(CStr(mEmpData(i, 2)))
            eDept = Trim$(CStr(mEmpData(i, 4)))
            eEmail = LCase$(Trim$(CStr(mEmpData(i, 5))))
            eStatus = UCase$(Trim$(CStr(mEmpData(i, 6))))

            If Not mDictByCode.Exists(eCode) Then
                mDictByCode.Add eCode, i
            End If
            If eEmail <> "" And Not mDictByEmail.Exists(eEmail) Then
                mDictByEmail.Add eEmail, i
            End If

            nameKey = LCase$(eName)
            If mDictNameCount.Exists(nameKey) Then
                mDictNameCount(nameKey) = CLng(mDictNameCount(nameKey)) + 1
            Else
                mDictNameCount.Add nameKey, 1
            End If

            If eStatus = "ACTIVE" Then
                mActiveCount = mActiveCount + 1
                If eDept <> "" Then
                    If mDictDepts.Exists(eDept) Then
                        mDictDepts(eDept) = CLng(mDictDepts(eDept)) + 1
                    Else
                        mDictDepts.Add eDept, 1
                    End If
                End If
            End If
        End If
    Next i

    mCacheLoaded = True
End Sub

Public Sub EnsureCacheLoaded()
    If Not mCacheLoaded Or mDictByCode Is Nothing Then
        LoadEmployeeCache True
    End If
End Sub

Public Sub InvalidateEmployeeCache()
    mCacheLoaded = False
    Set mDictByCode = Nothing
    Set mDictByEmail = Nothing
    Set mDictNameCount = Nothing
    Set mDictDepts = Nothing
End Sub

Public Function GetTotalEmployeeCount() As Long
    EnsureCacheLoaded
    GetTotalEmployeeCount = mEmpCount
End Function

Public Function GetActiveEmployeeCount() As Long
    EnsureCacheLoaded
    GetActiveEmployeeCount = mActiveCount
End Function

Public Function GetNameMatchCount(empName As String) As Long
    EnsureCacheLoaded
    Dim key As String
    key = LCase$(Trim$(empName))
    If mDictNameCount.Exists(key) Then
        GetNameMatchCount = CLng(mDictNameCount(key))
    Else
        GetNameMatchCount = 0
    End If
End Function

Public Function LookupEmployeeByCode(empCode As String, _
                                     ByRef outCode As String, _
                                     ByRef outName As String, _
                                     ByRef outDesig As String, _
                                     ByRef outDept As String, _
                                     ByRef outEmail As String, _
                                     ByRef outStatus As String) As Boolean
    EnsureCacheLoaded
    LookupEmployeeByCode = False

    Dim key As String, idx As Long
    key = UCase$(Trim$(empCode))
    If key = "" Then Exit Function
    If Not mDictByCode.Exists(key) Then Exit Function

    idx = CLng(mDictByCode(key))
    outCode = Trim$(CStr(mEmpData(idx, 1)))
    outName = Trim$(CStr(mEmpData(idx, 2)))
    outDesig = Trim$(CStr(mEmpData(idx, 3)))
    outDept = Trim$(CStr(mEmpData(idx, 4)))
    outEmail = Trim$(CStr(mEmpData(idx, 5)))
    outStatus = Trim$(CStr(mEmpData(idx, 6)))
    LookupEmployeeByCode = True
End Function

Public Function LookupEmployeeByEmail(emailAddr As String, ByRef outCode As String) As Boolean
    EnsureCacheLoaded
    LookupEmployeeByEmail = False

    Dim key As String, idx As Long
    key = LCase$(Trim$(emailAddr))
    If key = "" Then Exit Function
    If Not mDictByEmail.Exists(key) Then Exit Function

    idx = CLng(mDictByEmail(key))
    outCode = Trim$(CStr(mEmpData(idx, 1)))
    LookupEmployeeByEmail = True
End Function

' Returns 0-based 2D array: (0..n-1, 0..4) -> Code, Name, Dept, Desig, Status
Public Function SearchEmployeesCached(searchText As String, _
                                      Optional deptFilter As String = "", _
                                      Optional includeInactive As Boolean = False) As Variant
    EnsureCacheLoaded
    If mEmpCount = 0 Then
        SearchEmployeesCached = Empty
        Exit Function
    End If

    Dim q As String, df As String
    Dim i As Long, mCount As Long
    Dim eCode As String, eName As String, eDesig As String
    Dim eDept As String, eStatus As String, eEmail As String
    Dim blob As String
    Dim tmpIdx() As Long

    q = LCase$(Trim$(searchText))
    df = Trim$(deptFilter)
    If StrComp(df, "All Departments", vbTextCompare) = 0 Then df = ""

    ReDim tmpIdx(1 To mEmpCount)
    mCount = 0

    For i = 1 To mEmpCount
        eCode = Trim$(CStr(mEmpData(i, 1)))
        If eCode <> "" Then
            eStatus = Trim$(CStr(mEmpData(i, 6)))
            If includeInactive Or StrComp(eStatus, "Active", vbTextCompare) = 0 Then
                eDept = Trim$(CStr(mEmpData(i, 4)))
                If df = "" Or StrComp(eDept, df, vbTextCompare) = 0 Then
                    If q = "" Then
                        mCount = mCount + 1
                        tmpIdx(mCount) = i
                    Else
                        eName = Trim$(CStr(mEmpData(i, 2)))
                        eDesig = Trim$(CStr(mEmpData(i, 3)))
                        eEmail = Trim$(CStr(mEmpData(i, 5)))
                        blob = LCase$(eCode & " " & eName & " " & eDept & " " & eDesig & " " & eEmail)
                        If InStr(1, blob, q, vbBinaryCompare) > 0 Then
                            mCount = mCount + 1
                            tmpIdx(mCount) = i
                        End If
                    End If
                End If
            End If
        End If
    Next i

    If mCount = 0 Then
        SearchEmployeesCached = Empty
        Exit Function
    End If

    Dim res() As String
    Dim k As Long, rIdx As Long
    ReDim res(0 To mCount - 1, 0 To 4)
    For k = 1 To mCount
        rIdx = tmpIdx(k)
        res(k - 1, 0) = Trim$(CStr(mEmpData(rIdx, 1)))
        res(k - 1, 1) = Trim$(CStr(mEmpData(rIdx, 2)))
        res(k - 1, 2) = Trim$(CStr(mEmpData(rIdx, 4)))
        res(k - 1, 3) = Trim$(CStr(mEmpData(rIdx, 3)))
        res(k - 1, 4) = Trim$(CStr(mEmpData(rIdx, 6)))
    Next k

    SearchEmployeesCached = res
End Function

Public Function GetActiveCodesByDepartment(deptName As String) As Variant
    EnsureCacheLoaded
    If mEmpCount = 0 Then
        GetActiveCodesByDepartment = Empty
        Exit Function
    End If

    Dim target As String, isAll As Boolean
    Dim i As Long, cnt As Long
    Dim tmp() As String

    target = Trim$(deptName)
    isAll = (UCase$(target) = "ALL" Or UCase$(target) = "ALL ACTIVE" Or UCase$(target) = "ALL DEPARTMENTS")
    ReDim tmp(1 To mEmpCount)
    cnt = 0

    For i = 1 To mEmpCount
        If UCase$(Trim$(CStr(mEmpData(i, 6)))) = "ACTIVE" Then
            If isAll Or StrComp(Trim$(CStr(mEmpData(i, 4))), target, vbTextCompare) = 0 Then
                cnt = cnt + 1
                tmp(cnt) = Trim$(CStr(mEmpData(i, 1)))
            End If
        End If
    Next i

    If cnt = 0 Then
        GetActiveCodesByDepartment = Empty
    Else
        ReDim Preserve tmp(1 To cnt)
        GetActiveCodesByDepartment = tmp
    End If
End Function

Public Function GetDepartmentList() As Variant
    EnsureCacheLoaded
    If mDictDepts.Count = 0 Then
        GetDepartmentList = Empty
        Exit Function
    End If
    GetDepartmentList = mDictDepts.Keys
End Function

' Returns matching Emp Code if unique, or empty string if 0 or ambiguous (>1 match)
Public Function ResolveUniqueEmpCodeByName(empName As String, ByRef matchCount As Long) As String
    EnsureCacheLoaded
    ResolveUniqueEmpCodeByName = ""
    matchCount = 0

    Dim target As String, i As Long, lastCode As String
    target = LCase$(Trim$(empName))
    If target = "" Then Exit Function

    For i = 1 To mEmpCount
        If LCase$(Trim$(CStr(mEmpData(i, 2)))) = target Then
            matchCount = matchCount + 1
            lastCode = Trim$(CStr(mEmpData(i, 1)))
        End If
    Next i

    If matchCount = 1 Then
        ResolveUniqueEmpCodeByName = lastCode
    End If
End Function
