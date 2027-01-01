$ErrorActionPreference = "Stop"

$root = "C:\Users\Abhishek Kothari\.gemini\antigravity\scratch\employee-training-attendance-tracker"
$vbaDir = "$root\vba"
$xlsmPath = "$root\Employee_Training_Attendance_Tracker.xlsm"

$secProp = Get-ItemProperty -Path "HKCU:\Software\Microsoft\Office\16.0\Excel\Security" -Name AccessVBOM -ErrorAction SilentlyContinue
if (-not ($secProp -and $secProp.AccessVBOM -eq 1)) {
    Write-Output "ACCESS_VBOM_OFF"
    exit 2
}

function XL-RGB([int]$r, [int]$g, [int]$b) { return $r + ($g * 256) + ($b * 65536) }
$C_DARKGREEN  = XL-RGB 15 81 50
$C_MIDGREEN   = XL-RGB 21 115 71
$C_LIGHTGREEN = XL-RGB 209 250 229
$C_NAVY       = XL-RGB 30 58 95
$C_BLUE       = XL-RGB 29 78 216
$C_LIGHTBLUE  = XL-RGB 219 234 254
$C_SKYBG      = XL-RGB 224 242 254
$C_SKYTXT     = XL-RGB 7 89 133
$C_AMBERBG    = XL-RGB 254 243 199
$C_AMBERTXT   = XL-RGB 146 64 14
$C_REDBG      = XL-RGB 254 226 226
$C_REDTXT     = XL-RGB 153 27 27
$C_MUTED      = XL-RGB 100 116 139
$C_WHITE      = XL-RGB 255 255 255

function Add-MacroBtn($ws, $rngAddr, $label, $macro, $bgColor, $fgColor, [double]$fontSize = 9.0) {
    $rng = $ws.Range($rngAddr)
    # Remove any prior button shape at exact same position to stay idempotent
    $shp = $ws.Shapes.AddShape(5, ($rng.Left + 1), ($rng.Top + 1), ($rng.Width - 2), ($rng.Height - 2))
    $shp.Fill.ForeColor.RGB = $bgColor
    $shp.Line.Visible = 0
    $shp.TextFrame2.TextRange.Text = $label
    $shp.TextFrame2.TextRange.Font.Name = "Calibri"
    $shp.TextFrame2.TextRange.Font.Size = $fontSize
    $shp.TextFrame2.TextRange.Font.Bold = -1
    $shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = $fgColor
    $shp.TextFrame2.VerticalAnchor = 3
    $shp.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    $shp.OnAction = $macro
}

function Remove-ComponentIfExists($vbProj, $compName) {
    foreach ($c in $vbProj.VBComponents) {
        if ($c.Name -eq $compName) {
            $vbProj.VBComponents.Remove($c)
            break
        }
    }
}

$excel = $null
try {
    # Normalize new Day 3 VBA files to CRLF ASCII
    foreach ($fn in @("modBulkImport.bas","frmEmployeePicker_code.txt","frmBulkPaste_code.txt","frmDeptAdd_code.txt")) {
        $p = "$vbaDir\$fn"
        $txt = [System.IO.File]::ReadAllText($p)
        $crlf = ($txt -replace "`r`n", "`n") -replace "`n", "`r`n"
        [System.IO.File]::WriteAllText($p, $crlf, [System.Text.Encoding]::ASCII)
    }

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    $wb = $excel.Workbooks.Open($xlsmPath)
    $vbProj = $wb.VBProject

    # Import / refresh modBulkImport
    Remove-ComponentIfExists $vbProj "modBulkImport"
    $null = $vbProj.VBComponents.Import("$vbaDir\modBulkImport.bas")
    Write-Output "IMPORTED: modBulkImport.bas"

    # 1. Build frmEmployeePicker UserForm
    Remove-ComponentIfExists $vbProj "frmEmployeePicker"
    $uf = $vbProj.VBComponents.Add(3)
    $uf.Name = "frmEmployeePicker"
    $uf.Properties.Item("Caption").Value = "Search & Select Employee(s)"
    $uf.Properties.Item("Width").Value = 490
    $uf.Properties.Item("Height").Value = 358
    $d = $uf.Designer

    $lblT = $d.Controls.Add("Forms.Label.1", "lblTitle", $true)
    $lblT.Left = 14; $lblT.Top = 10; $lblT.Width = 456; $lblT.Height = 16

    $txtS = $d.Controls.Add("Forms.TextBox.1", "txtSearch", $true)
    $txtS.Left = 14; $txtS.Top = 29; $txtS.Width = 220; $txtS.Height = 22

    $cboD = $d.Controls.Add("Forms.ComboBox.1", "cboDept", $true)
    $cboD.Left = 242; $cboD.Top = 29; $cboD.Width = 132; $cboD.Height = 22
    $cboD.Style = 2 # fmStyleDropDownList

    $chkI = $d.Controls.Add("Forms.CheckBox.1", "chkInactive", $true)
    $chkI.Left = 382; $chkI.Top = 31; $chkI.Width = 96; $chkI.Height = 18
    $chkI.Caption = "Show Inactive"

    $lstE = $d.Controls.Add("Forms.ListBox.1", "lstEmployees", $true)
    $lstE.Left = 14; $lstE.Top = 58; $lstE.Width = 456; $lstE.Height = 212

    $lblC = $d.Controls.Add("Forms.Label.1", "lblCount", $true)
    $lblC.Left = 14; $lblC.Top = 274; $lblC.Width = 456; $lblC.Height = 15

    $btnSA = $d.Controls.Add("Forms.CommandButton.1", "btnSelectAll", $true)
    $btnSA.Left = 14; $btnSA.Top = 294; $btnSA.Width = 96; $btnSA.Height = 26
    $btnSA.Caption = "Select All Visible"

    $btnCS = $d.Controls.Add("Forms.CommandButton.1", "btnClearSel", $true)
    $btnCS.Left = 114; $btnCS.Top = 294; $btnCS.Width = 82; $btnCS.Height = 26
    $btnCS.Caption = "Clear Checks"

    $btnA = $d.Controls.Add("Forms.CommandButton.1", "btnAdd", $true)
    $btnA.Left = 240; $btnA.Top = 294; $btnA.Width = 156; $btnA.Height = 26
    $btnA.Caption = "Add Selected"

    $btnCl = $d.Controls.Add("Forms.CommandButton.1", "btnClose", $true)
    $btnCl.Left = 402; $btnCl.Top = 294; $btnCl.Width = 68; $btnCl.Height = 26
    $btnCl.Caption = "Close"

    $uf.CodeModule.AddFromString((Get-Content "$vbaDir\frmEmployeePicker_code.txt" -Raw))
    Write-Output "BUILT: frmEmployeePicker"

    # 2. Build frmBulkPaste UserForm
    Remove-ComponentIfExists $vbProj "frmBulkPaste"
    $uf2 = $vbProj.VBComponents.Add(3)
    $uf2.Name = "frmBulkPaste"
    $uf2.Properties.Item("Caption").Value = "Bulk Paste / Import Attendees"
    $uf2.Properties.Item("Width").Value = 492
    $uf2.Properties.Item("Height").Value = 368
    $d2 = $uf2.Designer

    $l2 = $d2.Controls.Add("Forms.Label.1", "lblInfo", $true)
    $l2.Left = 14; $l2.Top = 10; $l2.Width = 456; $l2.Height = 28
    $l2.Caption = "Paste Emp Codes (EMP1018), Emails, or unique Names (one per line or CSV). Duplicate names are flagged for safety and never guessed."
    $l2.WordWrap = $true

    $tIn = $d2.Controls.Add("Forms.TextBox.1", "txtInput", $true)
    $tIn.Left = 14; $tIn.Top = 42; $tIn.Width = 456; $tIn.Height = 132
    $tIn.MultiLine = $true; $tIn.ScrollBars = 2; $tIn.EnterKeyBehavior = $true

    $lPrev = $d2.Controls.Add("Forms.Label.1", "lblPrev", $true)
    $lPrev.Left = 14; $lPrev.Top = 182; $lPrev.Width = 200; $lPrev.Height = 15
    $lPrev.Caption = "Match Preview Report:"

    $tPv = $d2.Controls.Add("Forms.TextBox.1", "txtPreview", $true)
    $tPv.Left = 14; $tPv.Top = 198; $tPv.Width = 456; $tPv.Height = 100
    $tPv.MultiLine = $true; $tPv.ScrollBars = 2; $tPv.Locked = $true
    $tPv.BackColor = XL-RGB 248 250 252

    $bCSV = $d2.Controls.Add("Forms.CommandButton.1", "btnLoadCSV", $true)
    $bCSV.Left = 14; $bCSV.Top = 306; $bCSV.Width = 102; $bCSV.Height = 26
    $bCSV.Caption = "Load CSV File..."

    $bPrv = $d2.Controls.Add("Forms.CommandButton.1", "btnPreview", $true)
    $bPrv.Left = 122; $bPrv.Top = 306; $bPrv.Width = 104; $bPrv.Height = 26
    $bPrv.Caption = "Preview Matches"

    $bAddM = $d2.Controls.Add("Forms.CommandButton.1", "btnAddMatched", $true)
    $bAddM.Left = 236; $bAddM.Top = 306; $bAddM.Width = 158; $bAddM.Height = 26
    $bAddM.Caption = "Add Matched (0)"

    $bCl2 = $d2.Controls.Add("Forms.CommandButton.1", "btnClose", $true)
    $bCl2.Left = 400; $bCl2.Top = 306; $bCl2.Width = 70; $bCl2.Height = 26
    $bCl2.Caption = "Close"

    $uf2.CodeModule.AddFromString((Get-Content "$vbaDir\frmBulkPaste_code.txt" -Raw))
    Write-Output "BUILT: frmBulkPaste"

    # 3. Build frmDeptAdd UserForm
    Remove-ComponentIfExists $vbProj "frmDeptAdd"
    $uf3 = $vbProj.VBComponents.Add(3)
    $uf3.Name = "frmDeptAdd"
    $uf3.Properties.Item("Caption").Value = "Quick Add Department"
    $uf3.Properties.Item("Width").Value = 326
    $uf3.Properties.Item("Height").Value = 162
    $d3 = $uf3.Designer

    $l3 = $d3.Controls.Add("Forms.Label.1", "lblD", $true)
    $l3.Left = 16; $l3.Top = 14; $l3.Width = 286; $l3.Height = 16
    $l3.Caption = "Select a Department (or All Active for Townhall):"

    $cboP = $d3.Controls.Add("Forms.ComboBox.1", "cboDeptPick", $true)
    $cboP.Left = 16; $cboP.Top = 35; $cboP.Width = 286; $cboP.Height = 23
    $cboP.Style = 2

    $lDC = $d3.Controls.Add("Forms.Label.1", "lblDeptCount", $true)
    $lDC.Left = 16; $lDC.Top = 64; $lDC.Width = 286; $lDC.Height = 16

    $bAD = $d3.Controls.Add("Forms.CommandButton.1", "btnAddDept", $true)
    $bAD.Left = 110; $bAD.Top = 90; $bAD.Width = 116; $bAD.Height = 26
    $bAD.Caption = "Add All Active"

    $bCn = $d3.Controls.Add("Forms.CommandButton.1", "btnCancel", $true)
    $bCn.Left = 232; $bCn.Top = 90; $bCn.Width = 70; $bCn.Height = 26
    $bCn.Caption = "Cancel"

    $uf3.CodeModule.AddFromString((Get-Content "$vbaDir\frmDeptAdd_code.txt" -Raw))
    Write-Output "BUILT: frmDeptAdd"

    # Wire Day 3 buttons on Attendance_Entry (row 15) & Employee_Master (HR Sync button!)
    $wsEntry = $wb.Sheets.Item("Attendance_Entry")
    Add-MacroBtn $wsEntry "A15:B15" "+ Add Presenter(s)" "OpenPresenterPicker" $C_LIGHTBLUE $C_BLUE 9.0
    Add-MacroBtn $wsEntry "C15" "Remove Selected" "RemoveSelectedPresenter" $C_REDBG $C_REDTXT 8.5
    Add-MacroBtn $wsEntry "G15:H15" "+ Add Attendee(s)" "OpenAttendeePicker" $C_LIGHTGREEN $C_DARKGREEN 9.0
    Add-MacroBtn $wsEntry "I15" "Bulk Paste / CSV" "OpenBulkPasteDialog" $C_SKYBG $C_SKYTXT 8.5
    Add-MacroBtn $wsEntry "J15" "+ Add Dept" "OpenQuickAddDepartment" $C_AMBERBG $C_AMBERTXT 8.5
    Add-MacroBtn $wsEntry "K15" "Remove" "RemoveSelectedAttendee" $C_REDBG $C_REDTXT 8.5
    $wsEntry.Range("H11").Value2 = "  Day 3 active: Live picker, Bulk Paste/CSV, Dept Quick-Add & HR Sync!"

    $wsEmp = $wb.Sheets.Item("Employee_Master")
    Add-MacroBtn $wsEmp "F1:F2" "Sync HR File" "SyncEmployeeMasterFromFile" $C_LIGHTGREEN $C_DARKGREEN 9.0

    # Update Config version
    $wsCfg = $wb.Sheets.Item("Config")
    $wsCfg.Range("I12").Value2 = "3.0 - Day 3 Picker & Bulk Tools"

    $wb.Save()
    $wb.Close($false)
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    Write-Output "DAY3_BUILD_OK"
} catch {
    Write-Output "BUILD_ERR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"
    if ($excel) {
        $excel.DisplayAlerts = $false
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    exit 1
}
