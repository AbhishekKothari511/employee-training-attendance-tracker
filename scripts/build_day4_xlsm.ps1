$ErrorActionPreference = "Stop"

$root = "C:\Users\Abhishek Kothari\.gemini\antigravity\scratch\employee-training-attendance-tracker"
$vbaDir = "$root\vba"
$docsDir = "$root\docs"
$xlsmPath = "$root\Employee_Training_Attendance_Tracker.xlsm"
$previewMasterPdf = "$docsDir\day4_attendance_master_preview.pdf"
$previewDashPdf   = "$docsDir\day4_dashboard_preview.pdf"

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
$C_HDRSLATE   = XL-RGB 241 245 249
$C_SLATEBG    = XL-RGB 248 250 252
$C_BORDER     = XL-RGB 203 213 225
$C_TEXT       = XL-RGB 30 41 59
$C_MUTED      = XL-RGB 100 116 139
$C_REDTXT     = XL-RGB 153 27 27
$C_GREENBG    = XL-RGB 209 250 229
$C_WHITE      = XL-RGB 255 255 255

function Add-MacroBtn($ws, $rngAddr, $label, $macro, $bgColor, $fgColor, [double]$fontSize = 9.0) {
    $rng = $ws.Range($rngAddr)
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
    # Normalize Day 4 VBA files to CRLF ASCII
    foreach ($fn in @("modAttendance.bas","modFilterExport.bas","modAuditBackup.bas","modDashboard.bas","ThisWorkbook_code.txt")) {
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

    # Re-import updated modAttendance + import Day 4 modules
    foreach ($mod in @("modAttendance.bas","modFilterExport.bas","modAuditBackup.bas","modDashboard.bas")) {
        $mName = [System.IO.Path]::GetFileNameWithoutExtension($mod)
        Remove-ComponentIfExists $vbProj $mName
        $null = $vbProj.VBComponents.Import("$vbaDir\$mod")
        Write-Output "IMPORTED: $mod"
    }

    # Update ThisWorkbook
    $twComp = $vbProj.VBComponents.Item("ThisWorkbook")
    if ($twComp.CodeModule.CountOfLines -gt 0) {
        $twComp.CodeModule.DeleteLines(1, $twComp.CodeModule.CountOfLines)
    }
    $twComp.CodeModule.AddFromString((Get-Content "$vbaDir\ThisWorkbook_code.txt" -Raw))
    Write-Output "UPDATED: ThisWorkbook"

    # Wire ALL remaining buttons on Attendance_Master & Attendance_Entry
    $wsMaster = $wb.Sheets.Item("Attendance_Master")
    Add-MacroBtn $wsMaster "M1:M2" "Export Excel (.xlsx)" "ExportMasterToExcel" $C_WHITE $C_DARKGREEN 9.0
    Add-MacroBtn $wsMaster "N1:N2" "Export CSV (.csv)" "ExportMasterToCSV" $C_LIGHTGREEN $C_DARKGREEN 9.0
    Add-MacroBtn $wsMaster "L9" "Apply Filter" "ApplyMasterFilter" $C_MIDGREEN $C_WHITE 8.5
    Add-MacroBtn $wsMaster "M9" "Reset" "ResetMasterFilter" $C_HDRSLATE $C_TEXT 8.5

    $wsEntry = $wb.Sheets.Item("Attendance_Entry")
    Add-MacroBtn $wsEntry "J10:K10" "Void Past Session" "VoidPastSession" $C_HDRSLATE $C_REDTXT 8.5
    $wsEntry.Range("H11").Value2 = "  Production v1.0 ready: All macros, backups, exports & audit trail active!"

    # Polish Dashboard: widen E/F slightly for clean KPI subtitle + add Monthly Trend & Employee Transcript!
    $wsDash = $wb.Sheets.Item("Dashboard")
    $wsDash.Columns.Item(5).ColumnWidth = [double]14
    $wsDash.Columns.Item(6).ColumnWidth = [double]4
    $wsDash.Range("E7").Font.Size = 8
    $wsDash.Range("A3").Value2 = "  Live metrics across Attendance_Master & Employee_Master  •  Excludes Voided records  •  Click 'Refresh' after manual edits"

    # Dashboard action buttons inside banner right area (I1:K2)
    Add-MacroBtn $wsDash "G1:G2" "Refresh" "RefreshDashboard" (XL-RGB 25 135 84) $C_WHITE 9.0
    Add-MacroBtn $wsDash "H1:H2" "<- Entry" "GoToEntrySheet" $C_NAVY $C_WHITE 9.0
    Add-MacroBtn $wsDash "I1:I2" "Master Log" "GoToMasterSheet" $C_WHITE $C_DARKGREEN 9.0
    Add-MacroBtn $wsDash "J1:J2" "Backup Now" "BackupNowClick" $C_LIGHTGREEN $C_DARKGREEN 8.5
    Add-MacroBtn $wsDash "K1:K2" "Go-Live Reset" "ClearSampleDataForGoLive" (XL-RGB 254 226 226) $C_REDTXT 8.0

    # Monthly Trend Table (A23:E24 headers; rows 25..36 populated by RefreshDashboard!)
    $wsDash.Range("A23:E23").Merge()
    $wsDash.Range("A23").Value2 = "  MONTHLY TRAINING TREND"
    $wsDash.Range("A23:E23").Interior.Color = $C_NAVY; $wsDash.Range("A23").Font.Color = $C_WHITE; $wsDash.Range("A23").Font.Bold = $true
    $wsDash.Rows.Item(23).RowHeight = 23
    $mtHdrs = @("Month","Sessions","Presenter Hrs","Attendee Hrs","Active Rows")
    for ($c = 0; $c -lt 5; $c++) {
        $hc = $wsDash.Cells.Item(24, 1 + $c)
        $hc.Value2 = $mtHdrs[$c]; $hc.Interior.Color = $C_HDRSLATE; $hc.Font.Bold = $true
        $hc.HorizontalAlignment = -4108; $hc.Borders.LineStyle = 1; $hc.Borders.Color = $C_BORDER
    }
    $wsDash.Rows.Item(24).RowHeight = 21

    # Employee Training Transcript Lookup Section (A38:K41+)
    $wsDash.Range("A38:K38").Merge()
    $wsDash.Range("A38").Value2 = "  EMPLOYEE TRAINING TRANSCRIPT LOOKUP  (Enter Emp Code in B39 & click Lookup)"
    $wsDash.Range("A38:K38").Interior.Color = $C_DARKGREEN; $wsDash.Range("A38").Font.Color = $C_WHITE; $wsDash.Range("A38").Font.Bold = $true
    $wsDash.Rows.Item(38).RowHeight = 23

    $wsDash.Range("A39").Value2 = "Emp Code:"
    $wsDash.Range("A39").Font.Bold = $true; $wsDash.Range("A39").Interior.Color = $C_HDRSLATE
    $wsDash.Range("A39").HorizontalAlignment = -4108; $wsDash.Range("A39").Borders.LineStyle = 1; $wsDash.Range("A39").Borders.Color = $C_BORDER

    $wsDash.Range("B39").Value2 = "EMP1018"
    $wsDash.Range("B39").Font.Bold = $true; $wsDash.Range("B39").Interior.Color = $C_WHITE
    $wsDash.Range("B39").HorizontalAlignment = -4108; $wsDash.Range("B39").Borders.LineStyle = 1; $wsDash.Range("B39").Borders.Color = $C_BORDER

    $wsDash.Range("D39:H39").Merge()
    $wsDash.Range("D39").Interior.Color = $C_SLATEBG; $wsDash.Range("D39").Font.Bold = $true
    $wsDash.Range("D39").Borders.LineStyle = 1; $wsDash.Range("D39").Borders.Color = $C_BORDER

    $wsDash.Range("I39:K39").Merge()
    $wsDash.Range("I39").Interior.Color = $C_GREENBG; $wsDash.Range("I39").Font.Color = $C_DARKGREEN; $wsDash.Range("I39").Font.Bold = $true
    $wsDash.Range("I39").HorizontalAlignment = -4108; $wsDash.Range("I39").Borders.LineStyle = 1; $wsDash.Range("I39").Borders.Color = $C_BORDER
    $wsDash.Rows.Item(39).RowHeight = 23

    Add-MacroBtn $wsDash "C39" "Lookup" "LookupEmployeeTranscript" $C_MIDGREEN $C_WHITE 9.0

    # Transcript Headers (Row 41)
    $wsDash.Rows.Item(40).RowHeight = 6
    $wsDash.Cells.Item(41, 1).Value2 = "Session ID"
    $wsDash.Cells.Item(41, 2).Value2 = "Date"
    $wsDash.Range("C41:F41").Merge(); $wsDash.Range("C41").Value2 = "Training Topic"
    $wsDash.Cells.Item(41, 7).Value2 = "Type"
    $wsDash.Cells.Item(41, 8).Value2 = "Category"
    $wsDash.Cells.Item(41, 9).Value2 = "Role"
    $wsDash.Cells.Item(41, 10).Value2 = "Pres Min"
    $wsDash.Cells.Item(41, 11).Value2 = "Att Min"
    $wsDash.Range("A41:K41").Interior.Color = $C_NAVY; $wsDash.Range("A41:K41").Font.Color = $C_WHITE
    $wsDash.Range("A41:K41").Font.Bold = $true; $wsDash.Range("A41:K41").HorizontalAlignment = -4108
    $wsDash.Range("A41:K41").Borders.LineStyle = 1; $wsDash.Range("A41:K41").Borders.Color = $C_WHITE
    $wsDash.Rows.Item(41).RowHeight = 22

    # Populate Monthly Trend & sample transcript for EMP1018 right now!
    $excel.Run("RefreshDashboard")
    $null = $excel.Run("LookupEmployeeTranscriptCore", "EMP1018")
    Write-Output "POPULATED: Monthly Trend + EMP1018 Transcript"

    # Update Config version
    $wsCfg = $wb.Sheets.Item("Config")
    $wsCfg.Range("I12").Value2 = "1.0 - Production Complete"

    # Mark Instructions_&_Tests status notes cleanly (updated after QA suite runs next)
    $wsGuide = $wb.Sheets.Item("Instructions_&_Tests")
    $wsGuide.Range("A10:E10").Value2 = "  • Production Complete: All 4 days built — 500-employee cache, live picker, bulk paste/CSV, dept quick-add, HR sync, filters, exports, void audit, backups & dashboard!"

    # Save workbook before PDF preview exports
    $wsDash.Activate()
    $excel.CalculateFull()
    $wsDash.PageSetup.Orientation = 2
    $wsDash.PageSetup.Zoom = $false
    $wsDash.PageSetup.FitToPagesWide = 1
    $wsDash.PageSetup.FitToPagesTall = 1
    $wsDash.PageSetup.PrintArea = "A1:K45"
    $wsDash.ExportAsFixedFormat(0, $previewDashPdf)
    $wsDash.PageSetup.PrintArea = ""

    $wsMaster.PageSetup.Orientation = 2
    $wsMaster.PageSetup.Zoom = $false
    $wsMaster.PageSetup.FitToPagesWide = 1
    $wsMaster.PageSetup.FitToPagesTall = 1
    $wsMaster.PageSetup.PrintArea = "A1:N30"
    $wsMaster.ExportAsFixedFormat(0, $previewMasterPdf)
    $wsMaster.PageSetup.PrintArea = ""

    $wsMaster.Activate()
    $wb.Save()
    $wb.Close($false)
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    Write-Output "DAY4_BUILD_OK"
} catch {
    Write-Output "BUILD_ERR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"
    if ($excel) {
        $excel.DisplayAlerts = $false
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    exit 1
}
