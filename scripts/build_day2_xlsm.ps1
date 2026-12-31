$ErrorActionPreference = "Stop"

$root = "C:\Users\Abhishek Kothari\.gemini\antigravity\scratch\employee-training-attendance-tracker"
$vbaDir = "$root\vba"
$xlsxPath = "$root\Employee_Training_Attendance_Tracker.xlsx"
$xlsmPath = "$root\Employee_Training_Attendance_Tracker.xlsm"

# Safety check: verify Trust access to VBA project object model is enabled (user-controlled!)
$secProp = Get-ItemProperty -Path "HKCU:\Software\Microsoft\Office\16.0\Excel\Security" -Name AccessVBOM -ErrorAction SilentlyContinue
if (-not ($secProp -and $secProp.AccessVBOM -eq 1)) {
    Write-Output "ACCESS_VBOM_OFF: Please enable in Excel -> File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings -> tick 'Trust access to the VBA project object model'."
    exit 2
}

function XL-RGB([int]$r, [int]$g, [int]$b) { return $r + ($g * 256) + ($b * 65536) }
$C_DARKGREEN  = XL-RGB 15 81 50
$C_MIDGREEN   = XL-RGB 21 115 71
$C_NAVY       = XL-RGB 30 58 95
$C_WHITE      = XL-RGB 255 255 255
$C_LIGHTGREEN = XL-RGB 209 250 229

function Add-MacroBtn($ws, $rngAddr, $label, $macro, $bgColor, $fgColor, [double]$fontSize = 9.5) {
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

$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    $wb = $excel.Workbooks.Open($xlsxPath)
    $vbProj = $wb.VBProject

    # Import Day 2 standard modules
    foreach ($mod in @("modConfig.bas","modDataCache.bas","modValidation.bas","modAttendance.bas")) {
        $null = $vbProj.VBComponents.Import("$vbaDir\$mod")
        Write-Output "IMPORTED: $mod"
    }

    # Inject ThisWorkbook Workbook_Open code
    $twCode = Get-Content -Path "$vbaDir\ThisWorkbook_code.txt" -Raw
    $twComp = $vbProj.VBComponents.Item("ThisWorkbook")
    if ($twComp.CodeModule.CountOfLines -gt 0) {
        $twComp.CodeModule.DeleteLines(1, $twComp.CodeModule.CountOfLines)
    }
    $twComp.CodeModule.AddFromString($twCode)
    Write-Output "INJECTED: ThisWorkbook"

    # Update Config status note
    $wsCfg = $wb.Sheets.Item("Config")
    $wsCfg.Range("I12").Value2 = "2.0 - Day 2 VBA Engine"
    $wsCfg.Range("I14").Value2 = "" # Last Saved Signature (runtime)
    $wsCfg.Range("I15").Value2 = "" # Last Saved Session ID (runtime)

    # Wire Day 2 clickable buttons on Attendance_Entry & Attendance_Master
    $wsEntry = $wb.Sheets.Item("Attendance_Entry")
    Add-MacroBtn $wsEntry "H9:I9" "SAVE ATTENDANCE" "SaveAttendance" $C_DARKGREEN $C_WHITE 9.5
    Add-MacroBtn $wsEntry "J9:K9" "Clear Form" "ClearEntryForm" $C_NAVY $C_WHITE 9.5
    Add-MacroBtn $wsEntry "H10:I10" "View Master Log ->" "GoToMasterSheet" $C_MIDGREEN $C_WHITE 9.5
    $wsEntry.Range("H11").Value2 = "  Day 2 engine active! (Picker, Bulk Paste & Dept Add arrive on Day 3.)"

    $wsMaster = $wb.Sheets.Item("Attendance_Master")
    Add-MacroBtn $wsMaster "K1:L2" "<- Attendance Entry" "GoToEntrySheet" (XL-RGB 25 135 84) $C_WHITE 9.5

    # Save as macro-enabled .xlsm
    $wb.SaveAs($xlsmPath, 52) # xlOpenXMLWorkbookMacroEnabled
    Write-Output "SAVED_XLSM=$xlsmPath"

    # Run in-Excel Day 2 smoke test!
    $smoke = $excel.Run("RunDay2SmokeTest")
    Write-Output "SMOKE_TEST: $smoke"

    # Re-save after cache warmup check
    $wb.Save()
    $wb.Close($false)
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    Write-Output "DAY2_BUILD_OK"
} catch {
    Write-Output "BUILD_ERR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"
    if ($excel) {
        $excel.DisplayAlerts = $false
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    exit 1
}
