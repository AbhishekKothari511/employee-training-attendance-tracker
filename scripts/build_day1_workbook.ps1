$ErrorActionPreference = "Stop"

$root = "C:\Users\Abhishek Kothari\.gemini\antigravity\scratch\employee-training-attendance-tracker"
$docsDir = "$root\docs"
$xlsxPath = "$root\Employee_Training_Attendance_Tracker.xlsx"
$previewMasterPdf = "$docsDir\day1_attendance_master_preview.pdf"
$previewDashPdf = "$docsDir\day1_dashboard_preview.pdf"

# Helper: Zero-quirk bulk write for PowerShell 5.1 -> Excel COM (temp CSV + Values copy)
function Set-ExcelArray($excelApp, $destRange, $arr) {
    $rows = $arr.GetLength(0)
    $cols = $arr.GetLength(1)
    $tmpCsv = Join-Path $env:TEMP ("xl_bulk_" + [guid]::NewGuid().ToString("N") + ".csv")
    try {
        $sb = New-Object System.Text.StringBuilder
        for ($r = 0; $r -lt $rows; $r++) {
            $line = New-Object string[] $cols
            for ($c = 0; $c -lt $cols; $c++) {
                $val = if ($null -eq $arr[$r, $c]) { "" } else { [string]$arr[$r, $c] }
                $val = $val -replace '"', '""'
                $line[$c] = '"' + $val + '"'
            }
            $null = $sb.AppendLine(($line -join ","))
        }
        [System.IO.File]::WriteAllText($tmpCsv, $sb.ToString(), [System.Text.Encoding]::UTF8)
        $tmpWb = $excelApp.Workbooks.Open($tmpCsv)
        $tmpWs = $tmpWb.Sheets.Item(1)
        $srcRng = $tmpWs.Range($tmpWs.Cells.Item(1, 1), $tmpWs.Cells.Item($rows, $cols))
        $srcRng.Copy() | Out-Null
        $destRange.PasteSpecial(-4163) | Out-Null # xlPasteValues
        $tmpWb.Close($false)
    } finally {
        if (Test-Path $tmpCsv) { Remove-Item $tmpCsv -Force -ErrorAction SilentlyContinue }
    }
}

# Helper: Excel RGB (BGR packed integer)
function XL-RGB([int]$r, [int]$g, [int]$b) {
    return $r + ($g * 256) + ($b * 65536)
}

$C_DARKGREEN  = XL-RGB 15 81 50     # #0F5132
$C_GREEN      = XL-RGB 20 83 45     # #14532D
$C_MIDGREEN   = XL-RGB 21 115 71    # #157347
$C_LIGHTGREEN = XL-RGB 209 250 229  # #D1FAE5
$C_MINTBG     = XL-RGB 240 253 244  # #F0FDF4
$C_NAVY       = XL-RGB 30 58 95     # #1E3A5F
$C_NAVY_MUTED = XL-RGB 71 85 105    # #475569 (subtle audit column header)
$C_BLUE       = XL-RGB 29 78 216    # #1D4ED8
$C_LIGHTBLUE  = XL-RGB 219 234 254  # #DBEAFE
$C_TEAL       = XL-RGB 15 118 110   # #0F766E
$C_PURPLE     = XL-RGB 109 40 217   # #6D28D9
$C_LIGHTPURP  = XL-RGB 237 233 254  # #EDE9FE
$C_AMBERBG    = XL-RGB 254 243 199  # #FEF3C7
$C_AMBERTXT   = XL-RGB 146 64 14    # #92400E
$C_SKYBG      = XL-RGB 224 242 254  # #E0F2FE
$C_SKYTXT     = XL-RGB 7 89 133     # #075985
$C_YELLOWROW  = XL-RGB 254 252 232  # #FEFCE8
$C_REDBG      = XL-RGB 254 226 226  # #FEE2E2
$C_REDTXT     = XL-RGB 153 27 27    # #991B1B
$C_SLATEBG    = XL-RGB 248 250 252  # #F8FAFC
$C_HDRSLATE   = XL-RGB 241 245 249  # #F1F5F9
$C_BORDER     = XL-RGB 203 213 225  # #CBD5E1
$C_BORDER_LT  = XL-RGB 226 232 240  # #E2E8F0
$C_TEXT       = XL-RGB 30 41 59     # #1E293B
$C_MUTED      = XL-RGB 100 116 139  # #64748B
$C_WHITE      = XL-RGB 255 255 255

# =============================================================================
# 1. Generate 500 Realistic Fictional Employees (Deterministic Seed)
# =============================================================================
$rng = New-Object System.Random(20261230)

$departments = @(
    "Engineering", "Operations", "Product", "Quality Assurance",
    "Human Resources", "Finance", "Delivery", "Marketing", "Sales", "IT Support"
)

$deptDesignations = @{
    "Engineering"       = @("Software Engineer","Senior Developer","Lead Engineer","DevOps Engineer","Backend Developer","Frontend Developer","Cloud Architect","Full Stack Developer","Engineering Manager")
    "Operations"        = @("Operations Analyst","Senior Analyst","Process Analyst","Support Analyst","Operations Lead","Business Operations","MIS Executive","Operations Manager")
    "Product"           = @("Business Analyst","Product Analyst","UI Designer","UX Designer","Technical Writer","Product Manager","Senior Product Manager")
    "Quality Assurance" = @("QA Engineer","Manual Tester","Test Analyst","Automation Engineer","Performance Tester","Senior QA Engineer","QA Lead")
    "Human Resources"   = @("HR Executive","Recruiter","Talent Specialist","L&D Coordinator","HR Business Partner","Training Manager","HR Manager")
    "Finance"           = @("Accounts Executive","Payroll Specialist","Financial Analyst","Senior Accountant","Audit Executive","Finance Manager")
    "Delivery"          = @("Associate Consultant","Delivery Analyst","Project Coordinator","Senior Consultant","Implementation Lead","Delivery Manager")
    "Marketing"         = @("Content Strategist","Brand Executive","SEO Specialist","Social Media Exec","Digital Analyst","Marketing Lead")
    "Sales"             = @("Inside Sales Exec","Account Executive","Business Development Exec","Key Account Manager","Presales Analyst","Sales Manager")
    "IT Support"        = @("IT Support Engineer","System Administrator","Network Analyst","Helpdesk Lead","Security Analyst","IT Manager")
}

$firstNames = @(
    "Aarav","Vivaan","Aditya","Vihaan","Arjun","Sai","Reyansh","Ayaan","Krishna","Ishaan",
    "Rohan","Karan","Vikram","Nikhil","Tarun","Varun","Gaurav","Akash","Kunal","Suresh",
    "Devansh","Mohit","Rakesh","Alok","Chinmay","Jatin","Keshav","Abhay","Deepak","Tushar",
    "Rajesh","Manish","Pranav","Yashwant","Siddharth","Kabir","Harsh","Rajiv","Sandeep","Ankit",
    "Sumit","Pankaj","Neeraj","Ashish","Mayank","Rishabh","Nitin","Sameer","Shubham","Vikas",
    "Ananya","Meera","Divya","Pooja","Kavita","Ritu","Shruti","Swati","Aditi","Bhavna",
    "Priya","Nandini","Isha","Tanvi","Sneha","Minal","Rhea","Sakshi","Payal","Neha",
    "Zoya","Sonal","Madhuri","Lakshmi","Simran","Preeti","Aishwarya","Pallavi","Komal","Roshni",
    "Radhika","Smriti","Kritika","Shreya","Aarti","Deepika","Meghna","Nisha","Rekha","Sunita",
    "Vidya","Anjali","Chitra","Geeta","Heena","Jaya","Kiran","Latika","Mona","Namrata"
)
$lastNames = @(
    "Sharma","Verma","Mehta","Nair","Kulkarni","Joshi","Iyer","Deshmukh","Kapoor","Soni",
    "Malhotra","Rao","Sengupta","Menon","Pillai","Bhatia","Saxena","Chawla","Jain","Agarwal",
    "Khanna","Desai","Tiwari","Bansal","Gokhale","Grover","Choudhary","Mishra","Bose","Trivedi",
    "Reddy","Shah","Sinha","Patwardhan","Patel","Chatterjee","Kumar","Mittal","Sethi","Ghosh",
    "Chauhan","Dubey","Narayan","Siddiqui","Kale","Arora","Thakur","Pandey","Rathi","Subramanian",
    "Bhasin","Gill","Krishnan","Rawat","Banerjee","Mukherjee","Das","Ghosh","Srivastava","Gupta"
)

# Force 6 clean duplicate-name groups (including TRIPLE duplicate Rohit Sharma!)
$forcedEmployees = @{
    1002 = @("Meera Iyer","Training Manager","Human Resources","Active")
    1004 = @("Ananya Verma","Senior Analyst","Operations","Active")
    1012 = @("Karan Mehta","Lead Engineer","Engineering","Active")
    1018 = @("Rohit Sharma","Software Engineer","Engineering","Active")    # Dup #1A
    1023 = @("Priya Nair","QA Engineer","Quality Assurance","Active")       # Dup #2A
    1029 = @("Arjun Deshmukh","Senior Developer","Engineering","Active")
    1031 = @("Sneha Kulkarni","Business Analyst","Product","Active")
    1034 = @("Amit Patel","Systems Engineer","Engineering","Active")        # Dup #3A
    1039 = @("Vikram Joshi","Associate Consultant","Delivery","Active")
    1042 = @("Neha Kapoor","UX Designer","Product","Active")
    1044 = @("Alok Narayan","Operations Lead","Operations","Inactive")      # Inactive
    1047 = @("Rohit Sharma","HR Executive","Human Resources","Active")      # Dup #1B
    1050 = @("Keshav Pandey","Software Engineer","Engineering","Inactive")  # Inactive
    1051 = @("Priya Nair","Senior Accountant","Finance","Active")           # Dup #2B
    1053 = @("Deepak Soni","Support Analyst","Operations","Active")
    1055 = @("Amit Patel","Implementation Lead","Delivery","Active")        # Dup #3B
    1058 = @("Simran Gill","Product Manager","Product","Inactive")          # Inactive
    1060 = @("Preeti Rawat","Operations Analyst","Operations","Inactive")   # Inactive
    1120 = @("Rohit Sharma","Process Analyst","Operations","Active")        # Dup #1C (triple!)
    1205 = @("Neha Gupta","Business Analyst","Product","Active")            # Dup #4A
    1288 = @("Neha Gupta","HR Executive","Human Resources","Active")        # Dup #4B
    1310 = @("Ankit Verma","Inside Sales Exec","Sales","Active")            # Dup #5A
    1365 = @("Ankit Verma","IT Support Engineer","IT Support","Active")     # Dup #5B
    1412 = @("Sandeep Rao","Cloud Architect","Engineering","Active")        # Dup #6A
    1468 = @("Sandeep Rao","Delivery Manager","Delivery","Active")          # Dup #6B
}

# 16 additional Inactive IDs (total = 4 + 16 = 20 Inactive out of 500 = 4%)
$extraInactive = @(1075,1098,1114,1142,1176,1199,1223,1257,1291,1328,1354,1389,1419,1446,1479,1495)

$employees = New-Object 'object[,]' 500, 6
$empLookup = @{} # code -> hashtable

for ($i = 0; $i -lt 500; $i++) {
    $num = 1001 + $i
    $code = "EMP$num"

    if ($forcedEmployees.ContainsKey($num)) {
        $f = $forcedEmployees[$num]
        $name = $f[0]; $desig = $f[1]; $dept = $f[2]; $status = $f[3]
    } else {
        $fn = $firstNames[$rng.Next(0, $firstNames.Count)]
        $ln = $lastNames[$rng.Next(0, $lastNames.Count)]
        $name = "$fn $ln"
        # Weighted department assignment (Engineering slightly larger like a real tech company)
        $dRoll = $rng.Next(0, 100)
        if ($dRoll -lt 26) { $dept = "Engineering" }
        elseif ($dRoll -lt 38) { $dept = "Operations" }
        elseif ($dRoll -lt 48) { $dept = "Delivery" }
        elseif ($dRoll -lt 58) { $dept = "Quality Assurance" }
        elseif ($dRoll -lt 67) { $dept = "Product" }
        elseif ($dRoll -lt 75) { $dept = "Sales" }
        elseif ($dRoll -lt 82) { $dept = "Human Resources" }
        elseif ($dRoll -lt 88) { $dept = "Finance" }
        elseif ($dRoll -lt 94) { $dept = "Marketing" }
        else { $dept = "IT Support" }

        $dList = $deptDesignations[$dept]
        $desig = $dList[$rng.Next(0, $dList.Count)]
        $status = if ($extraInactive -contains $num) { "Inactive" } else { "Active" }
    }

    $emailLocal = ($name.ToLower() -replace '[^a-z ]','' -replace ' ','.') + "." + $num
    $email = "$emailLocal@example.com"

    $employees[$i, 0] = $code
    $employees[$i, 1] = $name
    $employees[$i, 2] = $desig
    $employees[$i, 3] = $dept
    $employees[$i, 4] = $email
    $employees[$i, 5] = $status

    $empLookup[$code] = @{
        Code=$code; Name=$name; Desig=$desig; Dept=$dept; Email=$email; Status=$status
    }
}

$activeCodes = @($empLookup.Values | Where-Object { $_.Status -eq "Active" } | ForEach-Object { $_.Code } | Sort-Object)

# =============================================================================
# 2. Generate 15 Realistic Sample Sessions (~180 Rows, Oct-Dec 2026)
# =============================================================================
$sessionSpecs = @(
    @{ID="SES-2026-001"; Topic="Advanced Excel & Pivot Tables"; Date="2026-10-08"; Rec="2026-10-08 11:35"; Type="Internal"; Cat="Training Session"; Mins=90; Pres=@("EMP1004","EMP1012"); Att=@("EMP1018","EMP1047","EMP1120","EMP1023","EMP1031","EMP1039"); Rem="Hands-on lab"; Src="Manual"},
    @{ID="SES-2026-002"; Topic="Client Communication Skills"; Date="2026-10-15"; Rec="2026-10-15 16:10"; Type="External"; Cat="Impact Session"; Mins=60; Pres=@("EMP1002"); Att=@("EMP1018","EMP1029","EMP1042","EMP1053","EMP1034","EMP1055","EMP1205","EMP1288"); Rem="Interactive Q&A"; Src="Manual"},
    @{ID="SES-2026-003"; Topic="Cybersecurity Awareness 2026"; Date="2026-10-22"; Rec="2026-10-22 14:40"; Type="Internal"; Cat="Training Session"; Mins=45; Pres=@("EMP1412"); Att=@($activeCodes[0..19]); Rem="Mandatory phishing drill"; Src="Dept Add"},
    @{ID="SES-2026-004"; Topic="Agile & Scrum Fundamentals"; Date="2026-10-29"; Rec="2026-10-29 12:15"; Type="Internal"; Cat="Training Session"; Mins=120; Pres=@("EMP1012","EMP1031"); Att=@($activeCodes[20..31]); Rem="Sprint workshop"; Src="Manual"},
    @{ID="SES-2026-005"; Topic="Leadership & Coaching Impact"; Date="2026-11-05"; Rec="2026-11-05 17:00"; Type="External"; Cat="Impact Session"; Mins=90; Pres=@("EMP1002"); Att=@($activeCodes[32..40]); Rem="Manager cohort"; Src="Manual"},
    @{ID="SES-2026-006"; Topic="API Design & Security"; Date="2026-11-11"; Rec="2026-11-11 15:20"; Type="Internal"; Cat="Training Session"; Mins=75; Pres=@("EMP1029","EMP1412"); Att=@($activeCodes[41..51]); Rem="Backend guild"; Src="Dept Add"},
    @{ID="SES-2026-007"; Topic="Data Privacy & Compliance"; Date="2026-11-18"; Rec="2026-11-18 11:05"; Type="External"; Cat="Training Session"; Mins=60; Pres=@("EMP1051"); Att=@($activeCodes[52..65]); Rem="Annual compliance"; Src="Bulk Paste"},
    @{ID="SES-2026-008"; Topic="Product Thinking Workshop"; Date="2026-11-24"; Rec="2026-11-24 16:30"; Type="Internal"; Cat="Impact Session"; Mins=90; Pres=@("EMP1042","EMP1205"); Att=@($activeCodes[66..75]); Rem="Case study session"; Src="Manual"},
    @{ID="SES-2026-009"; Topic="Automated Testing with Playwright"; Date="2026-12-02"; Rec="2026-12-02 14:15"; Type="Internal"; Cat="Training Session"; Mins=90; Pres=@("EMP1023"); Att=@($activeCodes[76..86]); Rem="QA live demo"; Src="Manual"},
    @{ID="SES-2026-010"; Topic="Effective Stakeholder Reporting"; Date="2026-12-09"; Rec="2026-12-09 12:00"; Type="External"; Cat="Impact Session"; Mins=60; Pres=@("EMP1468"); Att=@($activeCodes[87..96]); Rem="Executive briefing"; Src="Manual"},
    @{ID="SES-2026-011"; Topic="Cloud Cost Optimization"; Date="2026-12-14"; Rec="2026-12-14 15:45"; Type="Internal"; Cat="Impact Session"; Mins=75; Pres=@("EMP1412","EMP1034"); Att=@($activeCodes[97..107]); Rem="FinOps review"; Src="Dept Add"},
    @{ID="SES-2026-012"; Topic="Onboarding Orientation Batch Q4"; Date="2026-12-17"; Rec="2026-12-17 13:30"; Type="Internal"; Cat="Training Session"; Mins=120; Pres=@("EMP1002","EMP1047"); Att=@($activeCodes[108..119]); Rem="New joiners"; Src="Bulk Paste"},
    @{ID="SES-2026-013"; Topic="Negotiation & Sales Playbook"; Date="2026-12-21"; Rec="2026-12-21 16:45"; Type="External"; Cat="Training Session"; Mins=90; Pres=@("EMP1310"); Att=@($activeCodes[120..129]); Rem="Roleplay exercises"; Src="Manual"},
    @{ID="SES-2026-014"; Topic="POSH & Workplace Ethics"; Date="2026-12-24"; Rec="2026-12-24 11:50"; Type="Internal"; Cat="Training Session"; Mins=60; Pres=@("EMP1002","EMP1288"); Att=@($activeCodes[130..141]); Rem="HR mandatory"; Src="Dept Add"},
    @{ID="SES-2026-015"; Topic="Annual AI & Productivity Townhall"; Date="2026-12-28"; Rec="2026-12-28 17:30"; Type="External"; Cat="Impact Session"; Mins=60; Pres=@("EMP1012","EMP1002","EMP1468"); Att=@($activeCodes[142..181]); Rem="All-hands demo (40 attendees)"; Src="Bulk Paste"}
)

$rowList = New-Object System.Collections.ArrayList
foreach ($s in $sessionSpecs) {
    $dDate = [datetime]::ParseExact($s.Date, "yyyy-MM-dd", $null).ToOADate()
    $dRec  = [datetime]::ParseExact($s.Rec, "yyyy-MM-dd HH:mm", $null).ToOADate()
    $seen = @{}

    foreach ($pCode in $s.Pres) {
        if ($empLookup.ContainsKey($pCode) -and -not $seen.ContainsKey("$pCode|P")) {
            $e = $empLookup[$pCode]
            $seen["$pCode|P"] = $true
            $null = $rowList.Add(@($s.ID, $e.Code, $e.Name, $e.Desig, $e.Dept, $s.Topic, $dDate, $s.Type, $s.Cat, "Presenter", [double]$s.Mins, [double]0, $s.Rem, $dRec, "training.admin", "Active", $s.Src))
        }
    }
    foreach ($aCode in $s.Att) {
        if ($empLookup.ContainsKey($aCode) -and -not $seen.ContainsKey("$aCode|A")) {
            $e = $empLookup[$aCode]
            $seen["$aCode|A"] = $true
            $null = $rowList.Add(@($s.ID, $e.Code, $e.Name, $e.Desig, $e.Dept, $s.Topic, $dDate, $s.Type, $s.Cat, "Attendee", [double]0, [double]$s.Mins, $s.Rem, $dRec, "training.admin", "Active", $s.Src))
        }
    }
}

$mRowCount = $rowList.Count
$mData = New-Object 'object[,]' $mRowCount, 17
for ($i = 0; $i -lt $mRowCount; $i++) {
    $rw = $rowList[$i]
    for ($c = 0; $c -lt 17; $c++) {
        $mData[$i, $c] = $rw[$c]
    }
}

# Pre-compute exact counts for verification print
$uniqueSess = ($rowList | ForEach-Object { $_[0] } | Sort-Object -Unique).Count
$uniqueEmps = ($rowList | ForEach-Object { $_[1] } | Sort-Object -Unique).Count
$totalPresMin = ($rowList | ForEach-Object { $_[10] } | Measure-Object -Sum).Sum
$totalAttMin  = ($rowList | ForEach-Object { $_[11] } | Measure-Object -Sum).Sum
Write-Output "DATA_GEN: Employees=500 (Active=$($activeCodes.Count), Inactive=$(500-$activeCodes.Count)), Sessions=$uniqueSess, MasterRows=$mRowCount, UniqueTrained=$uniqueEmps, PresMin=$totalPresMin, AttMin=$totalAttMin"

# =============================================================================
# 3. Build Excel Workbook via COM (6 Production Sheets)
# =============================================================================
$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    $wb = $excel.Workbooks.Add()
    while ($wb.Sheets.Count -lt 6) { $null = $wb.Sheets.Add([System.Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count)) }
    while ($wb.Sheets.Count -gt 6) { $wb.Sheets.Item($wb.Sheets.Count).Delete() }

    $wsDash   = $wb.Sheets.Item(1); $wsDash.Name   = "Dashboard"
    $wsEntry  = $wb.Sheets.Item(2); $wsEntry.Name  = "Attendance_Entry"
    $wsMaster = $wb.Sheets.Item(3); $wsMaster.Name = "Attendance_Master"
    $wsEmp    = $wb.Sheets.Item(4); $wsEmp.Name    = "Employee_Master"
    $wsCfg    = $wb.Sheets.Item(5); $wsCfg.Name    = "Config"
    $wsGuide  = $wb.Sheets.Item(6); $wsGuide.Name  = "Instructions_&_Tests"

    $wsDash.Tab.Color   = $C_TEAL
    $wsEntry.Tab.Color  = $C_MIDGREEN
    $wsMaster.Tab.Color = $C_DARKGREEN
    $wsEmp.Tab.Color    = $C_NAVY
    $wsCfg.Tab.Color    = $C_PURPLE
    $wsGuide.Tab.Color  = $C_MUTED

    # -------------------------------------------------------------------------
    # SHEET 5: Config (Centralized Dropdowns & Settings)
    # -------------------------------------------------------------------------
    $wsCfg.Cells.Font.Name = "Calibri"; $wsCfg.Cells.Font.Size = 10
    $wsCfg.Range("A1:I2").Merge()
    $wsCfg.Range("A1").Value2 = "  SYSTEM CONFIGURATION & DROPDOWN LISTS  (Admin Tab)"
    $wsCfg.Range("A1:I2").Interior.Color = $C_NAVY
    $wsCfg.Range("A1").Font.Color = $C_WHITE; $wsCfg.Range("A1").Font.Size = 15; $wsCfg.Range("A1").Font.Bold = $true
    $wsCfg.Range("A1").VerticalAlignment = -4108
    $wsCfg.Rows.Item(1).RowHeight = 20; $wsCfg.Rows.Item(2).RowHeight = 18

    $cfgCols = @(
        @{Col="A"; Hdr="Training Types"; Vals=@("Internal","External"); W=18},
        @{Col="B"; Hdr="Session Categories"; Vals=@("Training Session","Impact Session"); W=20},
        @{Col="C"; Hdr="Departments"; Vals=$departments; W=22},
        @{Col="D"; Hdr="Roles"; Vals=@("Presenter","Attendee"); W=14},
        @{Col="E"; Hdr="Emp Status"; Vals=@("Active","Inactive"); W=14},
        @{Col="F"; Hdr="Record Status"; Vals=@("Active","Voided"); W=15},
        @{Col="G"; Hdr="Data Source"; Vals=@("Manual","Dept Add","Bulk Paste","Import"); W=16}
    )
    foreach ($cc in $cfgCols) {
        $hc = $wsCfg.Range("$($cc.Col)4")
        $hc.Value2 = $cc.Hdr; $hc.Interior.Color = $C_DARKGREEN; $hc.Font.Color = $C_WHITE; $hc.Font.Bold = $true
        $hc.HorizontalAlignment = -4108; $hc.Borders.LineStyle = 1; $hc.Borders.Color = $C_GREEN
        for ($j = 0; $j -lt $cc.Vals.Count; $j++) {
            $cell = $wsCfg.Range("$($cc.Col)$(5+$j)")
            $cell.Value2 = $cc.Vals[$j]
            $cell.Borders.LineStyle = 1; $cell.Borders.Color = $C_BORDER_LT
            $cell.Interior.Color = if ($j % 2 -eq 1) { $C_SLATEBG } else { $C_WHITE }
        }
        $wsCfg.Columns.Item($cc.Col).ColumnWidth = $cc.W
    }
    $wsCfg.Rows.Item(4).RowHeight = 24

    # Settings panel (H4:I12)
    $wsCfg.Range("H4:I4").Merge()
    $wsCfg.Range("H4").Value2 = "  WORKBOOK SETTINGS"
    $wsCfg.Range("H4:I4").Interior.Color = $C_PURPLE; $wsCfg.Range("H4").Font.Color = $C_WHITE; $wsCfg.Range("H4").Font.Bold = $true
    $settings = @(
        @("Session ID Prefix","SES"),
        @("Backup Folder Name","Backups"),
        @("Max Backups to Keep","20"),
        @("Allow Same Emp Both Roles","No"),
        @("Auto Backup on Save","Yes"),
        @("Master Sheet Protection","Enabled (Day 2+)"),
        @("Employee Capacity","500+ (Unlimited)"),
        @("Workbook Version","1.0 - Production Base")
    )
    for ($j = 0; $j -lt $settings.Count; $j++) {
        $rr = 5 + $j
        $wsCfg.Range("H$rr").Value2 = $settings[$j][0]
        $wsCfg.Range("H$rr").Font.Bold = $true
        $wsCfg.Range("H$rr").Interior.Color = $C_HDRSLATE
        $wsCfg.Range("I$rr").Value2 = $settings[$j][1]
        $wsCfg.Range("I$rr").Interior.Color = $C_WHITE
        $wsCfg.Range("H$rr:I$rr").Borders.LineStyle = 1; $wsCfg.Range("H$rr:I$rr").Borders.Color = $C_BORDER
        $wsCfg.Rows.Item($rr).RowHeight = 21
    }
    $wsCfg.Columns.Item("H").ColumnWidth = 27
    $wsCfg.Columns.Item("I").ColumnWidth = 22
    $wsCfg.Activate(); $excel.ActiveWindow.DisplayGridlines = $false

    # -------------------------------------------------------------------------
    # SHEET 4: Employee_Master (500 Fictional Employees as ListObject tblEmployees)
    # -------------------------------------------------------------------------
    $wsEmp.Cells.Font.Name = "Calibri"; $wsEmp.Cells.Font.Size = 10
    $wsEmp.Range("A1:F2").Merge()
    $wsEmp.Range("A1").Value2 = "  EMPLOYEE MASTER DATABASE  (500 Employees)"
    $wsEmp.Range("A1:F2").Interior.Color = $C_NAVY
    $wsEmp.Range("A1").Font.Color = $C_WHITE; $wsEmp.Range("A1").Font.Size = 16; $wsEmp.Range("A1").Font.Bold = $true
    $wsEmp.Range("A1").VerticalAlignment = -4108
    $wsEmp.Rows.Item(1).RowHeight = 20; $wsEmp.Rows.Item(2).RowHeight = 20

    $wsEmp.Range("A3:F3").Interior.Color = $C_MINTBG
    $wsEmp.Range("A3:F3").Borders.Item(9).LineStyle = 1; $wsEmp.Range("A3:F3").Borders.Item(9).Color = $C_BORDER
    $wsEmp.Range("A3").Value2 = "Summary:"; $wsEmp.Range("A3").Font.Bold = $true
    $wsEmp.Range("B3:C3").Merge()
    $wsEmp.Range("B3").Font.Color = $C_DARKGREEN; $wsEmp.Range("B3").Font.Bold = $true
    $wsEmp.Range("D3:F3").Merge()
    $wsEmp.Range("D3").Value2 = "Includes 6 duplicate-name groups (triple Rohit Sharma) & 20 Inactive records for testing  •  Fictional data"
    $wsEmp.Range("D3").Font.Size = 9; $wsEmp.Range("D3").Font.Italic = $true; $wsEmp.Range("D3").Font.Color = $C_MUTED
    $wsEmp.Rows.Item(3).RowHeight = 22

    # Headers Row 4
    $empHdrs = @("Emp Code","Emp Name","Designation","Department","Email","Active Status")
    for ($c = 0; $c -lt 6; $c++) { $wsEmp.Cells.Item(4, $c + 1).Value2 = $empHdrs[$c] }
    # Bulk-write 500 employee rows in one call!
    Set-ExcelArray $excel $wsEmp.Range("A5:F504") $employees

    # Create Excel Table tblEmployees
    $tblEmp = $wsEmp.ListObjects.Add(1, $wsEmp.Range("A4:F504"), $null, 1)
    $tblEmp.Name = "tblEmployees"
    $tblEmp.TableStyle = "TableStyleLight9"
    # Assign summary formula AFTER tblEmployees exists
    $wsEmp.Range("B3").Formula = '=COUNTA(tblEmployees[Emp Code])&" Total  ("&COUNTIF(tblEmployees[Active Status],"Active")&" Active, "&COUNTIF(tblEmployees[Active Status],"Inactive")&" Inactive)"'

    $hdrEmp = $wsEmp.Range("A4:F4")
    $hdrEmp.Interior.Color = $C_DARKGREEN; $hdrEmp.Font.Color = $C_WHITE; $hdrEmp.Font.Bold = $true
    $hdrEmp.HorizontalAlignment = -4108; $hdrEmp.VerticalAlignment = -4108
    $wsEmp.Rows.Item(4).RowHeight = 25

    $wsEmp.Range("A5:A504").Font.Bold = $true
    $wsEmp.Range("A5:A504").HorizontalAlignment = -4108
    $wsEmp.Range("F5:F504").HorizontalAlignment = -4108
    $wsEmp.Range("A5:F504").VerticalAlignment = -4108
    $wsEmp.Range("A5:F504").RowHeight = 19

    # Conditional formatting for Active / Inactive status pills (auto-applies to future rows!)
    $fcAct = $wsEmp.Range("F5:F5000").FormatConditions.Add(1, 3, '="Active"')
    $fcAct.Interior.Color = $C_LIGHTGREEN; $fcAct.Font.Color = $C_DARKGREEN; $fcAct.Font.Bold = $true
    $fcIna = $wsEmp.Range("F5:F5000").FormatConditions.Add(1, 3, '="Inactive"')
    $fcIna.Interior.Color = $C_REDBG; $fcIna.Font.Color = $C_REDTXT; $fcIna.Font.Bold = $true

    # Subtle highlight on duplicate Emp Names (auto-detects duplicates dynamically!)
    $fcDup = $wsEmp.Range("A5:F504").FormatConditions.Add(2, $null, '=COUNTIF($B$5:$B$504,$B5)>1')
    $fcDup.Interior.Color = $C_YELLOWROW

    # Data Validation for Dept & Active Status (pointing to Config sheet!)
    $wsEmp.Range("D5:D5000").Validation.Add(3, 1, 1, '=Config!$C$5:$C$14') | Out-Null
    $wsEmp.Range("F5:F5000").Validation.Add(3, 1, 1, '=Config!$E$5:$E$6') | Out-Null

    $empWidths = @(13, 24, 26, 20, 34, 15)
    for ($c = 0; $c -lt $empWidths.Count; $c++) { $wsEmp.Columns.Item($c + 1).ColumnWidth = $empWidths[$c] }
    $wsEmp.Activate(); $excel.ActiveWindow.DisplayGridlines = $true; $excel.ActiveWindow.SplitRow = 4; $excel.ActiveWindow.FreezePanes = $true

    # -------------------------------------------------------------------------
    # SHEET 3: Attendance_Master (EXACT MATCH to Approved Mockup + 3 Trailing Audit Cols)
    # -------------------------------------------------------------------------
    $wsMaster.Cells.Font.Name = "Calibri"; $wsMaster.Cells.Font.Size = 10

    # Banner (Columns A:N — matches approved mockup width!)
    $wsMaster.Range("A1:Q2").Interior.Color = $C_DARKGREEN
    $wsMaster.Range("A1:J1").Merge()
    $wsMaster.Range("A1").Value2 = "  Attendance Master Log"
    $wsMaster.Range("A1").Font.Color = $C_WHITE; $wsMaster.Range("A1").Font.Size = 18; $wsMaster.Range("A1").Font.Bold = $true
    $wsMaster.Range("A1").VerticalAlignment = -4108
    $wsMaster.Range("A2:J2").Merge()
    $wsMaster.Range("A2").Value2 = "  One row per participant per session  •  Auto-populated from Employee_Master (500 employees)  •  Duplicate & double-save protected"
    $wsMaster.Range("A2").Font.Color = $C_LIGHTGREEN; $wsMaster.Range("A2").Font.Size = 9.5; $wsMaster.Range("A2").VerticalAlignment = -4108

    # Styled button slot labels on banner (wired to VBA macros on Day 2-4!)
    $wsMaster.Range("K1:L2").Merge()
    $wsMaster.Range("K1").Value2 = "<- Attendance Entry"
    $wsMaster.Range("K1:L2").Interior.Color = XL-RGB 25 135 84
    $wsMaster.Range("K1").Font.Color = $C_WHITE; $wsMaster.Range("K1").Font.Bold = $true; $wsMaster.Range("K1").Font.Size = 9.5
    $wsMaster.Range("K1").HorizontalAlignment = -4108; $wsMaster.Range("K1").VerticalAlignment = -4108
    $wsMaster.Range("K1:L2").Borders.LineStyle = 1; $wsMaster.Range("K1:L2").Borders.Color = $C_LIGHTGREEN

    $wsMaster.Range("M1:M2").Merge()
    $wsMaster.Range("M1").Value2 = "Export Excel (.xlsx)"
    $wsMaster.Range("M1:M2").Interior.Color = $C_WHITE
    $wsMaster.Range("M1").Font.Color = $C_DARKGREEN; $wsMaster.Range("M1").Font.Bold = $true; $wsMaster.Range("M1").Font.Size = 9.5
    $wsMaster.Range("M1").HorizontalAlignment = -4108; $wsMaster.Range("M1").VerticalAlignment = -4108

    $wsMaster.Range("N1:N2").Merge()
    $wsMaster.Range("N1").Value2 = "Export CSV (.csv)"
    $wsMaster.Range("N1:N2").Interior.Color = $C_LIGHTGREEN
    $wsMaster.Range("N1").Font.Color = $C_DARKGREEN; $wsMaster.Range("N1").Font.Bold = $true; $wsMaster.Range("N1").Font.Size = 9.5
    $wsMaster.Range("N1").HorizontalAlignment = -4108; $wsMaster.Range("N1").VerticalAlignment = -4108

    $wsMaster.Range("O1:Q2").Merge()
    $wsMaster.Range("O1").Value2 = "Audit Columns -> (scroll right)"
    $wsMaster.Range("O1").Font.Color = $C_LIGHTGREEN; $wsMaster.Range("O1").Font.Size = 8.5; $wsMaster.Range("O1").Font.Italic = $true
    $wsMaster.Range("O1").HorizontalAlignment = -4108; $wsMaster.Range("O1").VerticalAlignment = -4108

    $wsMaster.Rows.Item(1).RowHeight = 22; $wsMaster.Rows.Item(2).RowHeight = 20
    $wsMaster.Rows.Item(3).RowHeight = 8

    # 5 KPI Cards (Rows 4-6) — Fast static/simple formulas (NO slow SUMPRODUCT over 5000 rows!)
    $kpis = @(
        @{Range="A4:B4"; Val="A5:B5"; Sub="A6:B6"; Label="TOTAL SESSIONS"; Color=$C_DARKGREEN; ValVal=[double]$uniqueSess; IsFormula=$false; SubTxt="Unique Session IDs logged"},
        @{Range="D4:E4"; Val="D5:E5"; Sub="D6:E6"; Label="TOTAL RECORDS"; Color=$C_PURPLE; ValVal='=SUBTOTAL(103,tblMaster[Session ID])'; IsFormula=$true; SubTxt='=COUNTIFS(tblMaster[Role],"Presenter",tblMaster[Record Status],"Active")&" Presenter • "&COUNTIFS(tblMaster[Role],"Attendee",tblMaster[Record Status],"Active")&" Attendee rows"'},
        @{Range="G4:H4"; Val="G5:H5"; Sub="G6:H6"; Label="UNIQUE EMPLOYEES"; Color=$C_MIDGREEN; ValVal=[double]$uniqueEmps; IsFormula=$false; SubTxt='="Out of "&COUNTA(tblEmployees[Emp Code])&" in Employee_Master"'},
        @{Range="J4:K4"; Val="J5:K5"; Sub="J6:K6"; Label="PRESENTER MINUTES"; Color=$C_BLUE; ValVal='=SUBTOTAL(109,tblMaster[Delivery / Presenter Min])'; IsFormula=$true; SubTxt='=TEXT(SUBTOTAL(109,tblMaster[Delivery / Presenter Min])/60,"0.0")&" delivery hours total"'},
        @{Range="M4:N4"; Val="M5:N5"; Sub="M6:N6"; Label="ATTENDEE MINUTES"; Color=$C_TEAL; ValVal='=SUBTOTAL(109,tblMaster[Attendee Min])'; IsFormula=$true; SubTxt='=TEXT(SUBTOTAL(109,tblMaster[Attendee Min])/60,"0.0")&" learning hours total"'}
    )
    $wsMaster.Rows.Item(4).RowHeight = 16; $wsMaster.Rows.Item(5).RowHeight = 28; $wsMaster.Rows.Item(6).RowHeight = 16; $wsMaster.Rows.Item(7).RowHeight = 10

    foreach ($k in $kpis) {
        $wsMaster.Range($k.Range).Merge(); $wsMaster.Range($k.Val).Merge(); $wsMaster.Range($k.Sub).Merge()
        $card = $k.Range.Split(":")[0] + ":" + $k.Sub.Split(":")[1]
        $wsMaster.Range($card).Interior.Color = $C_WHITE
        $wsMaster.Range($card).Borders.Item(7).LineStyle = 1; $wsMaster.Range($card).Borders.Item(7).Weight = 4; $wsMaster.Range($card).Borders.Item(7).Color = $k.Color
        $wsMaster.Range($card).Borders.Item(8).LineStyle = 1; $wsMaster.Range($card).Borders.Item(8).Color = $C_BORDER
        $wsMaster.Range($card).Borders.Item(9).LineStyle = 1; $wsMaster.Range($card).Borders.Item(9).Color = $C_BORDER
        $wsMaster.Range($card).Borders.Item(10).LineStyle = 1; $wsMaster.Range($card).Borders.Item(10).Color = $C_BORDER

        $lc = $wsMaster.Range($k.Range.Split(":")[0])
        $lc.Value2 = "  " + $k.Label; $lc.Font.Size = 8; $lc.Font.Bold = $true; $lc.Font.Color = $C_MUTED

        $vc = $wsMaster.Range($k.Val.Split(":")[0])
        if (-not $k.IsFormula) { $vc.Formula = [string]$k.ValVal }
        $vc.Font.Size = 18; $vc.Font.Bold = $true; $vc.Font.Color = $C_TEXT; $vc.NumberFormat = "#,##0"
        $vc.HorizontalAlignment = -4131; $vc.IndentLevel = 1

        $sc = $wsMaster.Range($k.Sub.Split(":")[0])
        if (-not $k.SubTxt.StartsWith("=")) { $sc.Value2 = "  " + $k.SubTxt }
        $sc.Font.Size = 8; $sc.Font.Color = $C_MUTED
    }

    # Filter Toolbar (Row 8 labels, Row 9 inputs — matches approved mockup!)
    $wsMaster.Rows.Item(8).RowHeight = 15; $wsMaster.Rows.Item(9).RowHeight = 25; $wsMaster.Rows.Item(10).RowHeight = 10
    $wsMaster.Range("A8:C8").Merge(); $wsMaster.Range("A8").Value2 = "SEARCH (NAME / CODE / TOPIC)"
    $wsMaster.Range("D8:E8").Merge(); $wsMaster.Range("D8").Value2 = "TRAINING TYPE"
    $wsMaster.Range("F8:G8").Merge(); $wsMaster.Range("F8").Value2 = "SESSION CATEGORY"
    $wsMaster.Range("H8:I8").Merge(); $wsMaster.Range("H8").Value2 = "DEPARTMENT"
    $wsMaster.Range("J8").Value2 = "ROLE"
    $wsMaster.Range("K8").Value2 = "DELIVERY DATE"
    $wsMaster.Range("A8:K8").Font.Size = 7.8; $wsMaster.Range("A8:K8").Font.Bold = $true; $wsMaster.Range("A8:K8").Font.Color = $C_MUTED

    $wsMaster.Range("A9:C9").Merge(); $wsMaster.Range("A9:C9").Borders.LineStyle = 1; $wsMaster.Range("A9:C9").Borders.Color = $C_BORDER; $wsMaster.Range("A9:C9").Interior.Color = $C_WHITE
    $wsMaster.Range("D9:E9").Merge(); $wsMaster.Range("D9").Value2 = "All Types"; $wsMaster.Range("D9:E9").Borders.LineStyle = 1; $wsMaster.Range("D9:E9").Borders.Color = $C_BORDER; $wsMaster.Range("D9:E9").Interior.Color = $C_WHITE
    $wsMaster.Range("F9:G9").Merge(); $wsMaster.Range("F9").Value2 = "All Categories"; $wsMaster.Range("F9:G9").Borders.LineStyle = 1; $wsMaster.Range("F9:G9").Borders.Color = $C_BORDER; $wsMaster.Range("F9:G9").Interior.Color = $C_WHITE
    $wsMaster.Range("H9:I9").Merge(); $wsMaster.Range("H9").Value2 = "All Departments"; $wsMaster.Range("H9:I9").Borders.LineStyle = 1; $wsMaster.Range("H9:I9").Borders.Color = $C_BORDER; $wsMaster.Range("H9:I9").Interior.Color = $C_WHITE
    $wsMaster.Range("J9").Value2 = "All Roles"; $wsMaster.Range("J9").Borders.LineStyle = 1; $wsMaster.Range("J9").Borders.Color = $C_BORDER; $wsMaster.Range("J9").Interior.Color = $C_WHITE
    $wsMaster.Range("K9").Value2 = "All Dates"; $wsMaster.Range("K9").Borders.LineStyle = 1; $wsMaster.Range("K9").Borders.Color = $C_BORDER; $wsMaster.Range("K9").Interior.Color = $C_WHITE

    $wsMaster.Range("D9").Validation.Add(3, 1, 1, "All Types,Internal,External") | Out-Null
    $wsMaster.Range("F9").Validation.Add(3, 1, 1, "All Categories,Training Session,Impact Session") | Out-Null
    $wsMaster.Range("H9").Validation.Add(3, 1, 1, "All Departments,Engineering,Operations,Product,Quality Assurance,Human Resources,Finance,Delivery,Marketing,Sales,IT Support") | Out-Null
    $wsMaster.Range("J9").Validation.Add(3, 1, 1, "All Roles,Presenter,Attendee") | Out-Null

    $wsMaster.Range("L9").Value2 = "Apply Filter"
    $wsMaster.Range("L9").Interior.Color = $C_MIDGREEN; $wsMaster.Range("L9").Font.Color = $C_WHITE; $wsMaster.Range("L9").Font.Bold = $true
    $wsMaster.Range("L9").HorizontalAlignment = -4108; $wsMaster.Range("L9").VerticalAlignment = -4108

    $wsMaster.Range("M9").Value2 = "Reset"
    $wsMaster.Range("M9").Interior.Color = $C_HDRSLATE; $wsMaster.Range("M9").Font.Color = $C_TEXT; $wsMaster.Range("M9").Font.Bold = $true
    $wsMaster.Range("M9").Borders.LineStyle = 1; $wsMaster.Range("M9").Borders.Color = $C_BORDER
    $wsMaster.Range("M9").HorizontalAlignment = -4108; $wsMaster.Range("M9").VerticalAlignment = -4108

    $wsMaster.Range("N9").Interior.Color = $C_SKYBG; $wsMaster.Range("N9").Font.Color = $C_SKYTXT; $wsMaster.Range("N9").Font.Bold = $true; $wsMaster.Range("N9").Font.Size = 8.5
    $wsMaster.Range("N9").HorizontalAlignment = -4108; $wsMaster.Range("N9").VerticalAlignment = -4108
    $wsMaster.Range("N9").Borders.LineStyle = 1; $wsMaster.Range("N9").Borders.Color = XL-RGB 186 230 253

    # Table Headers (Row 11): EXACT 14 approved columns + 3 discreet audit columns (O:Q)
    $masterCols = @(
        @{Name="Session ID"; Color=$C_NAVY; Width=14},
        @{Name="Emp Code"; Color=$C_GREEN; Width=11},
        @{Name="Emp Name"; Color=$C_GREEN; Width=18.5},
        @{Name="Designation"; Color=$C_GREEN; Width=21},
        @{Name="Department"; Color=$C_GREEN; Width=17.5},
        @{Name="Training Topic"; Color=$C_GREEN; Width=29},
        @{Name="Delivery Date"; Color=$C_GREEN; Width=13.5},
        @{Name="Training Type"; Color=$C_NAVY; Width=12.5},
        @{Name="Session Category"; Color=$C_NAVY; Width=16.5},
        @{Name="Role"; Color=$C_NAVY; Width=11.5},
        @{Name="Delivery / Presenter Min"; Color=$C_GREEN; Width=13.5},
        @{Name="Attendee Min"; Color=$C_GREEN; Width=11.5},
        @{Name="Remarks"; Color=$C_NAVY; Width=22},
        @{Name="Recorded At"; Color=$C_NAVY; Width=17.5},
        @{Name="Recorded By"; Color=$C_NAVY_MUTED; Width=14},
        @{Name="Record Status"; Color=$C_NAVY_MUTED; Width=13},
        @{Name="Source"; Color=$C_NAVY_MUTED; Width=12}
    )
    for ($c = 0; $c -lt $masterCols.Count; $c++) {
        $wsMaster.Cells.Item(11, $c + 1).Value2 = $masterCols[$c].Name
    }

    # Bulk-write all sample rows in ONE call!
    $lastMRow = 11 + $mRowCount
    Set-ExcelArray $excel $wsMaster.Range("A12:Q$lastMRow") $mData

    # Create real Excel Table tblMaster
    $tblMaster = $wsMaster.ListObjects.Add(1, $wsMaster.Range("A11:Q$lastMRow"), $null, 1)
    $tblMaster.Name = "tblMaster"
    $tblMaster.TableStyle = "TableStyleLight1"

    # Now safely assign structured-table formulas AFTER tblMaster exists!
    foreach ($k in $kpis) {
        if ($k.IsFormula) { $wsMaster.Range($k.Val.Split(":")[0]).Formula = $k.ValVal }
        if ($k.SubTxt.StartsWith("=")) { $wsMaster.Range($k.Sub.Split(":")[0]).Formula = $k.SubTxt }
    }
    $wsMaster.Range("N9").Formula = '="Showing "&SUBTOTAL(103,tblMaster[Session ID])&" of "&COUNTA(tblMaster[Session ID])'

    # Style header colors individually (Green=8 Req, Navy=6 Supporting, Slate=3 Audit)
    for ($c = 0; $c -lt $masterCols.Count; $c++) {
        $hc = $wsMaster.Cells.Item(11, $c + 1)
        $hc.Interior.Color = $masterCols[$c].Color
        $hc.Font.Color = $C_WHITE; $hc.Font.Bold = $true; $hc.Font.Size = 9.5
        $hc.WrapText = $true; $hc.HorizontalAlignment = -4108; $hc.VerticalAlignment = -4108
        $hc.Borders.LineStyle = 1; $hc.Borders.Color = $C_WHITE
        $wsMaster.Columns.Item($c + 1).ColumnWidth = [double]$masterCols[$c].Width
    }
    $wsMaster.Rows.Item(11).RowHeight = 32

    # Format data columns fast in bulk
    $wsMaster.Range("A12:Q$lastMRow").VerticalAlignment = -4108
    $wsMaster.Range("A12:Q$lastMRow").RowHeight = 20
    $wsMaster.Range("A12:B$lastMRow").Font.Bold = $true
    $wsMaster.Range("G12:G$lastMRow").NumberFormat = "dd-mmm-yyyy"
    $wsMaster.Range("H12:J$lastMRow").HorizontalAlignment = -4108
    $wsMaster.Range("K12:L$lastMRow").NumberFormat = "#,##0"
    $wsMaster.Range("K12:L$lastMRow").HorizontalAlignment = -4152
    $wsMaster.Range("N12:N$lastMRow").NumberFormat = "dd-mmm-yyyy hh:mm"
    $wsMaster.Range("O12:Q$lastMRow").Font.Color = $C_MUTED
    $wsMaster.Range("O12:Q$lastMRow").Font.Size = 9
    $wsMaster.Range("P12:Q$lastMRow").HorizontalAlignment = -4108

    # Conditional formatting badges (auto-applies to EVERY future saved row with zero slow VBA loops!)
    $fcInt = $wsMaster.Range("H12:H10000").FormatConditions.Add(1, 3, '="Internal"')
    $fcInt.Interior.Color = $C_HDRSLATE; $fcInt.Font.Color = $C_TEXT; $fcInt.Font.Bold = $true
    $fcExt = $wsMaster.Range("H12:H10000").FormatConditions.Add(1, 3, '="External"')
    $fcExt.Interior.Color = $C_LIGHTPURP; $fcExt.Font.Color = $C_PURPLE; $fcExt.Font.Bold = $true

    $fcTrn = $wsMaster.Range("I12:I10000").FormatConditions.Add(1, 3, '="Training Session"')
    $fcTrn.Interior.Color = $C_SKYBG; $fcTrn.Font.Color = $C_SKYTXT; $fcTrn.Font.Bold = $true
    $fcImp = $wsMaster.Range("I12:I10000").FormatConditions.Add(1, 3, '="Impact Session"')
    $fcImp.Interior.Color = $C_AMBERBG; $fcImp.Font.Color = $C_AMBERTXT; $fcImp.Font.Bold = $true

    $fcPrs = $wsMaster.Range("J12:J10000").FormatConditions.Add(1, 3, '="Presenter"')
    $fcPrs.Interior.Color = $C_LIGHTBLUE; $fcPrs.Font.Color = $C_BLUE; $fcPrs.Font.Bold = $true
    $fcAtt = $wsMaster.Range("J12:J10000").FormatConditions.Add(1, 3, '="Attendee"')
    $fcAtt.Interior.Color = $C_LIGHTGREEN; $fcAtt.Font.Color = $C_DARKGREEN; $fcAtt.Font.Bold = $true

    $fcVoid = $wsMaster.Range("P12:P10000").FormatConditions.Add(1, 3, '="Voided"')
    $fcVoid.Interior.Color = $C_REDBG; $fcVoid.Font.Color = $C_REDTXT; $fcVoid.Font.Bold = $true

    # Subtle yellow highlight on Rohit Sharma sample rows in SES-2026-001 (duplicate name demo!)
    $wsMaster.Range("A14:N16").Interior.Color = $C_YELLOWROW

    # Totals row right below? Enable native Excel Table TotalRow!
    $tblMaster.ShowTotals = $true
    $tblMaster.ListColumns.Item("Role").TotalsCalculation = 0
    $tblMaster.ListColumns.Item("Remarks").TotalsCalculation = 0
    $tblMaster.ListColumns.Item("Delivery / Presenter Min").TotalsCalculation = 1 # Sum
    $tblMaster.ListColumns.Item("Attendee Min").TotalsCalculation = 1 # Sum
    $tblMaster.TotalsRowRange.Item(1, 10).Value2 = "Total Min:"
    $tblMaster.TotalsRowRange.Interior.Color = $C_HDRSLATE
    $tblMaster.TotalsRowRange.Font.Bold = $true
    $tblMaster.TotalsRowRange.Font.Color = $C_TEXT
    $tblMaster.TotalsRowRange.Item(1, 11).Font.Color = $C_BLUE
    $tblMaster.TotalsRowRange.Item(1, 12).Font.Color = $C_TEAL

    $wsMaster.Activate(); $excel.ActiveWindow.DisplayGridlines = $false
    $excel.ActiveWindow.SplitRow = 11; $excel.ActiveWindow.FreezePanes = $true

    # -------------------------------------------------------------------------
    # SHEET 2: Attendance_Entry (Production Form + Unlimited Dynamic Lists)
    # -------------------------------------------------------------------------
    $wsEntry.Cells.Font.Name = "Calibri"; $wsEntry.Cells.Font.Size = 10
    $wsEntry.Range("A1:K2").Merge()
    $wsEntry.Range("A1").Value2 = "  TRAINING ATTENDANCE ENTRY FORM"
    $wsEntry.Range("A1:K2").Interior.Color = $C_DARKGREEN
    $wsEntry.Range("A1").Font.Color = $C_WHITE; $wsEntry.Range("A1").Font.Size = 17; $wsEntry.Range("A1").Font.Bold = $true
    $wsEntry.Range("A1").VerticalAlignment = -4108
    $wsEntry.Rows.Item(1).RowHeight = 22; $wsEntry.Rows.Item(2).RowHeight = 20

    $wsEntry.Range("A3:K3").Merge()
    $wsEntry.Range("A3").Value2 = "  Enter session details once  •  Add 1+ Presenter(s) & unlimited Attendees (500-employee master)  •  Save Attendance in one click."
    $wsEntry.Range("A3:K3").Interior.Color = $C_MINTBG; $wsEntry.Range("A3").Font.Color = $C_DARKGREEN; $wsEntry.Range("A3").Font.Italic = $true
    $wsEntry.Range("A3:K3").Borders.Item(9).LineStyle = 1; $wsEntry.Range("A3:K3").Borders.Item(9).Color = $C_BORDER
    $wsEntry.Rows.Item(3).RowHeight = 22; $wsEntry.Rows.Item(4).RowHeight = 10

    $wsEntry.Range("A5:F5").Merge(); $wsEntry.Range("A5").Value2 = "  1. SESSION DETAILS"
    $wsEntry.Range("A5:F5").Interior.Color = $C_NAVY; $wsEntry.Range("A5").Font.Color = $C_WHITE; $wsEntry.Range("A5").Font.Bold = $true; $wsEntry.Range("A5").VerticalAlignment = -4108
    $wsEntry.Range("H5:K5").Merge(); $wsEntry.Range("H5").Value2 = "  SESSION STATUS & ACTIONS  (Macros wired Day 2-3)"
    $wsEntry.Range("H5:K5").Interior.Color = $C_NAVY; $wsEntry.Range("H5").Font.Color = $C_WHITE; $wsEntry.Range("H5").Font.Bold = $true; $wsEntry.Range("H5").VerticalAlignment = -4108
    $wsEntry.Rows.Item(5).RowHeight = 24

    $formFields = @(
        @{Row=6; Label="Training Topic *"; Merge="C6:F6"},
        @{Row=7; Label="Delivery Date *"; Merge="C7:D7"},
        @{Row=8; Label="Duration (Hrs / Mins) *"; Merge=""},
        @{Row=9; Label="Training Type *"; Merge="C9:D9"},
        @{Row=10; Label="Session Category *"; Merge="C10:D10"},
        @{Row=11; Label="Remarks (Optional)"; Merge="C11:F11"}
    )
    foreach ($f in $formFields) {
        $rr = $f.Row
        $wsEntry.Range("A$rr:B$rr").Merge(); $wsEntry.Range("A$rr").Value2 = "  " + $f.Label
        $wsEntry.Range("A$rr:B$rr").Interior.Color = $C_HDRSLATE; $wsEntry.Range("A$rr").Font.Bold = $true; $wsEntry.Range("A$rr").VerticalAlignment = -4108
        $wsEntry.Range("A$rr:B$rr").Borders.LineStyle = 1; $wsEntry.Range("A$rr:B$rr").Borders.Color = $C_BORDER
        if ($f.Merge -ne "") {
            $wsEntry.Range($f.Merge).Merge()
            $wsEntry.Range($f.Merge).Interior.Color = $C_WHITE
            $wsEntry.Range($f.Merge).Borders.LineStyle = 1; $wsEntry.Range($f.Merge).Borders.Color = $C_BORDER
            $wsEntry.Range($f.Merge).VerticalAlignment = -4108
        }
        $wsEntry.Rows.Item($rr).RowHeight = 24
    }

    # Duration controls
    $wsEntry.Range("C8").Formula = "1"; $wsEntry.Range("C8").HorizontalAlignment = -4108
    $wsEntry.Range("C8").Borders.LineStyle = 1; $wsEntry.Range("C8").Borders.Color = $C_BORDER; $wsEntry.Range("C8").Interior.Color = $C_WHITE
    $wsEntry.Range("D8").Value2 = "hrs"; $wsEntry.Range("D8").HorizontalAlignment = -4108; $wsEntry.Range("D8").Interior.Color = $C_SLATEBG; $wsEntry.Range("D8").Font.Color = $C_MUTED
    $wsEntry.Range("E8").Formula = "0"; $wsEntry.Range("E8").HorizontalAlignment = -4108
    $wsEntry.Range("E8").Borders.LineStyle = 1; $wsEntry.Range("E8").Borders.Color = $C_BORDER; $wsEntry.Range("E8").Interior.Color = $C_WHITE
    $wsEntry.Range("F8").Formula = '=IF(OR(NOT(ISNUMBER(C8)),NOT(ISNUMBER(E8)),C8<0,E8<0),"Invalid",TEXT((C8*60)+E8,"0")&" mins total")'
    $wsEntry.Range("F8").HorizontalAlignment = -4108; $wsEntry.Range("F8").Interior.Color = $C_MINTBG; $wsEntry.Range("F8").Font.Color = $C_DARKGREEN; $wsEntry.Range("F8").Font.Bold = $true
    $wsEntry.Range("F8").Borders.LineStyle = 1; $wsEntry.Range("F8").Borders.Color = $C_BORDER

    # Default date via =DATE(...) (100% locale & COM-safe!)
    $today = (Get-Date).Date
    $wsEntry.Range("C7").Formula = "=DATE($($today.Year),$($today.Month),$($today.Day))"
    $wsEntry.Range("C7").NumberFormat = "dd-mmm-yyyy"
    $wsEntry.Range("C9").Value2 = "Internal"
    $wsEntry.Range("C10").Value2 = "Training Session"

    $wsEntry.Range("E7:F7").Merge(); $wsEntry.Range("E7").Value2 = "Format: dd-mmm-yyyy"; $wsEntry.Range("E7").Font.Size = 8.5; $wsEntry.Range("E7").Font.Color = $C_MUTED
    $wsEntry.Range("E9:F9").Merge(); $wsEntry.Range("E9").Value2 = "Internal or External"; $wsEntry.Range("E9").Font.Size = 8.5; $wsEntry.Range("E9").Font.Color = $C_MUTED
    $wsEntry.Range("E10:F10").Merge(); $wsEntry.Range("E10").Value2 = "Training Session or Impact Session"; $wsEntry.Range("E10").Font.Size = 8.5; $wsEntry.Range("E10").Font.Color = $C_MUTED

    # Dropdown validations driven by Config sheet!
    $wsEntry.Range("C9").Validation.Add(3, 1, 1, '=Config!$A$5:$A$6') | Out-Null
    $wsEntry.Range("C10").Validation.Add(3, 1, 1, '=Config!$B$5:$B$6') | Out-Null

    # Status / Action slots (H6:K11)
    $wsEntry.Range("H6:K6").Merge(); $wsEntry.Range("H6").Value2 = "  Ready  |  Connected to Employee_Master (500 employees)"
    $wsEntry.Range("H6:K6").Interior.Color = $C_MINTBG; $wsEntry.Range("H6").Font.Color = $C_DARKGREEN; $wsEntry.Range("H6").Font.Bold = $true; $wsEntry.Range("H6").VerticalAlignment = -4108
    $wsEntry.Range("H6:K6").Borders.LineStyle = 1; $wsEntry.Range("H6:K6").Borders.Color = $C_BORDER

    $wsEntry.Range("H7:K7").Merge(); $wsEntry.Range("H7").Formula = '="  Rows ready to save: "&(COUNTA(A17:A5000)+COUNTA(G17:G5000))&"  (Presenters: "&COUNTA(A17:A5000)&", Attendees: "&COUNTA(G17:G5000)&")"'
    $wsEntry.Range("H7:K7").Interior.Color = $C_SLATEBG; $wsEntry.Range("H7").Font.Color = $C_TEXT; $wsEntry.Range("H7").VerticalAlignment = -4108
    $wsEntry.Range("H7:K7").Borders.LineStyle = 1; $wsEntry.Range("H7:K7").Borders.Color = $C_BORDER

    # Styled placeholder action tiles (replaced/wired by real buttons on Day 2-3)
    $wsEntry.Range("H9:I9").Merge(); $wsEntry.Range("H9").Value2 = "SAVE ATTENDANCE"
    $wsEntry.Range("H9:I9").Interior.Color = $C_DARKGREEN; $wsEntry.Range("H9").Font.Color = $C_WHITE; $wsEntry.Range("H9").Font.Bold = $true; $wsEntry.Range("H9").HorizontalAlignment = -4108; $wsEntry.Range("H9").VerticalAlignment = -4108
    $wsEntry.Range("J9:K9").Merge(); $wsEntry.Range("J9").Value2 = "Clear Form"
    $wsEntry.Range("J9:K9").Interior.Color = $C_NAVY; $wsEntry.Range("J9").Font.Color = $C_WHITE; $wsEntry.Range("J9").Font.Bold = $true; $wsEntry.Range("J9").HorizontalAlignment = -4108; $wsEntry.Range("J9").VerticalAlignment = -4108

    $wsEntry.Range("H10:I10").Merge(); $wsEntry.Range("H10").Value2 = "View Master Log ->"
    $wsEntry.Range("H10:I10").Interior.Color = $C_MIDGREEN; $wsEntry.Range("H10").Font.Color = $C_WHITE; $wsEntry.Range("H10").Font.Bold = $true; $wsEntry.Range("H10").HorizontalAlignment = -4108; $wsEntry.Range("H10").VerticalAlignment = -4108
    $wsEntry.Range("J10:K10").Merge(); $wsEntry.Range("J10").Value2 = "Void Past Session"
    $wsEntry.Range("J10:K10").Interior.Color = $C_HDRSLATE; $wsEntry.Range("J10").Font.Color = $C_REDTXT; $wsEntry.Range("J10").Font.Bold = $true; $wsEntry.Range("J10").HorizontalAlignment = -4108; $wsEntry.Range("J10").VerticalAlignment = -4108
    $wsEntry.Range("J10:K10").Borders.LineStyle = 1; $wsEntry.Range("J10:K10").Borders.Color = $C_BORDER

    $wsEntry.Range("H11:K11").Merge(); $wsEntry.Range("H11").Value2 = "  Note: Buttons activate in Day 2-3 when VBA modules are compiled into .xlsm."
    $wsEntry.Range("H11").Font.Size = 8.5; $wsEntry.Range("H11").Font.Italic = $true; $wsEntry.Range("H11").Font.Color = $C_MUTED

    $wsEntry.Rows.Item(12).RowHeight = 12; $wsEntry.Rows.Item(13).RowHeight = 6

    # Dynamic Participant Sections (No Fixed Limit!)
    $wsEntry.Range("A14:E14").Merge(); $wsEntry.Range("A14").Value2 = "  PRESENTERS  (0 added — no limit)"
    $wsEntry.Range("A14:E14").Interior.Color = $C_BLUE; $wsEntry.Range("A14").Font.Color = $C_WHITE; $wsEntry.Range("A14").Font.Bold = $true; $wsEntry.Range("A14").VerticalAlignment = -4108
    $wsEntry.Range("G14:K14").Merge(); $wsEntry.Range("G14").Value2 = "  ATTENDEES  (0 added — no limit)"
    $wsEntry.Range("G14:K14").Interior.Color = $C_MIDGREEN; $wsEntry.Range("G14").Font.Color = $C_WHITE; $wsEntry.Range("G14").Font.Bold = $true; $wsEntry.Range("G14").VerticalAlignment = -4108
    $wsEntry.Rows.Item(14).RowHeight = 25

    # Action bar row 15
    $wsEntry.Range("A15:B15").Merge(); $wsEntry.Range("A15").Value2 = "+ Add Presenter(s)"
    $wsEntry.Range("A15:B15").Interior.Color = $C_LIGHTBLUE; $wsEntry.Range("A15").Font.Color = $C_BLUE; $wsEntry.Range("A15").Font.Bold = $true; $wsEntry.Range("A15").HorizontalAlignment = -4108; $wsEntry.Range("A15").VerticalAlignment = -4108
    $wsEntry.Range("C15").Value2 = "Remove Selected"; $wsEntry.Range("C15").Interior.Color = $C_REDBG; $wsEntry.Range("C15").Font.Color = $C_REDTXT; $wsEntry.Range("C15").Font.Bold = $true; $wsEntry.Range("C15").HorizontalAlignment = -4108; $wsEntry.Range("C15").VerticalAlignment = -4108

    $wsEntry.Range("G15:H15").Merge(); $wsEntry.Range("G15").Value2 = "+ Add Attendee(s)"
    $wsEntry.Range("G15:H15").Interior.Color = $C_LIGHTGREEN; $wsEntry.Range("G15").Font.Color = $C_DARKGREEN; $wsEntry.Range("G15").Font.Bold = $true; $wsEntry.Range("G15").HorizontalAlignment = -4108; $wsEntry.Range("G15").VerticalAlignment = -4108
    $wsEntry.Range("I15").Value2 = "Bulk Paste / CSV"; $wsEntry.Range("I15").Interior.Color = $C_SKYBG; $wsEntry.Range("I15").Font.Color = $C_SKYTXT; $wsEntry.Range("I15").Font.Bold = $true; $wsEntry.Range("I15").HorizontalAlignment = -4108; $wsEntry.Range("I15").VerticalAlignment = -4108
    $wsEntry.Range("J15").Value2 = "+ Add Dept"; $wsEntry.Range("J15").Interior.Color = $C_AMBERBG; $wsEntry.Range("J15").Font.Color = $C_AMBERTXT; $wsEntry.Range("J15").Font.Bold = $true; $wsEntry.Range("J15").HorizontalAlignment = -4108; $wsEntry.Range("J15").VerticalAlignment = -4108
    $wsEntry.Range("K15").Value2 = "Remove"; $wsEntry.Range("K15").Interior.Color = $C_REDBG; $wsEntry.Range("K15").Font.Color = $C_REDTXT; $wsEntry.Range("K15").Font.Bold = $true; $wsEntry.Range("K15").HorizontalAlignment = -4108; $wsEntry.Range("K15").VerticalAlignment = -4108
    $wsEntry.Rows.Item(15).RowHeight = 25

    $pHdrs = @("Emp Code","Emp Name","Designation","Department","Status")
    for ($c = 0; $c -lt 5; $c++) {
        $pc = $wsEntry.Cells.Item(16, 1 + $c); $pc.Value2 = $pHdrs[$c]; $pc.Interior.Color = $C_HDRSLATE; $pc.Font.Bold = $true; $pc.Borders.LineStyle = 1; $pc.Borders.Color = $C_BORDER; $pc.VerticalAlignment = -4108
        $ac = $wsEntry.Cells.Item(16, 7 + $c); $ac.Value2 = $pHdrs[$c]; $ac.Interior.Color = $C_HDRSLATE; $ac.Font.Bold = $true; $ac.Borders.LineStyle = 1; $ac.Borders.Color = $C_BORDER; $ac.VerticalAlignment = -4108
    }
    $wsEntry.Rows.Item(16).RowHeight = 24
    $entryWidths = @(12, 20, 20, 17, 10, 3, 12, 20, 20, 17, 12)
    for ($c = 0; $c -lt $entryWidths.Count; $c++) { $wsEntry.Columns.Item($c + 1).ColumnWidth = $entryWidths[$c] }
    $wsEntry.Activate(); $excel.ActiveWindow.DisplayGridlines = $false

    # -------------------------------------------------------------------------
    # SHEET 1: Dashboard (Live Management Summary Powered by Formulas!)
    # -------------------------------------------------------------------------
    $wsDash.Cells.Font.Name = "Calibri"; $wsDash.Cells.Font.Size = 10
    $wsDash.Range("A1:K2").Merge()
    $wsDash.Range("A1").Value2 = "  TRAINING ATTENDANCE DASHBOARD  (500-Employee Overview)"
    $wsDash.Range("A1:K2").Interior.Color = $C_DARKGREEN
    $wsDash.Range("A1").Font.Color = $C_WHITE; $wsDash.Range("A1").Font.Size = 17; $wsDash.Range("A1").Font.Bold = $true
    $wsDash.Range("A1").VerticalAlignment = -4108
    $wsDash.Rows.Item(1).RowHeight = 22; $wsDash.Rows.Item(2).RowHeight = 20

    $wsDash.Range("A3:K3").Merge()
    $wsDash.Range("A3").Value2 = "  Live metrics across Attendance_Master & Employee_Master  •  Excludes Voided records  •  Charts & Employee Transcript expand on Day 4"
    $wsDash.Range("A3:K3").Interior.Color = $C_MIDGREEN; $wsDash.Range("A3").Font.Color = $C_LIGHTGREEN; $wsDash.Range("A3").Font.Size = 9.5; $wsDash.Range("A3").VerticalAlignment = -4108
    $wsDash.Rows.Item(3).RowHeight = 20; $wsDash.Rows.Item(4).RowHeight = 10

    # Top KPI Strip (Rows 5-7)
    $dKpis = @(
        @{Rng="A5:B7"; L="ACTIVE SESSIONS"; V=[double]$uniqueSess; IsF=$false; S="15 sessions logged (Oct-Dec)"; C=$C_DARKGREEN},
        @{Rng="C5:D7"; L="ACTIVE RECORDS"; V='=COUNTIF(tblMaster[Record Status],"Active")'; IsF=$true; S="Presenter + Attendee rows"; C=$C_PURPLE},
        @{Rng="E5:F7"; L="WORKFORCE TRAINED"; V=[double]$uniqueEmps; IsF=$false; S='=TEXT(' + $uniqueEmps + '/COUNTIF(tblEmployees[Active Status],"Active"),"0.0%")&" of "&COUNTIF(tblEmployees[Active Status],"Active")&" active staff"'; C=$C_MIDGREEN},
        @{Rng="G5:H7"; L="DELIVERY HOURS"; V='=SUMIFS(tblMaster[Delivery / Presenter Min],tblMaster[Record Status],"Active")/60'; IsF=$true; S='=TEXT(SUMIFS(tblMaster[Delivery / Presenter Min],tblMaster[Record Status],"Active"),"#,##0")&" presenter mins"'; C=$C_BLUE},
        @{Rng="I5:K7"; L="LEARNING HOURS"; V='=SUMIFS(tblMaster[Attendee Min],tblMaster[Record Status],"Active")/60'; IsF=$true; S='=TEXT(SUMIFS(tblMaster[Attendee Min],tblMaster[Record Status],"Active"),"#,##0")&" attendee mins"'; C=$C_TEAL}
    )
    $wsDash.Rows.Item(5).RowHeight = 16; $wsDash.Rows.Item(6).RowHeight = 28; $wsDash.Rows.Item(7).RowHeight = 16; $wsDash.Rows.Item(8).RowHeight = 12
    foreach ($dk in $dKpis) {
        $parts = $dk.Rng.Split(":")
        $c1 = $parts[0] -replace '\d',''; $c2 = $parts[1] -replace '\d',''
        $wsDash.Range("${c1}5:${c2}5").Merge(); $wsDash.Range("${c1}6:${c2}6").Merge(); $wsDash.Range("${c1}7:${c2}7").Merge()
        $box = $wsDash.Range($dk.Rng)
        $box.Interior.Color = $C_WHITE
        $box.Borders.Item(7).LineStyle = 1; $box.Borders.Item(7).Weight = 4; $box.Borders.Item(7).Color = $dk.C
        $box.Borders.Item(8).LineStyle = 1; $box.Borders.Item(8).Color = $C_BORDER
        $box.Borders.Item(9).LineStyle = 1; $box.Borders.Item(9).Color = $C_BORDER
        $box.Borders.Item(10).LineStyle = 1; $box.Borders.Item(10).Color = $C_BORDER

        $wsDash.Range("${c1}5").Value2 = "  " + $dk.L; $wsDash.Range("${c1}5").Font.Size = 8; $wsDash.Range("${c1}5").Font.Bold = $true; $wsDash.Range("${c1}5").Font.Color = $C_MUTED
        $vc = $wsDash.Range("${c1}6")
        if ($dk.IsF) { $vc.Formula = $dk.V } else { $vc.Formula = [string]$dk.V }
        $vc.Font.Size = 19; $vc.Font.Bold = $true; $vc.Font.Color = $C_TEXT; $vc.IndentLevel = 1
        $vc.NumberFormat = if ($dk.L -like "*HOURS*") { "#,##0.0" } else { "#,##0" }
        $sc = $wsDash.Range("${c1}7")
        if ($dk.S.StartsWith("=")) { $sc.Formula = $dk.S } else { $sc.Value2 = "  " + $dk.S }
        $sc.Font.Size = 8.5; $sc.Font.Color = $C_MUTED
    }

    # Department Summary Table (A9:E20) — Live SUMIFS / COUNTIFS!
    $wsDash.Range("A9:E9").Merge(); $wsDash.Range("A9").Value2 = "  TRAINING HOURS BY DEPARTMENT"
    $wsDash.Range("A9:E9").Interior.Color = $C_NAVY; $wsDash.Range("A9").Font.Color = $C_WHITE; $wsDash.Range("A9").Font.Bold = $true; $wsDash.Range("A9").VerticalAlignment = -4108
    $wsDash.Rows.Item(9).RowHeight = 24
    $dHdrs = @("Department","Active Staff","Presenter Hrs","Attendee Hrs","Total Rows")
    for ($c = 0; $c -lt 5; $c++) {
        $hc = $wsDash.Cells.Item(10, 1 + $c)
        $hc.Value2 = $dHdrs[$c]; $hc.Interior.Color = $C_HDRSLATE; $hc.Font.Bold = $true; $hc.HorizontalAlignment = -4108; $hc.Borders.LineStyle = 1; $hc.Borders.Color = $C_BORDER
    }
    $wsDash.Rows.Item(10).RowHeight = 22
    for ($i = 0; $i -lt $departments.Count; $i++) {
        $rr = 11 + $i
        $wsDash.Cells.Item($rr, 1).Value2 = $departments[$i]
        $wsDash.Cells.Item($rr, 2).Formula = "=COUNTIFS(tblEmployees[Department],A$rr,tblEmployees[Active Status],`"Active`")"
        $wsDash.Cells.Item($rr, 3).Formula = "=SUMIFS(tblMaster[Delivery / Presenter Min],tblMaster[Department],A$rr,tblMaster[Record Status],`"Active`")/60"
        $wsDash.Cells.Item($rr, 4).Formula = "=SUMIFS(tblMaster[Attendee Min],tblMaster[Department],A$rr,tblMaster[Record Status],`"Active`")/60"
        $wsDash.Cells.Item($rr, 5).Formula = "=COUNTIFS(tblMaster[Department],A$rr,tblMaster[Record Status],`"Active`")"
        $rng = $wsDash.Range("A$rr:E$rr")
        $rng.Borders.LineStyle = 1; $rng.Borders.Color = $C_BORDER_LT
        $rng.Interior.Color = if ($i % 2 -eq 1) { $C_SLATEBG } else { $C_WHITE }
        $wsDash.Cells.Item($rr, 2).NumberFormat = "#,##0"; $wsDash.Cells.Item($rr, 5).NumberFormat = "#,##0"
        $wsDash.Cells.Item($rr, 3).NumberFormat = "#,##0.0"; $wsDash.Cells.Item($rr, 4).NumberFormat = "#,##0.0"
        $wsDash.Rows.Item($rr).RowHeight = 20
    }
    # Department Totals Row 21
    $wsDash.Cells.Item(21, 1).Value2 = "Total"
    $wsDash.Cells.Item(21, 2).Formula = "=SUM(B11:B20)"
    $wsDash.Cells.Item(21, 3).Formula = "=SUM(C11:C20)"; $wsDash.Cells.Item(21, 3).NumberFormat = "#,##0.0"
    $wsDash.Cells.Item(21, 4).Formula = "=SUM(D11:D20)"; $wsDash.Cells.Item(21, 4).NumberFormat = "#,##0.0"
    $wsDash.Cells.Item(21, 5).Formula = "=SUM(E11:E20)"
    $wsDash.Range("A21:E21").Interior.Color = $C_HDRSLATE; $wsDash.Range("A21:E21").Font.Bold = $true
    $wsDash.Range("A21:E21").Borders.LineStyle = 1; $wsDash.Range("A21:E21").Borders.Color = $C_BORDER
    $wsDash.Rows.Item(21).RowHeight = 22

    # Training Type x Session Category Matrix (G9:K14)
    $wsDash.Range("G9:K9").Merge(); $wsDash.Range("G9").Value2 = "  BREAKDOWN: TYPE x CATEGORY"
    $wsDash.Range("G9:K9").Interior.Color = $C_NAVY; $wsDash.Range("G9").Font.Color = $C_WHITE; $wsDash.Range("G9").Font.Bold = $true; $wsDash.Range("G9").VerticalAlignment = -4108
    $mHdrs = @("Training Type","Session Category","Active Rows","Presenter Hrs","Attendee Hrs")
    for ($c = 0; $c -lt 5; $c++) {
        $hc = $wsDash.Cells.Item(10, 7 + $c)
        $hc.Value2 = $mHdrs[$c]; $hc.Interior.Color = $C_HDRSLATE; $hc.Font.Bold = $true; $hc.HorizontalAlignment = -4108; $hc.Borders.LineStyle = 1; $hc.Borders.Color = $C_BORDER
    }
    $combos = @(
        @("Internal","Training Session"),
        @("Internal","Impact Session"),
        @("External","Training Session"),
        @("External","Impact Session")
    )
    for ($i = 0; $i -lt 4; $i++) {
        $rr = 11 + $i
        $wsDash.Cells.Item($rr, 7).Value2 = $combos[$i][0]
        $wsDash.Cells.Item($rr, 8).Value2 = $combos[$i][1]
        $wsDash.Cells.Item($rr, 9).Formula = "=COUNTIFS(tblMaster[Training Type],G$rr,tblMaster[Session Category],H$rr,tblMaster[Record Status],`"Active`")"
        $wsDash.Cells.Item($rr, 10).Formula = "=SUMIFS(tblMaster[Delivery / Presenter Min],tblMaster[Training Type],G$rr,tblMaster[Session Category],H$rr,tblMaster[Record Status],`"Active`")/60"
        $wsDash.Cells.Item($rr, 11).Formula = "=SUMIFS(tblMaster[Attendee Min],tblMaster[Training Type],G$rr,tblMaster[Session Category],H$rr,tblMaster[Record Status],`"Active`")/60"
        $wsDash.Range("G$rr:K$rr").Borders.LineStyle = 1; $wsDash.Range("G$rr:K$rr").Borders.Color = $C_BORDER_LT
        $wsDash.Range("G$rr:K$rr").Interior.Color = if ($i % 2 -eq 1) { $C_SLATEBG } else { $C_WHITE }
        $wsDash.Cells.Item($rr, 10).NumberFormat = "#,##0.0"; $wsDash.Cells.Item($rr, 11).NumberFormat = "#,##0.0"
    }

    # Add a native Excel bar chart for Attendee Hours by Department (G16:K28)!
    $chartObj = $wsDash.ChartObjects().Add($wsDash.Range("G16").Left, $wsDash.Range("G16").Top, 420, 210)
    $chart = $chartObj.Chart
    $chart.ChartType = 51 # xlColumnClustered
    $chart.SetSourceData($wsDash.Range("A10:A20,C10:D20"))
    $chart.HasTitle = $true
    $chart.ChartTitle.Text = "Presenter vs Attendee Hours by Department"
    $chart.ChartTitle.Font.Size = 11
    $chart.SeriesCollection(1).Format.Fill.ForeColor.RGB = $C_BLUE
    $chart.SeriesCollection(2).Format.Fill.ForeColor.RGB = $C_TEAL
    $chart.HasLegend = $true
    $chart.Legend.Position = -4107 # xlBottom

    $dashWidths = @(20, 13, 13, 13, 11, 3, 14, 17, 12, 13, 13)
    for ($c = 0; $c -lt $dashWidths.Count; $c++) { $wsDash.Columns.Item($c + 1).ColumnWidth = $dashWidths[$c] }
    $wsDash.Activate(); $excel.ActiveWindow.DisplayGridlines = $false

    # -------------------------------------------------------------------------
    # SHEET 6: Instructions_&_Tests (User Guide + Admin Guide + 16 Test Cases)
    # -------------------------------------------------------------------------
    $wsGuide.Cells.Font.Name = "Calibri"; $wsGuide.Cells.Font.Size = 10
    $wsGuide.Range("A1:E2").Merge()
    $wsGuide.Range("A1").Value2 = "  USER GUIDE, ADMIN NOTES & 16-CASE ACCEPTANCE CHECKLIST"
    $wsGuide.Range("A1:E2").Interior.Color = $C_NAVY; $wsGuide.Range("A1").Font.Color = $C_WHITE; $wsGuide.Range("A1").Font.Size = 15; $wsGuide.Range("A1").Font.Bold = $true; $wsGuide.Range("A1").VerticalAlignment = -4108
    $wsGuide.Rows.Item(1).RowHeight = 20; $wsGuide.Rows.Item(2).RowHeight = 18

    $wsGuide.Range("A4:E4").Merge(); $wsGuide.Range("A4").Value2 = "  HOW IT WORKS (500-EMPLOYEE PRODUCTION EDITION)"
    $wsGuide.Range("A4:E4").Interior.Color = $C_DARKGREEN; $wsGuide.Range("A4").Font.Color = $C_WHITE; $wsGuide.Range("A4").Font.Bold = $true; $wsGuide.Rows.Item(4).RowHeight = 23

    $guideLines = @(
        "• Daily Use: Enter session details on Attendance_Entry -> add 1+ Presenter(s) & unlimited Attendees -> click Save Attendance once.",
        "• Multiple Sessions Allowed: Any employee can attend or present as many different sessions as needed (duplicates are blocked only inside the same session & role).",
        "• Value Snapshots: Emp Name, Designation & Department are saved as values inside Attendance_Master so future promotions never alter past training history.",
        "• Audit Columns (O:Q): Recorded By, Record Status (Active/Voided) & Source sit cleanly to the right of the 14 primary columns.",
        "• Shared Drive / OneDrive Note: Excel desktop allows one writer at a time. Day 2 adds a Read-Only lock check so users can never silently lose data.",
        "• Next Steps: Day 2 adds fast VBA caching/validation/save; Day 3 adds live-search picker, bulk paste, dept quick-add & HR sync; Day 4 adds audit/backup/exports & QA tests."
    )
    for ($i = 0; $i -lt $guideLines.Count; $i++) {
        $rr = 5 + $i
        $wsGuide.Range("A$rr:E$rr").Merge()
        $wsGuide.Range("A$rr").Value2 = "  " + $guideLines[$i]
        $wsGuide.Range("A$rr").WrapText = $true; $wsGuide.Range("A$rr").VerticalAlignment = -4108
        $wsGuide.Range("A$rr:E$rr").Interior.Color = if ($i % 2 -eq 0) { $C_WHITE } else { $C_SLATEBG }
        $wsGuide.Range("A$rr:E$rr").Borders.LineStyle = 1; $wsGuide.Range("A$rr:E$rr").Borders.Color = $C_BORDER_LT
        $wsGuide.Rows.Item($rr).RowHeight = 26
    }

    $wsGuide.Range("A12:E12").Merge(); $wsGuide.Range("A12").Value2 = "  ACCEPTANCE & 500-EMPLOYEE SCALE TEST CHECKLIST (16 CASES)"
    $wsGuide.Range("A12:E12").Interior.Color = $C_NAVY; $wsGuide.Range("A12").Font.Color = $C_WHITE; $wsGuide.Range("A12").Font.Bold = $true; $wsGuide.Rows.Item(12).RowHeight = 23

    $tcHdrs = @("Test ID","Scenario","How to Verify","Expected Result","Status")
    for ($c = 0; $c -lt 5; $c++) {
        $hc = $wsGuide.Cells.Item(13, 1 + $c)
        $hc.Value2 = $tcHdrs[$c]; $hc.Interior.Color = $C_DARKGREEN; $hc.Font.Color = $C_WHITE; $hc.Font.Bold = $true
        $hc.HorizontalAlignment = if ($c -eq 0 -or $c -eq 4) { -4108 } else { -4131 }
        $hc.Borders.LineStyle = 1; $hc.Borders.Color = $C_GREEN
    }
    $wsGuide.Rows.Item(13).RowHeight = 23

    $tests = @(
        @("TC-01","1 Presenter + 5+ Attendees","Save a session with 1 presenter and 5 attendees","All 6 rows saved under 1 Session ID with split minutes","Pending"),
        @("TC-02","Multiple Presenters (2+)","Save a session with 3 presenters","Every presenter gets full Delivery/Presenter Min & 0 Attendee Min","Pending"),
        @("TC-03","Large Townhall (250+ Attendees)","Add 250 active employees & click Save once","Saved cleanly in <2 sec via bulk array write; zero row cap","Pending"),
        @("TC-04","Same Employee Multiple Sessions","Add Rohit Sharma (EMP1018) to a brand new topic/date","Allowed cleanly; appears under new Session ID","Pending"),
        @("TC-05","Duplicate Name Disambiguation","Search 'Rohit Sharma' in picker (3 matches)","Shows Emp Code, Dept & Designation for all 3","Pending"),
        @("TC-06","Duplicate Emp Code + Role","Try adding same employee twice as Attendee in 1 session","Blocked with clear duplicate warning","Pending"),
        @("TC-07","Double-Click Save Prevention","Click Save twice on same session","Second click blocked; zero duplicate rows created","Pending"),
        @("TC-08","Missing Mandatory Fields","Leave Topic/Type/Category/Presenter/Attendee blank","Blocked listing missing field(s)","Pending"),
        @("TC-09","Invalid Duration","Set Hrs=0 & Mins=0, negative, or text","Blocked with Invalid Duration warning","Pending"),
        @("TC-10","Inactive Employee Blocked","Pick EMP1044 (Inactive) via 'Show Inactive' toggle","Blocked from adding/saving","Pending"),
        @("TC-11","Ambiguous Name in Bulk CSV","Paste duplicate name without Emp Code","Flagged as Ambiguous; never guesses wrong person","Pending"),
        @("TC-12","Add Whole Department","Use Quick-Add for 'Operations'","All Active Operations staff added in 1 click","Pending"),
        @("TC-13","HR Employee Master Sync","Import updated CSV with 1 joiner + 1 exit + 1 promo","Adds joiner, updates promo, marks exit Inactive safely","Pending"),
        @("TC-14","Void Past Session (Audit)","Void a saved session with reason","Rows marked Voided; excluded from active KPIs & Dashboard","Pending"),
        @("TC-15","Read-Only File Lock Guard","Open copy as Read-Only & click Save","Blocked with friendly file-lock message","Pending"),
        @("TC-16","Filter & Export (.xlsx / .csv)","Filter External Impact Sessions -> export XLSX & CSV","Exports match visible/full master accurately","Pending")
    )
    for ($i = 0; $i -lt $tests.Count; $i++) {
        $rr = 14 + $i
        for ($c = 0; $c -lt 5; $c++) { $wsGuide.Cells.Item($rr, 1 + $c).Value2 = $tests[$i][$c] }
        $rng = $wsGuide.Range("A$rr:E$rr")
        $rng.WrapText = $true; $rng.VerticalAlignment = -4108
        $rng.Borders.LineStyle = 1; $rng.Borders.Color = $C_BORDER_LT
        $rng.Interior.Color = if ($i % 2 -eq 1) { $C_SLATEBG } else { $C_WHITE }
        $wsGuide.Cells.Item($rr, 1).Font.Bold = $true; $wsGuide.Cells.Item($rr, 1).HorizontalAlignment = -4108
        $wsGuide.Cells.Item($rr, 5).HorizontalAlignment = -4108; $wsGuide.Cells.Item($rr, 5).Interior.Color = $C_AMBERBG; $wsGuide.Cells.Item($rr, 5).Font.Color = $C_AMBERTXT; $wsGuide.Cells.Item($rr, 5).Font.Bold = $true
        $wsGuide.Rows.Item($rr).RowHeight = 26
    }
    $wsGuide.Range("E14:E29").Validation.Add(3, 1, 1, "Pending,Pass,Fail") | Out-Null
    $gWidths = @(10, 28, 40, 44, 12)
    for ($c = 0; $c -lt $gWidths.Count; $c++) { $wsGuide.Columns.Item($c + 1).ColumnWidth = $gWidths[$c] }
    $wsGuide.Activate(); $excel.ActiveWindow.DisplayGridlines = $false

    # Force full formula calculation & verify ZERO formula errors across all 6 sheets!
    $excel.CalculateFull()
    $errorCells = New-Object System.Collections.ArrayList
    foreach ($sh in $wb.Sheets) {
        $ur = $sh.UsedRange
        foreach ($cell in $ur) {
            if ($cell.HasFormula) {
                $t = $cell.Text
                if ($t -match '^#(REF!|DIV/0!|VALUE!|NAME\?|N/A|NUM!|NULL!)') {
                    $null = $errorCells.Add("$($sh.Name)!$($cell.Address($false,$false)) = $t")
                }
            }
        }
    }
    if ($errorCells.Count -gt 0) {
        Write-Output "FORMULA_ERRORS_FOUND:"
        $errorCells | ForEach-Object { Write-Output "  $_" }
    } else {
        Write-Output "FORMULA_CHECK: CLEAN (0 errors across all 6 sheets)"
    }

    # Export visual PDF previews (Attendance_Master 1-page wide + Dashboard 1-page)
    $wsMaster.PageSetup.Orientation = 2 # xlLandscape
    $wsMaster.PageSetup.Zoom = $false
    $wsMaster.PageSetup.FitToPagesWide = 1
    $wsMaster.PageSetup.FitToPagesTall = 1
    $wsMaster.PageSetup.PrintArea = "A1:N30" # Show banner, KPIs, filter bar, headers + first 19 rows matching mockup!
    $wsMaster.ExportAsFixedFormat(0, $previewMasterPdf)
    $wsMaster.PageSetup.PrintArea = ""

    $wsDash.PageSetup.Orientation = 2
    $wsDash.PageSetup.Zoom = $false
    $wsDash.PageSetup.FitToPagesWide = 1
    $wsDash.PageSetup.FitToPagesTall = 1
    $wsDash.ExportAsFixedFormat(0, $previewDashPdf)

    # Set Attendance_Master active on open for immediate wow factor
    $wsMaster.Activate()
    $wb.SaveAs($xlsxPath, 51) # xlOpenXMLWorkbook
    $wb.Close($false)
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null

    Write-Output "SAVED_XLSX=$xlsxPath"
    Write-Output "DAY1_BUILD_OK"
} catch {
    Write-Output "BUILD_ERR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"
    if ($excel) {
        $excel.DisplayAlerts = $false
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    exit 1
}
