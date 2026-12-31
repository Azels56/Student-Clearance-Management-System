<#
    verify-markdialog.ps1 -- unattended check of the Confirm panel.

    Seeds one TEST-001 student, then lets basApp.fnVerifyMarkPanel drive
    the real front-end from inside Access: sign in as the Dean, open the
    clearance grid, and put frmMarkClearance through every path a person
    can take -- Confirm with a remark, Confirm on Not cleared with an
    EMPTY remark (must refuse), Cancel (must write nothing) -- checking
    MySQL after each step. The function returns a report; this script
    prints it and fails the run if any line reads FAIL.

    The work lives in VBA rather than here because PowerShell binds to the
    early-bound Access interop, where the collections (Forms, Controls)
    are indexers that cannot be called, and Application.Run cannot marshal
    string arguments over COM at all. Inside Access none of that applies.

    The database is left empty again afterwards unless -KeepStudent.

    Usage:
        .\verify-markdialog.ps1
        .\verify-markdialog.ps1 -KeepStudent      # leave TEST-001 in place
#>

[CmdletBinding()]
param(
    [string] $AccdbPath,
    [string] $MysqlExe = 'C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe',
    [string] $DbHost = '127.0.0.1',
    [int]    $Port = 3306,
    [string] $DbUser = 'clearance_app',
    [string] $DbPass = 'CHANGE_ME_LOCAL_PASS',
    [string] $TestStudentNo = 'TEST-001',
    [switch] $KeepStudent
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $AccdbPath) { $AccdbPath = Join-Path $here 'ClearanceSystem.accdb' }
$dbDir = Join-Path (Split-Path -Parent $here) 'database'

function Mysql {
    param([string] $Sql)
    # mysql prints "Using a password on the command line" to stderr, and with
    # ErrorActionPreference = Stop PowerShell turns any native stderr record
    # into a terminating error. Step around it for the duration of the call.
    $prev = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        $out = & $MysqlExe --no-defaults -h $DbHost -P $Port -u $DbUser "-p$DbPass" `
                           --default-character-set=utf8mb4 --batch --skip-column-names -e $Sql 2>&1
    } finally {
        $ErrorActionPreference = $prev
    }
    ($out | Where-Object { $_ -notmatch 'Using a password' }) -join "`n"
}

if (-not (Test-Path $AccdbPath)) { throw "No front-end at $AccdbPath -- run Build-AccessFrontend.ps1 first." }

# ---------------------------------------------------------------------
# Refuse to run against a database that holds real students.
#
# This script finishes by running 07_clear_data.sql, which deletes every
# student, clearance, sign-off, log row and reminder. Right for the empty
# database the build creates; catastrophic for a live one. The header above
# has always said so, and run-harnesses.ps1 claimed the opposite about this
# file for a while, which is how verify-sms.ps1 came to be run against the
# school's own data and empty it. Both scripts now ask first.
#
# -KeepStudent skips the clearing step entirely, so it is allowed through.
# ---------------------------------------------------------------------
if (-not $KeepStudent) {
    $real = Mysql "USE clearance_db; SELECT COUNT(*) FROM students WHERE student_no NOT LIKE 'TEST-%' AND student_no NOT LIKE 'ZZ-%';"
    $n = 0
    if ($real -match '(\d+)') { $n = [int]$Matches[1] }
    if ($n -gt 0) {
        Write-Host ''
        Write-Host "REFUSING TO RUN: this database holds $n real student record(s)." -ForegroundColor Red
        Write-Host ''
        Write-Host 'This script ends by running 07_clear_data.sql, which DELETES every' -ForegroundColor Yellow
        Write-Host 'student, clearance, sign-off, activity log row and reminder.' -ForegroundColor Yellow
        Write-Host ''
        Write-Host 'Take a dump first, point it at an empty database, or run it with' -ForegroundColor Yellow
        Write-Host '-KeepStudent, which checks the panel but leaves the records alone.' -ForegroundColor Yellow
        throw "Refusing to clear $n real student record(s) out of clearance_db."
    }
}

Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Seconds 2

# ---------------------------------------------------------------------
# A fresh test student. The trigger enrols it in the current term and
# gives it one PENDING row per office, so the grid has a real row to act on.
# ---------------------------------------------------------------------
Write-Host ''
Write-Host "Seeding $TestStudentNo..." -ForegroundColor Cyan
Mysql "USE clearance_db; DELETE FROM students WHERE student_no = '$TestStudentNo';" | Out-Null
Mysql ("USE clearance_db; INSERT INTO students (student_no, last_name, first_name, " +
       "course_id, year_level) VALUES ('$TestStudentNo', 'Test', 'Student', " +
       "(SELECT course_id FROM courses WHERE code='BSIT'), 4);") | Out-Null
$details = Mysql "USE clearance_db; SELECT COUNT(*) FROM clearance_signoffs cd JOIN clearances c ON c.clearance_id=cd.clearance_id JOIN students s ON s.student_id=c.student_id WHERE s.student_no='$TestStudentNo';"
if ($details.Trim() -ne '5') { throw "Seeding failed: expected 5 office rows, got '$details'." }
Write-Host "  seeded, auto-enrolled with 5 PENDING office rows" -ForegroundColor Green

# ---------------------------------------------------------------------
# Let Access do the driving.
# ---------------------------------------------------------------------
$report = $null
$access = $null
try {
    Write-Host ''
    Write-Host 'Running the harness inside Access...' -ForegroundColor Cyan
    $access = New-Object -ComObject Access.Application
    $access.Visible = $true
    $access.OpenCurrentDatabase($AccdbPath)
    $report = $access.Run('fnVerifyMarkPanel')
}
finally {
    if ($access) {
        try { $access.Quit(2) } catch { }     # acQuitSaveNone
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($access)
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Start-Sleep -Seconds 2
    Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force
}

Write-Host ''
Write-Host '--- fnVerifyMarkPanel report ---' -ForegroundColor Cyan
Write-Host $report
$failed = ($report -split "`n" | Where-Object { $_ -match '^\s+FAIL' }).Count

# ---------------------------------------------------------------------
# Back to an empty, working system -- the state the project is delivered in.
# ---------------------------------------------------------------------
if ($KeepStudent) {
    Write-Host ''
    Write-Host "$TestStudentNo left in place (-KeepStudent)." -ForegroundColor Yellow
} else {
    Write-Host ''
    Write-Host 'Clearing the records again...' -ForegroundColor Cyan
    $clear = Join-Path $dbDir '07_clear_data.sql'
    # cmd, not PowerShell: PS 5.1 has no '<' redirection, and piping the file
    # through Get-Content would re-encode it and lose the UTF-8 in 07's notes.
    $out = cmd /c "`"$MysqlExe`" --no-defaults -h $DbHost -P $Port -u $DbUser `"-p$DbPass`" --default-character-set=utf8mb4 < `"$clear`" 2>&1"
    $out = $out | Where-Object { $_ -notmatch 'Using a password' }
    # The AUTO_INCREMENT resets at the end of 07 need root; losing them is
    # documented and costs only an id gap, so they are not a failure here.
    $bad = @($out | Where-Object { $_ -match '^ERROR' -and $_ -notmatch 'ALTER command denied' })
    if ($bad.Count -gt 0) { throw ("07_clear_data.sql reported: " + ($bad -join '; ')) }
    $left = Mysql "USE clearance_db; SELECT CONCAT((SELECT COUNT(*) FROM students), '/', (SELECT COUNT(*) FROM clearances), '/', (SELECT COUNT(*) FROM activity_logs));"
    Write-Host "  records left: $left  (students/clearances/logs)" -ForegroundColor Green
}

Write-Host ''
if ($failed -eq 0) {
    Write-Host 'Confirm-panel verification passed.' -ForegroundColor Green
} else {
    Write-Host "$failed check(s) FAILED. See the report above." -ForegroundColor Red
    exit 1
}
