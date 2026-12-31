<#
    verify-sms.ps1 -- unattended end-to-end check of the SMS gateway path.

    A real SMS needs a phone, and an unattended run cannot ask the user to
    hold one. So this script stands in for it: it seeds TEST-001, starts a
    one-room HTTP stub on 127.0.0.1:9099 that records what it is asked to
    send and answers 200 OK, then runs basBuilder.fnVerifySms inside
    Access with the sender aimed at the stub through gSmsUrlTest.

    When the smoke clears it checks BOTH sides of the wire:
      * the stub's log -- the phone number arrived digits-only, and the
        message arrived percent-encoded, ampersand and angle brackets and
        all;
      * MySQL -- reminders carries the row with a note that says it
        was sent, not merely recorded.

    It leaves the database empty again afterwards: 07_clear_data.sql.

    Usage:
        .\verify-sms.ps1
        .\verify-sms.ps1 -KeepStudent     # leave TEST-001 in place
#>

[CmdletBinding()]
param(
    [string] $AccdbPath,
    [string] $MysqlExe = 'C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe',
    [string] $DbHost = '127.0.0.1',
    [int]    $Port = 3306,
    [string] $DbUser = 'clearance_app',
    [string] $DbPass = 'CHANGE_ME_LOCAL_PASS',
    [int]    $StubPort = 9099,
    [switch] $KeepStudent
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $AccdbPath) { $AccdbPath = Join-Path $here 'ClearanceSystem.accdb' }
$dbDir = Join-Path (Split-Path -Parent $here) 'database'
$stubLog = Join-Path $env:TEMP 'sms-stub.log'
$stubPs  = Join-Path $env:TEMP 'sms-stub.ps1'

$script:Failures = 0
$script:Checks = 0

function Check {
    param([string] $What, [bool] $Ok, [string] $Detail = '')
    $script:Checks++
    if ($Ok) {
        Write-Host ("  PASS  " + $What) -ForegroundColor Green
    } else {
        $script:Failures++
        Write-Host ("  FAIL  " + $What) -ForegroundColor Red
        if ($Detail) { Write-Host ("        " + $Detail) -ForegroundColor DarkRed }
    }
}

function Mysql {
    param([string] $Sql)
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
# student, clearance, sign-off, log row and reminder. That is exactly right for
# the empty database the build creates. It is catastrophic for a live one, and
# it happened: run against the school's own data, it emptied it. Nothing was
# lost only because a full dump from earlier the same day happened to exist.
#
# verify-markdialog.ps1 carries this warning in its header and does NOT clear.
# This one does clear, so it asks first.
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
        Write-Host 'Either take a dump first:' -ForegroundColor Yellow
        Write-Host '    mysqldump --login-path=clearance --routines --single-transaction \' -ForegroundColor Gray
        Write-Host '        --databases clearance_db > backup-clearance_db-<date>.sql' -ForegroundColor Gray
        Write-Host 'or point it at an empty database, or run it with -KeepStudent,' -ForegroundColor Yellow
        Write-Host 'which checks the sender but leaves the records alone.' -ForegroundColor Yellow
        throw "Refusing to clear $n real student record(s) out of clearance_db."
    }
}

# ---------------------------------------------------------------------
# The stub. A raw TcpListener, not HttpListener: HttpListener needs a URL
# reservation unless it runs elevated, and a listener on the loopback needs
# nothing at all. It reads one request line, logs it, says 200 OK.
# ---------------------------------------------------------------------
$stubCode = @"
Remove-Item -Path '$stubLog' -Force -ErrorAction SilentlyContinue
`$l = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $StubPort)
`$l.Start()
while (`$true) {
    `$c = `$l.AcceptTcpClient()
    try {
        `$s = `$c.GetStream()
        `$sr = New-Object System.IO.StreamReader(`$s)
        `$line = `$sr.ReadLine()
        if (`$line) { Add-Content -Path '$stubLog' -Value `$line }
        `# Drain the header block before answering: closing on a client that is
        `# still writing gets a reset instead of a response, and WinHttp would
        `# report a dead gateway that was actually alive.
        while (`$true) { `$h = `$sr.ReadLine(); if (-not `$h -or `$h -eq '') { break } }
        `$body = [System.Text.Encoding]::ASCII.GetBytes('OK')
        `$hdr = [System.Text.Encoding]::ASCII.GetBytes("HTTP/1.1 200 OK``r``nContent-Length: 2``r``nConnection: close``r``n``r``n")
        `$s.Write(`$hdr, 0, `$hdr.Length)
        `$s.Write(`$body, 0, `$body.Length)
        `$s.Flush()
        `$c.Client.Shutdown([System.Net.Sockets.SocketShutdown]::Send)
    } catch { }
    Start-Sleep -Milliseconds 50
    `$c.Close()
}
"@
Set-Content -Path $stubPs -Value $stubCode -Encoding ASCII

Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Seconds 2

Write-Host ''
Write-Host "Starting the SMS stub on 127.0.0.1:$StubPort..." -ForegroundColor Cyan
$stub = Start-Process powershell -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$stubPs`"" -WindowStyle Hidden -PassThru
$ready = $false
for ($i = 0; $i -lt 40 -and -not $ready; $i++) {
    Start-Sleep -Milliseconds 250
    try {
        $probe = New-Object System.Net.Sockets.TcpClient
        $probe.Connect('127.0.0.1', $StubPort)
        $probe.Close()
        $ready = $true
    } catch { }
}
if (-not $ready) { Stop-Process -Id $stub.Id -Force; throw "The stub did not come up on port $StubPort." }
Write-Host '  stub is answering' -ForegroundColor Green

# ---------------------------------------------------------------------
# Seed and run.
# ---------------------------------------------------------------------
Write-Host ''
Write-Host "Seeding TEST-001..." -ForegroundColor Cyan
Mysql "USE clearance_db; DELETE FROM students WHERE student_no = 'TEST-001' OR student_no LIKE 'ZZ-%';" | Out-Null
Mysql ("USE clearance_db; INSERT INTO students (student_no, last_name, first_name, " +
       "course_id, year_level, mobile_no) VALUES ('TEST-001', 'Test', 'Student', " +
       "(SELECT course_id FROM courses WHERE code='BSIT'), 4, '0917-555-0101');") | Out-Null

$report = $null
$access = $null
try {
    Write-Host 'Running fnVerifySms inside Access...' -ForegroundColor Cyan
    $access = New-Object -ComObject Access.Application
    $access.Visible = $true
    $access.OpenCurrentDatabase($AccdbPath)
    $report = $access.Run('fnVerifySms')
}
finally {
    if ($access) {
        try { $access.Quit(2) } catch { }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($access)
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Start-Sleep -Seconds 2
    Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force
}

Write-Host ''
Write-Host '--- fnVerifySms report ---' -ForegroundColor Cyan
Write-Host $report
$failed = ($report -split "`n" | Where-Object { $_ -match '^\s+FAIL' }).Count

# ---------------------------------------------------------------------
# What the stub saw -- the other half of the proof.
# ---------------------------------------------------------------------
Write-Host ''
Write-Host '--- what the stub received ---' -ForegroundColor Cyan
$requests = @()
if (Test-Path $stubLog) { $requests = @(Get-Content $stubLog) }
$requests | ForEach-Object { Write-Host "  $_" }
Check "the stub received exactly the two sends" ($requests.Count -eq 2) "got $($requests.Count) request(s)"
Check "the number arrived digits-only" ($requests.Count -ge 1 -and $requests[0] -match 'phone=09175550101') ($requests -join ' | ')
Check "the message arrived percent-encoded, ampersand and all" `
      ($requests.Count -ge 1 -and $requests[0] -match 'Balance%20of%20P1%2C500%20%26%20fees%20%3Cdue%3E') ($requests -join ' | ')
Check "the reminder core's composed text was what went out" `
      ($requests.Count -ge 2 -and $requests[1] -match 'message=STUDENT%20CLEARANCE' -and $requests[1] -match 'Test%2C%20Student') ($requests -join ' | ')

# ---------------------------------------------------------------------
# And what MySQL recorded.
# ---------------------------------------------------------------------
$notes = Mysql ("USE clearance_db; SELECT COALESCE(r.notes, '') FROM reminders r " +
                "JOIN reminder_channels c ON c.channel_id = r.channel_id " +
                "JOIN students s ON s.student_id = r.student_id " +
                "WHERE s.student_no = 'TEST-001' AND c.code = 'SMS' ORDER BY r.reminder_id DESC LIMIT 1;")
Check "the log row says it was sent" ($notes -match '^Sent via the phone gateway') "got '$notes'"

if ($stub -and -not $stub.HasExited) { Stop-Process -Id $stub.Id -Force }
Remove-Item $stubPs, $stubLog -Force -ErrorAction SilentlyContinue

# ---------------------------------------------------------------------
# Back to an empty, working system.
# ---------------------------------------------------------------------
if ($KeepStudent) {
    Write-Host ''
    Write-Host "TEST-001 left in place (-KeepStudent)." -ForegroundColor Yellow
} else {
    Write-Host ''
    Write-Host 'Clearing the records again...' -ForegroundColor Cyan
    $clear = Join-Path $dbDir '07_clear_data.sql'
    $out = cmd /c "`"$MysqlExe`" --no-defaults -h $DbHost -P $Port -u $DbUser `"-p$DbPass`" --default-character-set=utf8mb4 < `"$clear`" 2>&1"
    $out = $out | Where-Object { $_ -notmatch 'Using a password' }
    $bad = @($out | Where-Object { $_ -match '^ERROR' -and $_ -notmatch 'ALTER command denied' })
    Check "07_clear_data.sql emptied the records" ($bad.Count -eq 0) ($bad -join '; ')
    $left = Mysql "USE clearance_db; SELECT CONCAT((SELECT COUNT(*) FROM students), '/', (SELECT COUNT(*) FROM clearances), '/', (SELECT COUNT(*) FROM activity_logs), '/', (SELECT COUNT(*) FROM reminders));"
    Check "students / clearances / logs / reminders all zero" ($left.Trim() -eq '0/0/0/0') "got '$left'"
}

Write-Host ''
if ($script:Failures -eq 0) {
    Write-Host 'SMS gateway verification passed.' -ForegroundColor Green
} else {
    Write-Host ("{0} of {1} checks FAILED." -f $script:Failures, $script:Checks) -ForegroundColor Red
    exit 1
}
