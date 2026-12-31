<#
    install.ps1 -- optional CLI installer for clearance_db.

    MySQL Workbench is the easier path and is already installed on this
    machine: open 01..05 and press the lightning bolt on each. This script
    exists for when you would rather not click six times, or need to
    rebuild the database repeatedly while testing.

    It needs the MySQL root password, because creating a schema and a user
    is DDL. Nothing here is stored: the password goes into a temporary
    defaults file that is deleted in the finally block, which also keeps it
    off the process command line where any other user could read it.

    Alternatively, -LoginPath uses a credential already stored by
    mysql_config_editor, so nothing is prompted for and no password passes
    through this script at all:

        mysql_config_editor set --login-path=clearance ^
            --host=127.0.0.1 --port=3306 --user=root --password

    Usage:
        .\install.ps1                        # prompts for the root password
        .\install.ps1 -LoginPath clearance   # uses a stored login-path
        .\install.ps1 -Reset                 # DROP clearance_db first
        .\install.ps1 -WithDemoData          # also load the 20 demo students
        .\install.ps1 -ClearData             # ONLY empty the records
        .\install.ps1 -MysqlExe "C:\path\to\mysql.exe"

    By default you get an empty, working system: reference tables and the
    six sign-in accounts, no students. -WithDemoData adds 06_demo_data.sql,
    the twenty students from the mockup.

    -Reset IS DESTRUCTIVE. It runs 99_reset.sql, which drops the whole
    clearance_db schema and the clearance_app user. Everything in it goes,
    including any data entered through Access.

    -ClearData IS ALSO DESTRUCTIVE, but narrower: it runs only
    07_clear_data.sql, which empties students, clearances, office
    sign-offs, the activity log and the reminder log, and keeps the
    accounts and reference tables. Nothing else runs.
#>

[CmdletBinding()]
param(
    [switch] $Reset,
    [switch] $WithDemoData,
    [switch] $ClearData,
    [string] $MysqlExe,
    [string] $MysqlHost = 'localhost',
    [int]    $Port = 3306,
    [string] $RootUser = 'root',
    [string] $LoginPath
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path

# --- locate mysql.exe -------------------------------------------------
if (-not $MysqlExe) {
    $candidates = @(
        (Get-Command mysql.exe -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty Source),
        'C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe',
        'C:\Program Files\MySQL\MySQL Workbench 8.0 CE\mysql.exe',
        'C:\wamp64\bin\mysql\mysql8.0.31\bin\mysql.exe'
    ) | Where-Object { $_ }
    $MysqlExe = $candidates | Where-Object { Test-Path $_ } | Select-Object -First 1
}
if (-not $MysqlExe -or -not (Test-Path $MysqlExe)) {
    throw "Could not find mysql.exe. Pass it explicitly: .\install.ps1 -MysqlExe 'C:\...\bin\mysql.exe'"
}
Write-Host "mysql client : $MysqlExe"
if ($LoginPath) {
    Write-Host "server       : login-path '$LoginPath' (credentials from .mylogin.cnf)"
} else {
    Write-Host "server       : $RootUser@${MysqlHost}:$Port"
}

# --- confirm the destructive paths ------------------------------------
if ($Reset -and $ClearData) {
    throw '-Reset and -ClearData do different things and cannot be combined. -Reset rebuilds everything; -ClearData only empties the records.'
}
if ($Reset) {
    Write-Host ''
    Write-Warning 'RESET drops the clearance_db schema and the clearance_app user. All data in it is lost.'
    $answer = Read-Host "Type DROP to continue, anything else to abort"
    if ($answer -ne 'DROP') { Write-Host 'Aborted. Nothing was changed.'; return }
}
if ($ClearData) {
    Write-Host ''
    Write-Warning 'CLEAR empties students, clearances, office sign-offs, the activity log and the reminder log. The six sign-in accounts and the reference tables stay.'
    $answer = Read-Host "Type CLEAR to continue, anything else to abort"
    if ($answer -ne 'CLEAR') { Write-Host 'Aborted. Nothing was changed.'; return }
}

# --- the run order ----------------------------------------------------
$scripts = @()
if ($ClearData) {
    $scripts += '07_clear_data.sql'
} else {
    if ($Reset) { $scripts += '99_reset.sql' }
    $scripts += @('01_schema.sql', '02_views.sql', '03_routines.sql', '04_seed_data.sql', '05_app_user.sql')
    if ($WithDemoData) { $scripts += '06_demo_data.sql' }
}

foreach ($s in $scripts) {
    if (-not (Test-Path (Join-Path $here $s))) { throw "Missing script: $s" }
}

# --- credentials, kept off the command line ---------------------------
# Two ways in. -LoginPath defers to a credential mysql_config_editor has
# already stored, so nothing is typed here and this script never handles a
# password. Otherwise we prompt and stage a temporary defaults file --
# still not the command line, which any other user on the box can read.
$defaults  = $null
$plain     = $null
$mysqlArgs = @()

if ($LoginPath) {
    # --login-path carries host, port and user as well, so those are not
    # repeated. --default-character-set is, because 04_seed_data.sql has a
    # peso sign in it and the client would otherwise use the console codepage.
    $mysqlArgs = @("--login-path=$LoginPath", '--default-character-set=utf8mb4', '--show-warnings')
} else {
    $secure = Read-Host "MySQL password for '$RootUser'" -AsSecureString
    $plain  = [Runtime.InteropServices.Marshal]::PtrToStringAuto(
                  [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure))

    # A MySQL option file treats an unquoted # as the start of a comment, so
    # "P@ss#word" would arrive as "P@ss" and the login would fail with 1045
    # for no visible reason. Quote the value; inside quotes a backslash is an
    # escape character, so double it.
    $escaped = $plain.Replace('\', '\\').Replace('"', '\"')

    $defaults = Join-Path ([IO.Path]::GetTempPath()) ("my-clearance-" + [guid]::NewGuid().ToString('N') + ".cnf")
    $lines = @(
        '[client]'
        "host=$MysqlHost"
        "port=$Port"
        "user=$RootUser"
        ('password="' + $escaped + '"')
        'default-character-set=utf8mb4'
    )
    # Written as UTF-8 with NO byte-order mark. PowerShell's -Encoding utf8
    # writes a BOM, and MySQL reads the first line of an option file strictly:
    # the BOM stops "[client]" being a group heading and the client gives up
    # with "Found option without preceding group ... at line 1". The path is
    # quoted because Start-Process joins the argument list with plain spaces --
    # an unquoted temp path under a user name like "First Last" reaches mysql
    # as "--defaults-extra-file=C:\Users\First" and it cannot open the file at all.
    [IO.File]::WriteAllLines($defaults, $lines, (New-Object Text.UTF8Encoding($false)))
    $mysqlArgs = @('--defaults-extra-file="' + $defaults + '"', '--show-warnings')
}

try {
    foreach ($s in $scripts) {
        $path = Join-Path $here $s
        Write-Host ''
        Write-Host "--> $s" -ForegroundColor Cyan

        $proc = Start-Process -FilePath $MysqlExe `
                              -ArgumentList $mysqlArgs `
                              -RedirectStandardInput $path `
                              -NoNewWindow -Wait -PassThru
        if ($proc.ExitCode -ne 0) {
            throw "$s failed (mysql exit code $($proc.ExitCode)). Nothing after this point was run."
        }
        Write-Host "    ok" -ForegroundColor Green
    }
}
finally {
    if ($defaults -and (Test-Path $defaults)) { Remove-Item $defaults -Force }
    $plain   = $null
    $escaped = $null
    [GC]::Collect()
}

Write-Host ''
if ($ClearData) {
    Write-Host 'Records cleared. The accounts and reference tables are untouched.' -ForegroundColor Green
    Write-Host 'Sanity check: SELECT * FROM vw_dashboard_counts; -> 0 / 0 / 0 / 0 for the current term.'
    return
}
Write-Host 'Install complete.' -ForegroundColor Green
if ($WithDemoData) {
    Write-Host 'Sanity check: SELECT * FROM vw_dashboard_counts; -> 20 / 12 / 5 / 3 for the current term.'
} else {
    Write-Host 'Sanity check: SELECT * FROM vw_dashboard_counts; -> 0 / 0 / 0 / 0. Six accounts, no students.'
    Write-Host 'Add the mockup data later with: .\install.ps1 -WithDemoData'
}
Write-Host 'Next: ..\access\Build-AccessFrontend.ps1'
