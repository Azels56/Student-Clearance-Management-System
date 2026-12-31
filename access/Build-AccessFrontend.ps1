<#
    Build-AccessFrontend.ps1 -- generates ClearanceSystem.accdb from scratch.

    Nothing in the .accdb is drawn by hand. This script creates an empty
    database, imports basApp.txt and basBuilder.txt as modules, and then
    calls BuildAll inside Access, which links the 16 MySQL tables, creates
    the pass-through queries, and builds every form and report. After a
    schema change you re-run this instead of re-editing forms.

    Because it starts by deleting the existing .accdb, anything you changed
    by hand in there is lost. That is the trade: the build is reproducible.

    Run 01..05 in database\ first -- the linking step needs the schema, the
    seed data and the clearance_app account to already exist.

    Usage:
        .\Build-AccessFrontend.ps1
        .\Build-AccessFrontend.ps1 -Force        # no confirmation prompt
        .\Build-AccessFrontend.ps1 -KeepOpen     # leave Access running

    The ODBC settings are not duplicated here: they are read out of
    basApp.txt, which is where ConnStr() defines them for the front-end.
#>

[CmdletBinding()]
param(
    [string] $AccdbPath,
    [switch] $Force,
    [switch] $KeepOpen
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path

if (-not $AccdbPath) { $AccdbPath = Join-Path $here 'ClearanceSystem.accdb' }
$appSrc     = Join-Path $here 'basApp.txt'
$builderSrc = Join-Path $here 'basBuilder.txt'

foreach ($f in @($appSrc, $builderSrc)) {
    if (-not (Test-Path $f)) { throw "Missing VBA source: $f" }
}

# --- ODBC settings, read from basApp.txt so they live in one place -----
function Get-VbaConst {
    param([string] $Text, [string] $Name)
    $m = [regex]::Match($Text, "(?m)^\s*Public\s+Const\s+$Name\s+As\s+String\s*=\s*""([^""]*)""")
    if (-not $m.Success) { throw "Could not read Public Const $Name from basApp.txt" }
    return $m.Groups[1].Value
}

# --- a CRLF copy of a VBA source, for the importer ---------------------
#
# LoadFromText wants CRLF and no BOM. A source file that has been through an
# editor which writes bare LF imports as a bare "Reserved Error" that says
# nothing about line endings -- that has now cost two debugging sessions, so
# the copy is normalised here instead of trusting the file on disk.
function Write-VbaSource {
    param([string] $Source, [string] $Name)
    $path = Join-Path $here $Name
    $text = [IO.File]::ReadAllText($Source)
    $text = $text -replace "`r`n", "`n" -replace "`r", "`n" -replace "`n", "`r`n"
    [IO.File]::WriteAllText($path, $text, (New-Object Text.UTF8Encoding($false)))
    return $path
}

$src    = Get-Content -Raw -Path $appSrc
$driver = Get-VbaConst $src 'ODBC_DRIVER'
$server = Get-VbaConst $src 'DB_SERVER'
$port   = Get-VbaConst $src 'DB_PORT'
$dbName = Get-VbaConst $src 'DB_NAME'
$dbUser = Get-VbaConst $src 'DB_USER'
$dbPass = Get-VbaConst $src 'DB_PASS'
$sampleNo = Get-VbaConst $src 'SAMPLE_STUDENT_NO'

Write-Host "target   : $AccdbPath"
Write-Host "driver   : $driver"
Write-Host "database : $dbUser@${server}:$port/$dbName"

# --- is the driver even installed, and with the right bitness? ---------
# Access and the ODBC driver must be the same bitness. 64-bit Office with a
# 32-bit-only driver is the classic cause of "Data source name not found",
# and the message never mentions bitness.
try {
    $drivers = @(Get-OdbcDriver -Platform '64-bit' -ErrorAction Stop | Select-Object -ExpandProperty Name)
    if ($drivers -notcontains $driver) {
        Write-Warning "'$driver' is not registered as a 64-bit ODBC driver."
        $mysqlDrivers = @($drivers | Where-Object { $_ -like '*MySQL*' })
        if ($mysqlDrivers) {
            Write-Host ("64-bit MySQL drivers present: " + ($mysqlDrivers -join ' | '))
            Write-Host "Edit ODBC_DRIVER in basApp.txt to match one of those, then re-run."
        } else {
            Write-Host "No 64-bit MySQL ODBC driver found. Install MySQL Connector/ODBC (64-bit)."
        }
        throw "ODBC driver '$driver' not available in 64-bit."
    }
    Write-Host "odbc     : found (64-bit)"
} catch [System.Management.Automation.CommandNotFoundException] {
    Write-Host "odbc     : Get-OdbcDriver unavailable, skipping the driver check"
}

# --- prove the database is reachable and seeded ------------------------
# Better to fail here with a clear message than to let Access report a
# link failure that says nothing about which part is missing.
$connStr = "DRIVER={$driver};SERVER=$server;PORT=$port;DATABASE=$dbName;" +
           "USER=$dbUser;PASSWORD=$dbPass;OPTION=3;"
$cn = $null
$hasRecords = $true
try {
    $cn = New-Object -ComObject ADODB.Connection
    $cn.Open($connStr)
    $rs = $cn.Execute("SELECT total_students, cleared_count, pending_count, " +
                      "not_cleared_count, school_year, semester_name " +
                      "FROM vw_dashboard_counts WHERE is_current = 'Y'")
    if ($rs.EOF) {
        # An empty vw_dashboard_counts means one of two very different things,
        # and warning about the wrong one sends you hunting a bug that is not
        # there. The view is built from clearances, so it is empty both when
        # the seed never ran AND after 07_clear_data.sql, which is a supported
        # state -- the app is meant to open on nothing and let you type the
        # first student in. Ask the terms table which case this is.
        $t = $cn.Execute("SELECT t.school_year, s.name AS semester_name FROM terms t " +
                         "JOIN semesters s ON s.semester_id = t.semester_id " +
                         "WHERE t.is_current = 'Y'")
        if ($t.EOF) {
            Write-Warning "No term is flagged current. Run 04_seed_data.sql -- without a term nothing can be enrolled."
        } else {
            $hasRecords = $false
            Write-Host ("mysql    : {0} / {1} -- no students yet, the records are cleared" -f `
                $t.Fields.Item(0).Value, $t.Fields.Item(1).Value)
        }
        $t.Close()
    } else {
        $f = $rs.Fields
        Write-Host ("mysql    : {0} / {1} -- {2} students, {3} cleared, {4} pending, {5} not cleared" -f `
            $f.Item(4).Value, $f.Item(5).Value, $f.Item(0).Value, `
            $f.Item(1).Value, $f.Item(2).Value, $f.Item(3).Value)
    }
    $rs.Close()
} catch {
    Write-Host ''
    Write-Host 'Could not read clearance_db as clearance_app.' -ForegroundColor Red
    Write-Host $_.Exception.Message
    Write-Host ''
    Write-Host 'Check, in this order:'
    Write-Host '  1. the MySQL service is running (Get-Service MySQL*)'
    Write-Host '  2. database\01_schema.sql .. 05_app_user.sql have all been run as root'
    Write-Host '  3. the password in 05_app_user.sql matches DB_PASS in basApp.txt'
    throw
} finally {
    if ($cn -and $cn.State -ne 0) { $cn.Close() }
}

# --- confirm the overwrite --------------------------------------------
if (Test-Path $AccdbPath) {
    if (-not $Force) {
        Write-Host ''
        Write-Warning "$AccdbPath exists. It will be deleted and rebuilt; hand edits in it are lost."
        $answer = Read-Host "Type REBUILD to continue, anything else to abort"
        if ($answer -ne 'REBUILD') { Write-Host 'Aborted. Nothing was changed.'; return }
    }
    Remove-Item -Path $AccdbPath -Force
}
$lock = [IO.Path]::ChangeExtension($AccdbPath, '.laccdb')
if (Test-Path $lock) { Remove-Item -Path $lock -Force }

# --- build -------------------------------------------------------------
$access = $null
$built  = $false
try {
    Write-Host ''
    Write-Host 'Starting Access...' -ForegroundColor Cyan
    $access = New-Object -ComObject Access.Application
    $access.Visible = $true

    # 12 = acNewDatabaseFormatAccess2007, i.e. .accdb
    $access.NewCurrentDatabase($AccdbPath, 12)
    Write-Host '    created the database' -ForegroundColor Green

    # BuildAll is VBA, so it runs only if Access trusts this location. Check
    # that rather than turning macro security off: if the folder is not
    # trusted, say so here instead of letting Application.Run fail later with
    # a bare HRESULT and no explanation.
    if (-not $access.CurrentProject.IsTrusted) {
        throw ("Access does not trust '$AccdbPath', so the VBA that builds the " +
               "forms cannot run. Add this folder under File > Options > Trust " +
               "Center > Trust Center Settings > Trusted Locations, then re-run.")
    }
    Write-Host '    location is trusted, so the imported VBA can run' -ForegroundColor Green

    # 5 = acModule. The module name has to match Attribute VB_Name in the file.
    #
    # Imported from a normalised copy, not the .txt itself. LoadFromText wants
    # CRLF, and a source file that has been through an editor which writes bare
    # LF fails here with a bare "Reserved Error" that says nothing about line
    # endings -- twice now. So the copy is written with CRLF whatever the .txt
    # carries, and this can no longer bite.
    $access.LoadFromText(5, 'basApp', (Write-VbaSource $appSrc 'basApp.bas'))
    $access.LoadFromText(5, 'basBuilder', (Write-VbaSource $builderSrc 'basBuilder.bas'))
    Write-Host '    imported basApp and basBuilder' -ForegroundColor Green

    Write-Host '    running BuildAll (links 16 tables over ODBC, then builds the forms)...'
    $result = $access.Run('BuildAll')
    if ($result -ne 'OK') { throw "BuildAll reported -> $result" }
    Write-Host '    BuildAll OK' -ForegroundColor Green
    $built = $true

    $db     = $access.CurrentDb()
    $linked = @($db.TableDefs | Where-Object { $_.Connect -like 'ODBC*' } | ForEach-Object { $_.Name })
    # The pass-throughs are named for what they return -- ClearanceGrid,
    # StudentList, OfficeProgress -- rather than sharing a 'qpt' prefix, so
    # this counts every query except the throwaway ~ ones PTOpen and PTExec
    # create and delete as they go.
    $qdefs  = @($db.QueryDefs | Where-Object { $_.Name -notlike '~*' } | ForEach-Object { $_.Name } | Sort-Object)
    $forms  = @($access.CurrentProject.AllForms   | ForEach-Object { $_.Name } | Sort-Object)
    $rpts   = @($access.CurrentProject.AllReports | ForEach-Object { $_.Name } | Sort-Object)

    Write-Host ''
    Write-Host ("linked tables ({0}): {1}" -f $linked.Count, ($linked -join ', '))
    Write-Host ("pass-through  ({0}): {1}" -f $qdefs.Count,  ($qdefs  -join ', '))
    Write-Host ("forms         ({0}): {1}" -f $forms.Count,  ($forms  -join ', '))
    Write-Host ("reports       ({0}): {1}" -f $rpts.Count,   ($rpts   -join ', '))

    # The certificate, straight to PDF. It doubles as something you can look
    # at without opening Access, which is why it is part of the build.
    $pdf = Join-Path $here "verify-certificate-$sampleNo.pdf"
    if (Test-Path $pdf) { Remove-Item -Path $pdf -Force }
    if (-not $hasRecords) {
        # Nothing to certify, and that is not a build failure -- reporting it
        # as one trains you to ignore the warnings that do matter.
        Write-Host ''
        Write-Host "certificate : skipped, no students in the database yet"
    } else {
        try {
            # fnExportSampleCertificate takes no arguments on purpose. Passing any
            # to Application.Run over COM raises DISP_E_TYPEMISMATCH -- plain or
            # wrapped in [ref] -- so the student number is read out of basApp.txt
            # above and the VBA supplies it to fnExportCertificate itself.
            $out = $access.Run('fnExportSampleCertificate')
            if ($out -eq 'ok' -and (Test-Path $pdf)) {
                Write-Host ''
                Write-Host "certificate : $pdf" -ForegroundColor Green
            } else {
                Write-Warning "fnExportSampleCertificate returned '$out'"
            }
        } catch {
            Write-Warning "Could not export the sample certificate: $($_.Exception.Message)"
        }
    }

    if (-not $KeepOpen) {
        # CloseCurrentDatabase writes the file whole -- table links and
        # pass-through queries included -- and is what makes the build
        # reproducible from the .accdb alone. The steps are logged because a
        # reader of a failed build needs to know where it stopped.
        Write-Host '    closing the database...' -ForegroundColor Cyan
        $access.CloseCurrentDatabase()
        Write-Host '    saved and closed' -ForegroundColor Green
    }
}
finally {
    if ($access) {
        if (-not $KeepOpen) {
            Write-Host '    quitting Access...' -ForegroundColor Cyan
            try { $access.Quit(2) } catch { }   # 2 = acQuitSaveNone
        }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($access)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()

    # A quit that hangs must not leave a hidden Access holding the file: the
    # next thing anyone does is double-click the .accdb, and a stale
    # instance answers with "file already in use". Only instances showing
    # this database (or showing no window at all, which is the automation
    # one) are touched; a person's own Access with another database open is
    # left alone.
    if (-not $KeepOpen) {
        Start-Sleep -Seconds 3
        $stale = @(Get-Process MSACCESS -ErrorAction SilentlyContinue |
                   Where-Object { $_.MainWindowTitle -eq '' -or $_.MainWindowTitle -like '*ClearanceSystem*' })
        if ($stale.Count -gt 0) {
            Write-Host ("    stopping {0} lingering Access process(es)" -f $stale.Count) -ForegroundColor DarkYellow
            $stale | Stop-Process -Force
        }
    }
}

if (-not $built) { throw 'The front-end was not built.' }

Write-Host ''
Write-Host 'Front-end build complete.' -ForegroundColor Green
Write-Host "Open: $AccdbPath"
Write-Host ''
Write-Host 'It opens on frmLogin. Seeded accounts (username / password):'
Write-Host '    admin      / admin123        Admin, all offices'
Write-Host '    dean       / dean123         Dean''s Office'
Write-Host '    registrar  / registrar123    Registrar''s Office'
Write-Host '    cashier    / cashier123      Bursar''s Office'
Write-Host '    librarian  / library123      Library'
Write-Host '    osa        / osa123          Office of Student Affairs'
Write-Host ''
Write-Host 'Every student has an account too, made by trg_students_after_insert as'
Write-Host 'the student is added: the username is the student number and the password'
Write-Host 'is their last name, in any case. They sign in to My clearance, which'
Write-Host 'shows them their own five offices and nothing else.'
Write-Host ''
Write-Host 'Those passwords are unsalted SHA-256 in the users table -- a school-project'
Write-Host 'arrangement, not a pattern to reuse. See docs\ACCESS_SETUP.md.'



