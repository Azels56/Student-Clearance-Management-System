$dir = Split-Path -Parent $PSScriptRoot
$mysql = 'C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe'
$cid = (& $mysql --login-path=clearance -N -e "USE clearance_db; SELECT c.clearance_id FROM clearances c JOIN students s ON s.student_id=c.student_id WHERE s.student_no='24-01001' AND c.term_id=(SELECT term_id FROM terms WHERE is_current='Y');").Trim()
Write-Host "certificate for clearance_id=$cid"

Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Seconds 3
$acc = New-Object -ComObject Access.Application
$acc.Visible = $true
$acc.OpenCurrentDatabase((Join-Path $dir 'access\ClearanceSystem.accdb'))

$cert = Join-Path $dir 'access\sample-certificate.pdf'
$acc.DoCmd.OpenReport('rptClearanceCertificate', 2, '', "clearance_id = $cid")
$acc.DoCmd.OutputTo(3, 'rptClearanceCertificate', 'PDF Format (*.pdf)', $cert, $false)
$acc.DoCmd.Close(2, 'rptClearanceCertificate')
Start-Sleep -Milliseconds 800

$sqlParts = @(
  "SELECT vs.full_name, vs.student_no, vs.year_label, vs.course_name, d.name AS office_name,",
  "CONCAT(tm.school_year,' / ',sem.name) AS term_label, t.subject, cd.remarks AS office_remarks,",
  "u.full_name AS issued_by, t.body FROM vw_students vs",
  "JOIN clearances c ON c.student_id = vs.student_id AND c.term_id = (SELECT term_id FROM terms WHERE is_current='Y')",
  "JOIN clearance_signoffs cd ON cd.clearance_id = c.clearance_id AND cd.office_id = (SELECT office_id FROM offices WHERE code='BUR')",
  "JOIN offices d ON d.office_id = cd.office_id",
  "JOIN terms tm ON tm.term_id = c.term_id",
  "JOIN semesters sem ON sem.semester_id = tm.semester_id",
  "JOIN reminder_templates t ON t.code='BALANCE'",
  "LEFT JOIN users u ON u.user_id = cd.signed_by_user_id",
  "WHERE vs.student_no = '24-01002'"
)
$noticeSql = $sqlParts -join ' '
$q = $acc.CurrentDb().QueryDefs('ReminderNoticeData')
$q.sql = $noticeSql
$notice = Join-Path $dir 'access\sample-notice.pdf'
$acc.DoCmd.OpenReport('rptReminderNotice', 2)
$acc.DoCmd.OutputTo(3, 'rptReminderNotice', 'PDF Format (*.pdf)', $notice, $false)
$acc.DoCmd.Close(2, 'rptReminderNotice')
$acc.Quit(2)
Start-Sleep -Seconds 2
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force

foreach ($f in @($cert, $notice)) {
  if (Test-Path $f) {
    $len = (Get-Item $f).Length
    $txt = [Text.Encoding]::ASCII.GetString([IO.File]::ReadAllBytes($f))
    $m = [regex]::Match($txt, '/MediaBox\s*\[\s*0\s+0\s+([\d.]+)\s+([\d.]+)')
    if ($m.Success) {
      $w = [double]$m.Groups[1].Value / 72
      $h = [double]$m.Groups[2].Value / 72
      Write-Host ("  {0}: {1} bytes, page {2} x {3} in" -f [IO.Path]::GetFileName($f), $len, [math]::Round($w,2), [math]::Round($h,2))
    } else {
      Write-Host ("  {0}: {1} bytes (page size not read)" -f [IO.Path]::GetFileName($f), $len)
    }
  } else {
    Write-Host "  MISSING: $f"
  }
}
