# Refresh labels: gets the newest print lists from Cultivera (through the Redbird server) onto this PC.
# "-Quiet" only downloads what is ready. That is what the hourly task uses.
param([switch]$Quiet)
$Url = 'https://script.google.com/macros/s/AKfycbxABIEVcnNtReIXjmmQmM5HjgolniOxCs3K92VVtGHC3wCYvzrbqtWinJdb7ZPJ8UFWWw/exec'
$KeyFile = Join-Path $env:LOCALAPPDATA 'Redbird\label-key.txt'   # locked to this Windows user
$Dir = 'C:\Users\Redbi\Documents\Redbird Labels\Print lists'
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
function ReadKey { $x = ConvertTo-SecureString ((Get-Content -LiteralPath $KeyFile -Raw).Trim()); return (New-Object Net.NetworkCredential('', $x)).Password }
function FirstTime {
  $b = New-Object byte[] 24; $g = [Security.Cryptography.RandomNumberGenerator]::Create(); $g.GetBytes($b); $g.Dispose()
  $k = -join ($b | ForEach-Object { $_.ToString('x2') })
  New-Item -ItemType Directory -Force -Path (Split-Path $KeyFile) | Out-Null
  ConvertTo-SecureString $k -AsPlainText -Force | ConvertFrom-SecureString | Set-Content -LiteralPath $KeyFile -Encoding ASCII
  Set-Clipboard -Value $k
  Write-Host 'FIRST TIME SETUP. This PC made a private key and copied it.' -ForegroundColor Cyan
  Write-Host '  1. In Apps Script, open the CRM project, then Project Settings (the gear).'
  Write-Host '  2. Under Script Properties, add a property named LABEL_KEY, paste the key as the value, and save.'
  Write-Host '  3. Come back here.'
  Read-Host 'Press Enter once it is saved' | Out-Null
  Set-Clipboard -Value ' '
}
function Ask($q) { $r = Invoke-RestMethod -UseBasicParsing -TimeoutSec 60 -Uri ($Url + '?key=' + $Key + '&' + $q); if (-not $r.ok) { if ($r.error -eq 'not allowed') { throw "the key on this PC does not match LABEL_KEY in Apps Script. To set it up again, delete $KeyFile and run this again." }; throw $r.error }; return $r }
function Done($text, $bad) { if (-not $Quiet) { Write-Host ''; Write-Host $text -ForegroundColor $(if ($bad) { 'Yellow' } else { 'Green' }); Write-Host ''; Read-Host 'Press Enter to close' | Out-Null }; exit $(if ($bad) { 1 } else { 0 }) }
try {
  if (-not (Test-Path -LiteralPath $KeyFile)) { if ($Quiet) { exit 1 }; FirstTime }
  $Key = ReadKey
  if (-not $Quiet) {
    Write-Host 'Getting Label Ready lots and QA from Cultivera. This takes a minute or two...'
    $asked = (Ask 'action=labelRefresh').asked
    $end = (Get-Date).AddMinutes(6)
    do { Start-Sleep -Seconds 6; Write-Host '.' -NoNewline; $s = Ask 'action=labelFiles' } until (([string]::CompareOrdinal($s.lastTry, $asked) -gt 0) -or ((Get-Date) -gt $end))
    if ([string]::CompareOrdinal($s.lastTry, $asked) -le 0) { Done 'The server did not answer in time. The lists on this PC were NOT changed. Try again in a few minutes.' $true }
    if ($s.result -like 'ERROR*') { Done ("Refresh did not work, so the lists were NOT changed.`n" + $s.result) $true }
  }
  $s = Ask 'action=labelFiles&data=1'
  if ($s.files.Count -lt 1) { Done 'No lists are ready on the server yet. Nothing was changed.' $true }
  $busy = @()
  foreach ($f in $s.files) {
    if ($f.name -notmatch '^[A-Za-z0-9 ]+\.xlsx$') { continue }
    $bytes = [Convert]::FromBase64String($f.data)
    if ($bytes.Length -lt 500 -or $bytes[0] -ne 80 -or $bytes[1] -ne 75) { throw ($f.name + ' arrived damaged') }
    $to = Join-Path $Dir $f.name; $tmp = $to + '.new'
    [IO.File]::WriteAllBytes($tmp, $bytes)
    try { Move-Item -LiteralPath $tmp -Destination $to -Force } catch { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue; $busy += $f.name }
  }
  if ($busy.Count) { Done ('These lists were in use and NOT updated: ' + ($busy -join ', ') + "`nClose ZebraDesigner and Excel, then run this again.") $true }
  Done ('Labels are up to date. ' + $s.loaded + ' lots loaded, ' + $s.held + " held back (see the Label Held Back tab on CRM Master).`nIf a label is already open in ZebraDesigner, close it and open it again.") $false
} catch { Done ('Refresh did not work: ' + $_.Exception.Message) $true }
