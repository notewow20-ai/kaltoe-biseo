# Creates the practice .hwp files listed in hwp_jobs.json using the installed Hancom (HWP) program.
# Run make_test_more.py first.
# The HWP window stays visible (saving is blocked when it is hidden).
# If a security prompt appears, choose "Allow all".
param([string]$JobsFile = 'hwp_jobs.json')
$ErrorActionPreference = 'Stop'
$jobs = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot $JobsFile) | ConvertFrom-Json

$before = @(Get-Process Hwp -ErrorAction SilentlyContinue | ForEach-Object Id)
# Safety: this script empties the active document between files, so never run while HWP is already open.
if ($before.Count -gt 0) { "STOP  HWP is already running. Close every HWP window and run again."; exit 2 }
$hwp = New-Object -ComObject HWPFrame.HwpObject
$mine = @(Get-Process Hwp -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id)
try { $hwp.XHwpWindows.Item(0).Visible = $true } catch {}

$done = 0
foreach ($j in $jobs) {
    if (Test-Path -LiteralPath $j.path) { "SKIP  $(Split-Path -Leaf $j.path) (already exists)"; $done++; continue }
    # empty the current document instead of Clear() (Clear/Quit froze last time)
    $hwp.HAction.Run('SelectAll') | Out-Null
    $hwp.HAction.Run('Delete') | Out-Null

    $first = $true
    foreach ($line in $j.lines) {
        if (-not $first) { $hwp.HAction.Run('BreakPara') | Out-Null }
        $first = $false
        if ($line -ne '') {
            $act = $hwp.CreateAction('InsertText')
            $set = $act.CreateSet()
            $act.GetDefault($set) | Out-Null
            $set.SetItem('Text', [string]$line)
            $act.Execute($set) | Out-Null
        }
    }
    $ok = $hwp.SaveAs($j.path, 'HWP', '')
    if (-not $ok -or -not (Test-Path -LiteralPath $j.path)) { "FAIL  $($j.path)"; continue }
    $done++
    "OK    $(Split-Path -Leaf $j.path)"
}

# Every file is already saved, so close only the HWP instance this script started.
foreach ($id in $mine) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
foreach ($id in $mine) { try { Wait-Process -Id $id -Timeout 15 -ErrorAction Stop } catch {} }

# HWP keeps the open file locked, so set the "modified" dates only after it has closed.
foreach ($j in $jobs) {
    if (Test-Path -LiteralPath $j.path) { (Get-Item -LiteralPath $j.path).LastWriteTime = [datetime]$j.saved }
}
"HWP files created: $done / $($jobs.Count)"
