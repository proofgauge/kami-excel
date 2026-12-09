# Smoke-test the built kami.exe itself (not the Python package) on a Windows runner.
# Every command runs through cmd.exe under code page 932 (Japanese Shift-JIS), with PYTHONIOENCODING / PYTHONUTF8
# removed, so the test sees the same console encoding a Japanese Windows user has.
# Usage: pwsh -File packaging/smoke_windows.ps1 -Exe dist\kami.exe [-LogDir smoke-logs]
param(
  [string]$Exe = "dist\kami.exe",
  [string]$LogDir = "smoke-logs"
)
$ErrorActionPreference = "Continue"
$Repo = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$Exe = (Resolve-Path $Exe).Path
New-Item -ItemType Directory -Force -Path $LogDir | Out-Null
$LogDir = (Resolve-Path $LogDir).Path
$Work = Join-Path $env:RUNNER_TEMP ("kami 試験 " + [guid]::NewGuid().ToString("N").Substring(0,6))
if (-not $env:RUNNER_TEMP) { $Work = Join-Path ([IO.Path]::GetTempPath()) ("kami 試験 " + [guid]::NewGuid().ToString("N").Substring(0,6)) }
New-Item -ItemType Directory -Force -Path $Work | Out-Null

$results = New-Object System.Collections.ArrayList
function Add-Result([string]$name, [bool]$ok, [string]$detail = "") {
  [void]$results.Add([pscustomobject]@{ check = $name; ok = $ok; detail = $detail })
  $mark = if ($ok) { "PASS" } else { "FAIL" }
  Write-Host ("[{0}] {1} {2}" -f $mark, $name, $detail)
}

function Invoke-Kami([string]$arguments, [string]$logName) {
  # The command goes into a batch file written in cp932 (so cmd.exe reads the Japanese path correctly even when the
  # runner's own code page is 437), and cmd.exe switches to code page 932 before running the exe.
  $batch = Join-Path $LogDir ("run_" + $logName + ".bat")
  $log = Join-Path $LogDir ($logName + ".txt")
  $lines = "@echo off`r`nchcp 932 >nul`r`n`"$Exe`" $arguments`r`n"
  [IO.File]::WriteAllBytes($batch, [Text.Encoding]::GetEncoding(932).GetBytes($lines))
  $savedIo = $env:PYTHONIOENCODING; $savedUtf8 = $env:PYTHONUTF8
  Remove-Item Env:PYTHONIOENCODING -ErrorAction SilentlyContinue
  Remove-Item Env:PYTHONUTF8 -ErrorAction SilentlyContinue
  cmd /c "`"$batch`" > `"$log`" 2>&1"
  $code = $LASTEXITCODE
  if ($null -ne $savedIo) { $env:PYTHONIOENCODING = $savedIo }
  if ($null -ne $savedUtf8) { $env:PYTHONUTF8 = $savedUtf8 }
  $text = ""
  if (Test-Path $log) { $text = [IO.File]::ReadAllText($log, [Text.Encoding]::UTF8) }
  return @{ code = $code; text = $text }
}

# ---- environment record
$envLog = Join-Path $LogDir "environment.txt"
"runner OS: $([Environment]::OSVersion.VersionString)" | Out-File $envLog -Encoding utf8
"exe: $Exe  size: $((Get-Item $Exe).Length) bytes" | Out-File $envLog -Append -Encoding utf8
"exe sha256: $((Get-FileHash $Exe -Algorithm SHA256).Hash)" | Out-File $envLog -Append -Encoding utf8
cmd /c "chcp" | Out-File $envLog -Append -Encoding utf8
cmd /c "chcp 932 >nul & chcp" | Out-File $envLog -Append -Encoding utf8
Get-WinSystemLocale | Out-String | Out-File $envLog -Append -Encoding utf8

# ---- demo file with a Japanese name in a folder with a space (made by the exe itself, under cp932)
$r = Invoke-Kami "demo --out `"$Work\デモ`"" "00_demo"
$src = Join-Path $Work "デモ\kami_demo.xlsx"
$demo = Join-Path $Work "神エクセル デモ.xlsx"
if (Test-Path $src) { Move-Item $src $demo -Force }
Add-Result "demo file created by the exe (Japanese name, folder with a space)" ($r.code -eq 0 -and (Test-Path $demo)) "exit=$($r.code) $demo"

# ---- help / version
$r = Invoke-Kami "--help" "01_help"
Add-Result "--help exits 0 and lists commands" ($r.code -eq 0 -and $r.text -match "diagnose" -and $r.text -match "gui") "exit=$($r.code)"
$r = Invoke-Kami "--version" "02_version"
Add-Result "--version exits 0" ($r.code -eq 0 -and $r.text -match "kami-excel \d+\.\d+\.\d+") ($r.text.Trim())

# ---- diagnose
$r = Invoke-Kami "diagnose `"$demo`"" "03_diagnose"
Add-Result "diagnose (Japanese file name) exits 0 and prints Japanese" ($r.code -eq 0 -and $r.text -match "診断" -and $r.text -match "L1-12") "exit=$($r.code)"
$r = Invoke-Kami "diagnose `"$demo`" --json" "04_diagnose_json"
$ok = $false
try { $j = $r.text | ConvertFrom-Json; $ok = ($r.code -eq 0 -and $j.issues.Count -gt 0) } catch { $ok = $false }
Add-Result "diagnose --json is valid JSON" $ok "exit=$($r.code)"

# ---- fix
$fixedDir = Join-Path $Work "整形 結果"
$r = Invoke-Kami "fix `"$demo`" -o `"$fixedDir`"" "05_fix"
$tidy = Join-Path $fixedDir "神エクセル デモ_tidy.xlsx"
$changes = Join-Path $fixedDir "神エクセル デモ_changes.csv"
Add-Result "fix exits 0" ($r.code -eq 0) "exit=$($r.code)"
Add-Result "fixed xlsx exists" (Test-Path $tidy) $tidy
Add-Result "changes log exists" (Test-Path $changes) $changes

# ---- score: must match the Linux results 98/60/90
$r = Invoke-Kami "score `"$demo`" --after `"$tidy`" --json" "06_score_json"
$got = ""
try {
  $j = $r.text | ConvertFrom-Json
  $b = @($j.before.levels.L1.score, $j.before.levels.L2.score, $j.before.levels.L3.score) -join "/"
  $a = @($j.after.levels.L1.score, $j.after.levels.L2.score, $j.after.levels.L3.score) -join "/"
  $got = "$b -> $a"
} catch { $got = "unparsable" }
Add-Result "score matches Linux (0/0/0 -> 98/60/90)" ($r.code -eq 0 -and $got -eq "0/0/0 -> 98/60/90") $got
$r = Invoke-Kami "score `"$demo`" --after `"$tidy`"" "07_score_text"
Add-Result "score (text) exits 0" ($r.code -eq 0 -and $r.text -match "98") "exit=$($r.code)"

# ---- explain
$r = Invoke-Kami "explain `"$demo`"" "08_explain"
Add-Result "explain exits 0 and prints Japanese" ($r.code -eq 0 -and $r.text -match "自動で直しました") "exit=$($r.code)"

# ---- merge two same-format files
$mdir = Join-Path $Work "結合 入力"
New-Item -ItemType Directory -Force -Path $mdir | Out-Null
$py = Join-Path $LogDir "make_merge_inputs.py"
@'
import sys
from openpyxl import Workbook
out = sys.argv[1]
for name, rows in (("2021年 実績.xlsx", [["支店", "件数(件)"], ["甲", 1], ["乙", 2], ["丙", 3]]),
                   ("2022年 実績.xlsx", [["支店", "件数(件)"], ["甲", 4], ["乙", 5], ["丙", 6]])):
    wb = Workbook(); ws = wb.active
    for r in rows: ws.append(r)
    wb.save(out + "\\" + name)
'@ | Out-File $py -Encoding utf8
python $py $mdir
$mout = Join-Path $Work "結合 出力"
$r = Invoke-Kami "merge `"$mdir\2021年 実績.xlsx`" `"$mdir\2022年 実績.xlsx`" -o `"$mout`" --json" "09_merge_json"
$ok = $false; $detail = "exit=$($r.code)"
try {
  $j = $r.text | ConvertFrom-Json
  $ok = ($r.code -eq 0 -and $j.merged_groups -eq 1 -and (Test-Path (Join-Path $mout "merged_tidy.xlsx")))
  $detail += " merged_groups=$($j.merged_groups) unmerged=$($j.unmerged_tables)"
} catch { $ok = $false }
Add-Result "merge two files into one table" $ok $detail

# ---- .xls input (fixture generated on the runner with xlwt, BSD)
$xls = Join-Path $Work "旧形式 データ.xls"
$pyxls = Join-Path $LogDir "make_xls.py"
@'
import sys, xlwt
wb = xlwt.Workbook(); ws = wb.add_sheet("S")
for j, h in enumerate(["都道府県", "市区町村", "人口(人)"]): ws.write(0, j, h)
ws.write_merge(1, 2, 0, 0, "東京都")
ws.write(1, 1, "千代田区"); ws.write(1, 2, 10)
ws.write(2, 1, "中央区"); ws.write(2, 2, "２０")
ws.write(3, 0, "大阪府"); ws.write(3, 1, "北区"); ws.write(3, 2, 30)
wb.save(sys.argv[1])
'@ | Out-File $pyxls -Encoding utf8
python $pyxls $xls
$r = Invoke-Kami "diagnose `"$xls`"" "10_xls_diagnose"
Add-Result ".xls diagnose exits 0 and reports the legacy format" ($r.code -eq 0 -and $r.text -match "旧形式") "exit=$($r.code)"
$xout = Join-Path $Work "旧形式 出力"
$r = Invoke-Kami "fix `"$xls`" -o `"$xout`"" "11_xls_fix"
Add-Result ".xls fix writes a tidy xlsx" ($r.code -eq 0 -and (Test-Path (Join-Path $xout "旧形式 データ_tidy.xlsx"))) "exit=$($r.code)"

# ---- gui: localhost server answers 200, then is killed
$guiLog = Join-Path $LogDir "12_gui.txt"
$p = Start-Process -FilePath $Exe -ArgumentList "gui", "--no-browser", "--port", "8799" -PassThru -RedirectStandardOutput $guiLog -RedirectStandardError (Join-Path $LogDir "12_gui_err.txt") -WindowStyle Hidden
$status = 0; $body = ""
for ($i = 0; $i -lt 40; $i++) {
  Start-Sleep -Milliseconds 750
  try {
    $resp = Invoke-WebRequest -Uri "http://127.0.0.1:8799/" -UseBasicParsing -TimeoutSec 5
    $status = [int]$resp.StatusCode; $body = [string]$resp.Content
    if ($status -eq 200) { break }
  } catch { }
}
$hasJp = $body -match "ドラッグ"
Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2
$dead = -not (Get-Process -Id $p.Id -ErrorAction SilentlyContinue)
Add-Result "gui server on 127.0.0.1:8799 returns HTTP 200 with the Japanese page" ($status -eq 200 -and $hasJp) "status=$status"
Add-Result "gui server killed" $dead ""

# ---- .bat launchers (as shipped). Both end in `pause`; feed it a newline.
# They install the folder they live in (`pip install .`), so run them in a copy of the repository in a folder
# whose name is Japanese and contains a space, like an extracted ZIP.
$batWork = Join-Path $Work "kami-excel 展開"
robocopy $Repo $batWork /E /XD .git .venv dist build .pytest_cache __pycache__ smoke-logs /NFL /NDL /NJH /NJS /NP | Out-Null
$setupLog = Join-Path $LogDir "13_bat_setup.txt"
$setupBatch = Join-Path $LogDir "run_13_bat_setup.bat"
[IO.File]::WriteAllBytes($setupBatch, [Text.Encoding]::GetEncoding(932).GetBytes("@echo off`r`nchcp 932 >nul`r`ncd /d `"$batWork`"`r`necho.| call kami-setup-windows.bat`r`n"))
cmd /c "`"$setupBatch`" > `"$setupLog`" 2>&1"
$setupCode = $LASTEXITCODE
$venvPy = Join-Path $batWork ".venv\Scripts\python.exe"
Add-Result "kami-setup-windows.bat creates .venv and installs kami" ($setupCode -eq 0 -and (Test-Path $venvPy)) "exit=$setupCode"
$guiBatLog = Join-Path $LogDir "14_bat_gui.txt"
$guiBatch = Join-Path $LogDir "run_14_bat_gui.bat"
[IO.File]::WriteAllBytes($guiBatch, [Text.Encoding]::GetEncoding(932).GetBytes("@echo off`r`nchcp 932 >nul`r`ncd /d `"$batWork`"`r`necho.| call kami-gui.bat`r`n"))
$pb = Start-Process -FilePath "cmd.exe" -ArgumentList "/c", "`"$guiBatch`"" -PassThru -RedirectStandardOutput $guiBatLog -RedirectStandardError (Join-Path $LogDir "14_bat_gui_err.txt") -WindowStyle Hidden
$status = 0
for ($i = 0; $i -lt 40; $i++) {
  Start-Sleep -Milliseconds 750
  try { $resp = Invoke-WebRequest -Uri "http://127.0.0.1:8765/" -UseBasicParsing -TimeoutSec 5; $status = [int]$resp.StatusCode; if ($status -eq 200) { break } } catch { }
}
Get-CimInstance Win32_Process -Filter "Name='python.exe'" | Where-Object { $_.CommandLine -match "kami_excel gui" } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Stop-Process -Id $pb.Id -Force -ErrorAction SilentlyContinue
Add-Result "kami-gui.bat starts the localhost GUI (HTTP 200)" ($status -eq 200) "status=$status"

# ---- summary
$summary = Join-Path $LogDir "summary.txt"
$results | Format-Table -AutoSize | Out-String -Width 250 | Out-File $summary -Encoding utf8
Get-Content $summary
$failed = @($results | Where-Object { -not $_.ok }).Count
"failed: $failed / $($results.Count)" | Out-File $summary -Append -Encoding utf8
if ($env:GITHUB_STEP_SUMMARY) { Get-Content $summary | Out-File $env:GITHUB_STEP_SUMMARY -Append -Encoding utf8 }
if ($failed -gt 0) { exit 1 } else { exit 0 }
