# Test-ConvertScript.ps1
# Plain-PowerShell tests for ..\markitdown-convert.ps1 (no Pester dependency).
#
# Requirements: Windows PowerShell 5.1 or PowerShell 7, and a `python` command on PATH.
# The tests shadow the markitdown package with a FAKE one via PYTHONPATH, so the real
# markitdown does not need to be installed. They prove the PowerShell plumbing, not the
# quality of the real markitdown output.
#
# Run:   powershell.exe -NoProfile -ExecutionPolicy Bypass -File Test-ConvertScript.ps1
#        pwsh.exe       -NoProfile -ExecutionPolicy Bypass -File Test-ConvertScript.ps1
# Exit code: 0 when all checks pass, 1 otherwise.

$ErrorActionPreference = "Stop"

$here      = Split-Path -Parent $MyInvocation.MyCommand.Path
$converter = (Resolve-Path -LiteralPath (Join-Path (Join-Path $here "..") "markitdown-convert.ps1")).Path
$shell     = (Get-Process -Id $PID).Path
$psLabel   = "PowerShell " + $PSVersionTable.PSVersion.ToString() + " (" + $PSVersionTable.PSEdition + ")"

if (-not (Get-Command python -ErrorAction SilentlyContinue)) {
    throw "The 'python' command was not found on PATH. Install Python or add it to PATH before running these tests."
}

# ---------------------------------------------------------------------------
# Fake 'markitdown' package. Behaviour is selected with FAKE_MD_MODE:
#   ok    writes the output file and exits 0
#   fail  writes nothing, prints a short message to stderr and exits 1
# ---------------------------------------------------------------------------
$root = Join-Path ([IO.Path]::GetTempPath()) ("mdctx-test-" + [guid]::NewGuid().ToString("N"))
$pkg  = Join-Path (Join-Path $root "lib") "markitdown"
New-Item -ItemType Directory -Force -Path $pkg | Out-Null
[IO.File]::WriteAllText((Join-Path $pkg "__init__.py"), "")
[IO.File]::WriteAllText((Join-Path $pkg "__main__.py"), @'
import os, sys
import subprocess, time

args = sys.argv[1:]
src = args[0]
dst = args[args.index("-o") + 1]
mode = os.environ.get("FAKE_MD_MODE", "ok")

if mode == "fail":
    sys.stderr.write("fake failure: unsupported content")
    sys.exit(1)

if mode == "prompt":
    # Interactive prompt: with an open, unanswered stdin this blocks forever.
    # With stdin closed it raises EOFError at once and the run fails fast.
    try:
        input("Install missing dependency? [y/N] ")
        sys.exit(0)
    except EOFError:
        sys.stderr.write("fake prompt: no input")
        sys.exit(1)

if mode == "empty":
    open(dst, "w").close()
    sys.exit(0)

if mode == "bothbig":
    sys.stdout.write("O" * (1024 * 1024))
    sys.stdout.flush()
    sys.stderr.write("E" * (1024 * 1024))
    sys.stderr.flush()
    sys.exit(1)

if mode == "hang":
    with open(dst, "w", encoding="utf-8") as f:
        f.write("partial")
    time.sleep(3600)

if mode == "hang-tree":
    child = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(3600)"])
    with open(os.environ["FAKE_MD_CHILDPIDFILE"], "w") as f:
        f.write(str(child.pid))
    with open(dst, "w", encoding="utf-8") as f:
        f.write("partial")
    time.sleep(3600)

with open(dst, "w", encoding="utf-8") as f:
    f.write("converted from " + os.path.basename(src) + "\n")
'@)

$env:PYTHONPATH                  = Join-Path $root "lib"
$env:MARKITDOWN_CONTEXT_NO_UI    = "1"
$env:MARKITDOWN_LOG_DIR          = Join-Path $root "logs"
$env:FAKE_MD_MODE                = "ok"
$logFile                         = Join-Path $env:MARKITDOWN_LOG_DIR "convert.log"

$script:Passed = 0
$script:Failed = 0
$script:Skipped = 0

function Check([bool]$Condition, [string]$Name) {
    if ($Condition) { $script:Passed++; Write-Output ("PASS  " + $Name) }
    else            { $script:Failed++; Write-Output ("FAIL  " + $Name) }
}

# A check that could not run on this host. It is reported, never counted as a pass.
function Skip([string]$Name, [string]$Reason) {
    $script:Skipped++
    Write-Output ("SKIP  " + $Name + " - " + $Reason)
}

function New-Case([string]$Name) {
    $dir = Join-Path $root $Name
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
    return $dir
}

function Write-File([string]$Path, [string]$Text) {
    [IO.File]::WriteAllText($Path, $Text, (New-Object System.Text.UTF8Encoding($false)))
}

function Read-File([string]$Path) {
    # A missing file reads as empty, so a check on it fails cleanly instead of stopping the suite.
    if (-not (Test-Path -LiteralPath $Path)) { return "" }
    return [IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
}

function Get-TempCount([string]$Dir) {
    return @(Get-ChildItem -LiteralPath $Dir -Force -Filter "*tmp-markitdown*").Count
}

# Runs the converter as a child process, drains both pipes while it runs, and
# reports the exit code and combined output. A harness-side kill after 60 seconds
# marks the run as hung instead of blocking the whole suite.
function Invoke-Converter([string]$InputPath, [string]$Mode = "ok") {
    $env:FAKE_MD_MODE = $Mode
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $shell
    # A double quote inside the argument must be escaped as \" on the command line.
    $escaped = $InputPath.Replace('"', '\"')
    $psi.Arguments = '-NoProfile -ExecutionPolicy Bypass -File "' + $converter + '" -Path "' + $escaped + '"'
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    # Stdin is an open pipe that is never written to: the same situation as an unanswered prompt.
    $psi.RedirectStandardInput = $true
    $p = New-Object System.Diagnostics.Process
    $p.StartInfo = $psi
    [void]$p.Start()
    $outTask = $p.StandardOutput.ReadToEndAsync()
    $errTask = $p.StandardError.ReadToEndAsync()
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $finished = $p.WaitForExit(90000)
    if (-not $finished) {
        $p.Kill()
        $p.WaitForExit()
        $p.Dispose()
        return [pscustomobject]@{ Code = -1; TimedOut = $true; Text = ""; Seconds = $sw.Elapsed.TotalSeconds }
    }
    $p.WaitForExit()
    $text = ""
    try { $text = $outTask.Result + $errTask.Result } catch { $text = "" }
    $code = $p.ExitCode
    $p.Dispose()
    return [pscustomobject]@{ Code = $code; TimedOut = $false; Text = $text; Seconds = $sw.Elapsed.TotalSeconds }
}

Write-Output ("Converter : " + $converter)
Write-Output ("Host      : " + $psLabel)
Write-Output ("Python    : " + ((& python -c "import sys; print(sys.version.split()[0])" 2>$null) -join ""))
Write-Output ""

# ---------------------------------------------------------------------------
# 1. Markdown input is refused
# ---------------------------------------------------------------------------
$dir = New-Case "1-md-input"
$src = Join-Path $dir "notes.md"
Write-File $src "# already markdown"
$r = Invoke-Converter $src
Check ($r.Code -eq 1 -and $r.Text -match "already Markdown")          "1a .md input: exit 1 with the 'already Markdown' message"
Check (@(Get-ChildItem -LiteralPath $dir).Count -eq 1)                "1b .md input: no output file created"

# ---------------------------------------------------------------------------
# 2. Normal conversion
# ---------------------------------------------------------------------------
$dir = New-Case "2-normal"
$src = Join-Path $dir "report.docx"
Write-File $src "source bytes"
$r = Invoke-Converter $src
$out = Join-Path $dir "report.md"
Check ($r.Code -eq 0 -and (Test-Path -LiteralPath $out))              "2a normal conversion: exit 0 and report.md created"
Check ((Read-File $out).Trim() -eq "converted from report.docx")      "2b output content comes from the converter"
Check ((Read-File $src) -eq "source bytes")                           "2c source file unchanged"
Check ((Get-TempCount $dir) -eq 0)                                    "2d no temporary file left behind"

# ---------------------------------------------------------------------------
# 3. An existing .md is never overwritten
# ---------------------------------------------------------------------------
$dir = New-Case "3-existing"
$src = Join-Path $dir "report.docx"
Write-File $src "source"
Write-File (Join-Path $dir "report.md") "EXISTING"
$r = Invoke-Converter $src
Check ((Read-File (Join-Path $dir "report.md")) -eq "EXISTING")       "3a existing report.md kept unchanged"
Check ($r.Code -eq 0 -and (Test-Path -LiteralPath (Join-Path $dir "report (1).md"))) "3b new output written as 'report (1).md'"

# ---------------------------------------------------------------------------
# 4. A series of conversions numbers the outputs
# ---------------------------------------------------------------------------
$dir = New-Case "4-series"
$src = Join-Path $dir "report.docx"
Write-File $src "source"
Write-File (Join-Path $dir "report.md") "EXISTING"
$null = Invoke-Converter $src
$null = Invoke-Converter $src
Check ((Test-Path -LiteralPath (Join-Path $dir "report (1).md")) -and (Test-Path -LiteralPath (Join-Path $dir "report (2).md"))) "4a repeated conversions create (1) and (2)"
Check ((Read-File (Join-Path $dir "report.md")) -eq "EXISTING")       "4b original report.md still unchanged"

# ---------------------------------------------------------------------------
# 5. Arabic names, spaces and non-ASCII folders
# ---------------------------------------------------------------------------
$dir = New-Case ("5-arabic " + [char]0x0645 + [char]0x062C + [char]0x0644 + "d")
$stem = "تقرير الربع الأول 2026"
$src = Join-Path $dir ($stem + ".docx")
Write-File $src "source"
$r = Invoke-Converter $src
Check ($r.Code -eq 0 -and (Test-Path -LiteralPath (Join-Path $dir ($stem + ".md")))) "5a Arabic name with spaces in a non-ASCII folder converts"

# ---------------------------------------------------------------------------
# 6. A failing converter: message shown, no output, no temporary file
# ---------------------------------------------------------------------------
$dir = New-Case "6-fail"
$src = Join-Path $dir "broken.pdf"
Write-File $src "source"
$r = Invoke-Converter $src "fail"
Check ($r.Code -eq 1 -and $r.Text -match "Conversion failed")        "6a failing converter: exit 1 with 'Conversion failed'"
Check ($r.Text -match "fake failure: unsupported content")            "6b converter's stderr shown in the message"
Check (-not (Test-Path -LiteralPath (Join-Path $dir "broken.md")))    "6c no output file after a failure"
Check ((Get-TempCount $dir) -eq 0)                                    "6d temporary file removed after a failure"

# ---------------------------------------------------------------------------
# 7. A double quote in the path is refused before anything runs
# ---------------------------------------------------------------------------
$r = Invoke-Converter 'C:\tmp\bad"name.docx' "ok"
Check ($r.Code -eq 1 -and $r.Text -match "double-quote")             "7a path with a double quote refused"

# ---------------------------------------------------------------------------
# 8. Reliability: prompts, pipes, empty output, time limit, process tree
# ---------------------------------------------------------------------------
Remove-Item Env:MARKITDOWN_TIMEOUT_SECONDS -ErrorAction SilentlyContinue

$dir = New-Case "8a-prompt"
$src = Join-Path $dir "report.docx"
Write-File $src "source"
$r = Invoke-Converter $src "prompt"
Check (-not $r.TimedOut -and $r.Seconds -lt 30 -and $r.Code -eq 1) "8a interactive prompt: fails fast instead of waiting for input"
Check ((Get-TempCount $dir) -eq 0)                                  "8a prompt: no temporary file left behind"

$dir = New-Case "8b-bothbig"
$src = Join-Path $dir "report.docx"
Write-File $src "source"
$r = Invoke-Converter $src "bothbig"
Check (-not $r.TimedOut -and $r.Code -eq 1)                         "8b 1 MB stdout + 1 MB stderr: completes without a pipe deadlock"
Check ($r.Text -match "fake failure" -or $r.Text -match "Conversion failed") "8b large output: failure still reported"
Check ((Get-TempCount $dir) -eq 0)                                  "8b large output: no temporary file left behind"

$dir = New-Case "8c-empty"
$src = Join-Path $dir "report.docx"
Write-File $src "source"
Write-File (Join-Path $dir "report.md") "EXISTING"
$r = Invoke-Converter $src "empty"
Check ($r.Code -eq 1 -and $r.Text -match "empty")                   "8c empty output file: treated as a failure"
Check (-not (Test-Path -LiteralPath (Join-Path $dir "report (1).md"))) "8c empty output: no new .md written"
Check ((Read-File (Join-Path $dir "report.md")) -eq "EXISTING")     "8c empty output: existing report.md unchanged"
Check ((Get-TempCount $dir) -eq 0)                                  "8c empty output: temporary file removed"

$dir = New-Case "8d-timeout"
$src = Join-Path $dir "report.docx"
Write-File $src "source"
Write-File (Join-Path $dir "report.md") "EXISTING"
$env:MARKITDOWN_TIMEOUT_SECONDS = "3"
$r = Invoke-Converter $src "hang"
Remove-Item Env:MARKITDOWN_TIMEOUT_SECONDS -ErrorAction SilentlyContinue
Check (-not $r.TimedOut -and $r.Code -eq 1 -and $r.Text -match "did not finish within 3 seconds") "8d 3 s limit: stopped with the time-limit message"
Check ($r.Seconds -lt 30)                                           ("8d 3 s limit: returned in bounded time (" + [math]::Round($r.Seconds,1) + " s)")
Check ((Get-TempCount $dir) -eq 0)                                  "8d timeout: temporary file removed"
Check ((Read-File (Join-Path $dir "report.md")) -eq "EXISTING" -and (Read-File $src) -eq "source") "8d timeout: existing output and source unchanged"
Check ((Read-File $logFile) -match "Timed out after 3s")            "8d timeout: event written to the log"

$dir = New-Case "8e-tree"
$src = Join-Path $dir "report.docx"
Write-File $src "source"
$childFile = Join-Path $dir "child.pid"
$env:FAKE_MD_CHILDPIDFILE = $childFile
$env:MARKITDOWN_TIMEOUT_SECONDS = "3"
$r = Invoke-Converter $src "hang-tree"
Remove-Item Env:MARKITDOWN_TIMEOUT_SECONDS, Env:FAKE_MD_CHILDPIDFILE -ErrorAction SilentlyContinue
Check (-not $r.TimedOut -and $r.Code -eq 1)                         "8e process with a child: converter returns"
$childId = 0
if (Test-Path -LiteralPath $childFile) { $childId = [int](Read-File $childFile) }
if ($env:OS -eq "Windows_NT") {
    Check ($childId -gt 0 -and -not (Get-Process -Id $childId -ErrorAction SilentlyContinue)) "8e child process ended with the tree (taskkill /T /F)"
} else {
    # Outside Windows only the parent is stopped; the child is ended here so no process is left behind.
    if ($childId -gt 0) { Stop-Process -Id $childId -Force -ErrorAction SilentlyContinue }
    Skip "8e child process ended with the tree" "not verifiable outside Windows (only the parent is stopped here)"
}

$dir = New-Case "8f-badtimeout"
$src = Join-Path $dir "report.docx"
Write-File $src "source"
$env:MARKITDOWN_TIMEOUT_SECONDS = "abc"
$r = Invoke-Converter $src "ok"
Remove-Item Env:MARKITDOWN_TIMEOUT_SECONDS -ErrorAction SilentlyContinue
Check ($r.Code -eq 0 -and (Test-Path -LiteralPath (Join-Path $dir "report.md"))) "8f invalid MARKITDOWN_TIMEOUT_SECONDS: default limit used, conversion succeeds"
Check ((Read-File $logFile) -match "Ignored MARKITDOWN_TIMEOUT_SECONDS") "8f invalid timeout value written to the log"

$dir = New-Case "8g-after-timeout"
$src = Join-Path $dir "second.docx"
Write-File $src "source2"
$r = Invoke-Converter $src "ok"
Check ($r.Code -eq 0 -and (Read-File (Join-Path $dir "second.md")).Trim() -eq "converted from second.docx") "8g next conversion works after a timeout"

# ---------------------------------------------------------------------------
# Cleanup and summary
# ---------------------------------------------------------------------------
Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue
Write-Output ""
Write-Output ("Summary ($psLabel): Passed: " + $script:Passed + "  Failed: " + $script:Failed + "  Skipped: " + $script:Skipped)
if ($script:Failed -gt 0) { exit 1 }
exit 0
