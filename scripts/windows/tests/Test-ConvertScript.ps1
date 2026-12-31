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

args = sys.argv[1:]
src = args[0]
dst = args[args.index("-o") + 1]
mode = os.environ.get("FAKE_MD_MODE", "ok")

if mode == "fail":
    sys.stderr.write("fake failure: unsupported content")
    sys.exit(1)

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

function Check([bool]$Condition, [string]$Name) {
    if ($Condition) { $script:Passed++; Write-Output ("PASS  " + $Name) }
    else            { $script:Failed++; Write-Output ("FAIL  " + $Name) }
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
    $p = New-Object System.Diagnostics.Process
    $p.StartInfo = $psi
    [void]$p.Start()
    $outTask = $p.StandardOutput.ReadToEndAsync()
    $errTask = $p.StandardError.ReadToEndAsync()
    $finished = $p.WaitForExit(60000)
    if (-not $finished) {
        $p.Kill()
        $p.WaitForExit()
        $p.Dispose()
        return [pscustomobject]@{ Code = -1; TimedOut = $true; Text = "" }
    }
    $p.WaitForExit()
    $text = $outTask.Result + $errTask.Result
    $code = $p.ExitCode
    $p.Dispose()
    return [pscustomobject]@{ Code = $code; TimedOut = $false; Text = $text }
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
# Cleanup and summary
# ---------------------------------------------------------------------------
Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue
Write-Output ""
Write-Output ("Summary ($psLabel): Passed: " + $script:Passed + "  Failed: " + $script:Failed)
if ($script:Failed -gt 0) { exit 1 }
exit 0
