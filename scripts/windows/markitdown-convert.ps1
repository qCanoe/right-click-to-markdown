param(
    [string]$Path
)

$ErrorActionPreference = "Stop"

# Time limit for one conversion attempt. Override with the MARKITDOWN_TIMEOUT_SECONDS environment variable (1 to 3600).
$DefaultTimeoutSeconds = 300
$MinTimeoutSeconds = 1
$MaxTimeoutSeconds = 3600
# Upper bound for waiting on the output pipes once the process has ended or been stopped.
# A grandchild process can keep a pipe open after its parent is gone; without a bound the script would wait forever.
$PipeDrainTimeoutMs = 5000

function Show-ErrorMessage {
    param([string]$Message)

    # Test seam: automated tests set MARKITDOWN_CONTEXT_NO_UI=1 to get the message on stderr instead of a modal dialog.
    if ($env:MARKITDOWN_CONTEXT_NO_UI -eq "1") {
        [Console]::Error.WriteLine("MESSAGE: " + $Message)
        return
    }

    Add-Type -AssemblyName System.Windows.Forms | Out-Null
    [void][System.Windows.Forms.MessageBox]::Show(
        $Message,
        "MarkItDown",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    )
}

function Get-LogPath {
    # Diagnostics go to %LOCALAPPDATA%\MarkItDown\convert.log unless MARKITDOWN_LOG_DIR overrides the folder.
    $dir = $env:MARKITDOWN_LOG_DIR
    if (-not $dir) { $dir = Join-Path $env:LOCALAPPDATA "MarkItDown" }
    return (Join-Path $dir "convert.log")
}

function Get-LogPathForMessage {
    try { return (Get-LogPath) } catch { return "(log location unavailable)" }
}

function Write-DiagnosticLog {
    param([string]$Message)

    # Logging must never break the conversion itself, so every failure here is ignored.
    try {
        $logPath = Get-LogPath
        $logDir = Split-Path -Parent $logPath
        if (-not (Test-Path -LiteralPath $logDir)) {
            New-Item -ItemType Directory -Force -Path $logDir | Out-Null
        }
        $line = (Get-Date -Format "yyyy-MM-dd HH:mm:ss") + "  " + $Message + [Environment]::NewLine
        [IO.File]::AppendAllText($logPath, $line, [System.Text.Encoding]::UTF8)
    }
    catch {
    }
}

function Get-ConversionTimeoutMs {
    $raw = $env:MARKITDOWN_TIMEOUT_SECONDS
    if ([string]::IsNullOrWhiteSpace($raw)) { return ($DefaultTimeoutSeconds * 1000) }

    $seconds = 0
    if ([int]::TryParse($raw.Trim(), [ref]$seconds) -and $seconds -ge $MinTimeoutSeconds -and $seconds -le $MaxTimeoutSeconds) {
        return ($seconds * 1000)
    }
    Write-DiagnosticLog ("Ignored MARKITDOWN_TIMEOUT_SECONDS='" + $raw + "' (expected " + $MinTimeoutSeconds + "-" + $MaxTimeoutSeconds + "); using " + $DefaultTimeoutSeconds + " seconds")
    return ($DefaultTimeoutSeconds * 1000)
}

function Stop-ProcessTree {
    param([System.Diagnostics.Process]$Process)

    if ($env:OS -eq "Windows_NT") {
        try {
            # /T ends the child processes the tool started as well; /F forces the termination.
            $taskkill = Join-Path $env:SystemRoot "System32\taskkill.exe"
            & $taskkill /PID $Process.Id /T /F > $null 2>&1
        }
        catch {
        }
    }

    # Fallback for the main process (and the only option outside Windows).
    try {
        if (-not $Process.HasExited) { $Process.Kill() }
    }
    catch {
    }
}

function Get-TaskText {
    param($Task)

    if ($Task.Status -eq [System.Threading.Tasks.TaskStatus]::RanToCompletion) { return $Task.Result }
    return ""
}

function Wait-PipeTasks {
    param(
        [System.Threading.Tasks.Task[]]$Tasks,
        [int]$TimeoutMs
    )

    try {
        [void][System.Threading.Tasks.Task]::WaitAll($Tasks, $TimeoutMs)
    }
    catch {
        # A faulted read is not fatal; the caller only uses output that completed.
    }
}

function Remove-TempFile {
    param([string]$Path)

    if (Test-Path -LiteralPath $Path -PathType Container) {
        # Never delete a directory here, and never leave Remove-Item waiting for a confirmation prompt.
        Write-DiagnosticLog ("Temporary output is a directory, not removed: '" + [System.IO.Path]::GetFileName($Path) + "'")
        return
    }

    for ($attempt = 1; $attempt -le 5; $attempt++) {
        if (-not (Test-Path -LiteralPath $Path)) { return }
        try {
            Remove-Item -LiteralPath $Path -Force -Confirm:$false -ErrorAction Stop
            return
        }
        catch {
            # The file may still be locked for a moment after the process was stopped.
            Start-Sleep -Milliseconds 300
        }
    }
    if (Test-Path -LiteralPath $Path) {
        Write-DiagnosticLog ("Could not remove temporary file '" + [System.IO.Path]::GetFileName($Path) + "'")
    }
}

function New-ReservedTempFile {
    param([string]$Path)

    # CreateNew fails if the name is already taken, and fails when the folder cannot be written to.
    # Creating the temporary file first checks writability before any conversion runs.
    $stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
    $stream.Dispose()
}

# Output names: "name.md", then "name (1).md", "name (2).md", ...
$script:OutputNumber = -1
function Get-NextFreeOutputPath {
    param([string]$Dir, [string]$Base)

    while ($true) {
        $script:OutputNumber++
        if ($script:OutputNumber -gt 9999) { throw "No free output name was found." }
        if ($script:OutputNumber -eq 0) {
            $name = $Base + ".md"
        } else {
            $name = $Base + " (" + $script:OutputNumber + ").md"
        }
        $candidate = Join-Path $Dir $name
        if (-not (Test-Path -LiteralPath $candidate)) { return $candidate }
    }
}

function Invoke-ConsoleToolNoWindow {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][string]$Arguments,
        [Parameter(Mandatory = $true)][int]$TimeoutMs
    )

    $pinfo = New-Object System.Diagnostics.ProcessStartInfo
    $pinfo.FileName = $FilePath
    $pinfo.Arguments = $Arguments
    $pinfo.UseShellExecute = $false
    $pinfo.CreateNoWindow = $true
    $pinfo.RedirectStandardInput = $true
    $pinfo.RedirectStandardOutput = $true
    $pinfo.RedirectStandardError = $true
    # Decode the child's output as UTF-8, not as the console code page, so Arabic text survives.
    $pinfo.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    $pinfo.StandardErrorEncoding = [System.Text.Encoding]::UTF8
    # Ask Python to write UTF-8 regardless of the Windows locale (PEP 540 and PYTHONIOENCODING).
    $pinfo.EnvironmentVariables["PYTHONUTF8"] = "1"
    $pinfo.EnvironmentVariables["PYTHONIOENCODING"] = "utf-8"

    $p = New-Object System.Diagnostics.Process
    $p.StartInfo = $pinfo

    try {
        [void]$p.Start()
    }
    catch {
        # The tool could not be launched at all (missing or corrupt executable, blocked by policy...).
        $reason = $_.Exception.GetType().FullName + ": " + $_.Exception.Message
        Write-DiagnosticLog ("Start failed for '" + $FilePath + "' :: " + $reason)
        $p.Dispose()
        return @{ ExitCode = -1; StartFailed = $true; TimedOut = $false; StdErr = $reason }
    }

    try {
        # No answer will ever be typed. Closing stdin makes a prompt receive end-of-file and fail,
        # instead of waiting for input until the time limit.
        try { $p.StandardInput.Close() } catch { }

        # Drain both pipes concurrently. Reading one pipe to its end while the child
        # fills the other (default pipe buffer is small) blocks both processes forever.
        $stdoutTask = $p.StandardOutput.ReadToEndAsync()
        $stderrTask = $p.StandardError.ReadToEndAsync()
        $tasks = [System.Threading.Tasks.Task[]]@($stdoutTask, $stderrTask)

        if (-not $p.WaitForExit($TimeoutMs)) {
            # Time limit reached: end the process tree, then stop waiting for the pipes.
            Stop-ProcessTree -Process $p
            [void]$p.WaitForExit($PipeDrainTimeoutMs)
            Wait-PipeTasks -Tasks $tasks -TimeoutMs $PipeDrainTimeoutMs
            return @{ ExitCode = -1; StartFailed = $false; TimedOut = $true; StdErr = "" }
        }

        # The process has ended. A grandchild may still hold the pipes open, so this wait is bounded as well.
        Wait-PipeTasks -Tasks $tasks -TimeoutMs $PipeDrainTimeoutMs

        return @{
            ExitCode    = $p.ExitCode
            StartFailed = $false
            TimedOut    = $false
            StdErr      = (Get-TaskText $stderrTask)
        }
    }
    finally {
        # Release the process handle in every case: success, failure, timeout, or an exception above.
        $p.Dispose()
    }
}

# Last resort for an error nothing else handled: a plain message for the user, the technical detail in the log.
trap {
    Write-DiagnosticLog ("Unexpected error (" + $_.Exception.GetType().FullName + ") at line " + $_.InvocationInfo.ScriptLineNumber)
    Show-ErrorMessage ("MarkItDown could not finish this conversion.`n`nDetails were written to:`n" + (Get-LogPathForMessage))
    exit 1
}

if (-not $Path) {
    Show-ErrorMessage "No input file was passed to the context-menu script."
    exit 1
}

if ($Path.IndexOf('"', [System.StringComparison]::Ordinal) -ge 0) {
    Show-ErrorMessage "Invalid path: contains a double-quote character."
    exit 1
}

$pythonCmd = Get-Command python -ErrorAction SilentlyContinue | Select-Object -First 1
$markitdownCmd = Get-Command markitdown -ErrorAction SilentlyContinue | Select-Object -First 1

if (-not $pythonCmd -and -not $markitdownCmd) {
    Show-ErrorMessage "Could not find `"python`" or `"markitdown`".`n`nInstall MarkItDown first (for example: pip install `"markitdown[all]`")."
    exit 1
}

try {
    $inputPath = (Resolve-Path -LiteralPath $Path).Path
}
catch {
    Show-ErrorMessage "Input file not found:`n$Path"
    exit 1
}

if ([System.IO.Path]::GetExtension($inputPath).ToLowerInvariant() -eq ".md") {
    Show-ErrorMessage "The file is already Markdown; nothing to convert:`n$inputPath"
    exit 1
}

$outputDir = [System.IO.Path]::GetDirectoryName($inputPath)
$outputBase = [System.IO.Path]::GetFileNameWithoutExtension($inputPath)
# Never overwrite an existing file: the first free name is "name.md", then "name (1).md", "name (2).md", ...
$finalOutput = Get-NextFreeOutputPath -Dir $outputDir -Base $outputBase
$tempOutput = Join-Path $outputDir ($outputBase + ".tmp-markitdown-" + [guid]::NewGuid().ToString("N") + ".md")

try {
    New-ReservedTempFile -Path $tempOutput
}
catch {
    Write-DiagnosticLog ("Output folder not writable (" + $_.Exception.GetType().FullName + ")")
    Show-ErrorMessage ("The output folder is not writable, so nothing was converted:`n$outputDir`n`nDetails were written to:`n" + (Get-LogPathForMessage))
    exit 1
}

$timeoutMs = Get-ConversionTimeoutMs
$timeoutSeconds = [int]($timeoutMs / 1000)
$inputName = [System.IO.Path]::GetFileName($inputPath)

$converted = $false
$written = $false
$timedOut = $false
$emptyOutput = $false
$lastStdErr = ""
$lastExitCode = 0
$attempts = 0
$startFailures = 0

try {
    if ($pythonCmd) {
        $attempts++
        $argsLine = "-m markitdown `"$inputPath`" -o `"$tempOutput`""
        $r = Invoke-ConsoleToolNoWindow -FilePath $pythonCmd.Source -Arguments $argsLine -TimeoutMs $timeoutMs
        if ($r.StartFailed) {
            $startFailures++
            $lastStdErr = $r.StdErr
        }
        elseif ($r.TimedOut) {
            $timedOut = $true
            Write-DiagnosticLog ("Timed out after " + $timeoutSeconds + "s for '" + $inputName + "' (python); stop issued to the process and its children")
        }
        else {
            $lastStdErr = $r.StdErr
            $lastExitCode = $r.ExitCode
            if ($r.ExitCode -eq 0 -and (Test-Path -LiteralPath $tempOutput)) {
                $converted = $true
            }
        }
    }

    # A timeout is not retried with the other tool: that would double the wait for the user.
    if (-not $converted -and $markitdownCmd -and -not $timedOut) {
        $attempts++
        $argsLine = "`"$inputPath`" -o `"$tempOutput`""
        $r = Invoke-ConsoleToolNoWindow -FilePath $markitdownCmd.Source -Arguments $argsLine -TimeoutMs $timeoutMs
        if ($r.StartFailed) {
            $startFailures++
            $lastStdErr = $r.StdErr
        }
        elseif ($r.TimedOut) {
            $timedOut = $true
            Write-DiagnosticLog ("Timed out after " + $timeoutSeconds + "s for '" + $inputName + "' (markitdown); stop issued to the process and its children")
        }
        else {
            $lastStdErr = $r.StdErr
            $lastExitCode = $r.ExitCode
            if ($r.ExitCode -eq 0 -and (Test-Path -LiteralPath $tempOutput)) {
                $converted = $true
            }
        }
    }

    # A zero-byte file is not a conversion result: it would replace nothing and look like success.
    if ($converted -and (Get-Item -LiteralPath $tempOutput).Length -eq 0) {
        $converted = $false
        $emptyOutput = $true
        Write-DiagnosticLog ("Empty output for '" + $inputName + "'; nothing written")
    }

    if ($converted) {
        # No -Force: Move-Item refuses to replace an existing file. If another program took the name
        # after the check, the next free name is used instead.
        for ($moveTry = 0; $moveTry -lt 50 -and -not $written; $moveTry++) {
            try {
                Move-Item -LiteralPath $tempOutput -Destination $finalOutput -ErrorAction Stop
                $written = $true
            }
            catch {
                Write-DiagnosticLog ("Move attempt " + ($moveTry + 1) + " failed (" + $_.Exception.GetType().FullName + ")")
                if (Test-Path -LiteralPath $finalOutput) {
                    $finalOutput = Get-NextFreeOutputPath -Dir $outputDir -Base $outputBase
                }
                else {
                    break
                }
            }
        }
        if (-not $written) {
            Show-ErrorMessage ("Could not write the output file. Nothing was replaced.`n$inputPath`n`nDetails were written to:`n" + (Get-LogPathForMessage))
            exit 1
        }
    }
}
finally {
    # Whatever happened above, the temporary file must not stay behind.
    if (-not $written) { Remove-TempFile -Path $tempOutput }
}

if (-not $written) {
    if ($timedOut) {
        Show-ErrorMessage ("The conversion did not finish within " + $timeoutSeconds + " seconds and was stopped:`n$inputPath`n`nThe file may be very large, or the converter stopped responding. To allow more time, set the MARKITDOWN_TIMEOUT_SECONDS environment variable.`n`nDetails were written to:`n" + (Get-LogPathForMessage))
        exit 1
    }

    if ($emptyOutput) {
        Show-ErrorMessage ("The converter produced an empty file, so nothing was written:`n$inputPath`n`nDetails were written to:`n" + (Get-LogPathForMessage))
        exit 1
    }

    if ($attempts -gt 0 -and $startFailures -eq $attempts) {
        # Nothing could be launched: this is an installation or PATH problem, not a bad input file.
        Show-ErrorMessage ("Could not start Python or the MarkItDown command.`n`nCheck that MarkItDown is installed and that Python is on PATH.`n`nDetails were written to:`n" + (Get-LogPathForMessage))
        exit 1
    }

    # The converter's own output is technical and may be long: it goes to the log, not to the user.
    # The log keeps one line of at most 300 characters, so document text is not copied in full.
    if (-not [string]::IsNullOrWhiteSpace($lastStdErr)) {
        # The cause of a Python error is its LAST non-empty line; the start is the traceback frames.
        $lastLine = @($lastStdErr -split "`r?`n" | Where-Object { $_.Trim() -ne "" }) | Select-Object -Last 1
        $oneLine = ([string]$lastLine).Trim()
        # Paths in the message would reveal the user's folder: write the folder as <folder> instead.
        $oneLine = [regex]::Replace($oneLine, [regex]::Escape($outputDir), "<folder>", "IgnoreCase")
        if ($oneLine.Length -gt 300) { $oneLine = $oneLine.Substring(0, 297) + "..." }
        Write-DiagnosticLog ("Converter output for '" + $inputName + "': " + $oneLine)
    }
    Write-DiagnosticLog ("Conversion failed for '" + $inputName + "' exit=" + $lastExitCode)

    $hint = ""
    if ($tempOutput.Length -gt 259) {
        $hint = "`n`nThe file path is longer than Windows allows by default. Move the file to a shorter folder, or enable long paths in Windows."
    }
    Show-ErrorMessage ("Conversion failed for:`n$inputPath" + $hint + "`n`nDetails were written to:`n" + (Get-LogPathForMessage))
    exit 1
}
