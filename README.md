# Right Click to Markdown 
**One-click Markdown from File Explorer**

[简体中文](README.zh-CN.md) | [English](README.md)

Right-click a file in File Explorer and choose **Convert to Markdown (MarkItDown)** to create a `.md` file **in the same folder**, with the same base name. An existing file is never overwritten: the new file is named `name (1).md`, `name (2).md`, and so on. A `.md` file is not converted. Conversion is powered by [MarkItDown](https://github.com/microsoft/markitdown). This repository adds installer scripts under `scripts/windows/` and a no-console launcher.

---

## 1. Requirements

- **OS**: Windows 10/11 (context menu is Windows-only)
- **Python**: 3.10+ (same as MarkItDown)
- A **virtual environment** is recommended (examples below use `venv`; Conda works too)

---

## 2. Install MarkItDown

**Option A: from PyPI (typical)**

In PowerShell or Command Prompt:

```bash
python -m pip install --upgrade pip
python -m pip install "markitdown[all]"
```

To install only some formats, replace `[all]` with e.g. `[pdf,docx,pptx]`.

> Without the optional dependencies, Word, Excel, PowerPoint and PDF files fail to convert (`MissingDependencyException`). Use `[all]` unless you know which formats you need.

**Option B: editable install from this repo**

If you cloned this monorepo and want to work against the local package:

```bash
cd <repository-root>
python -m pip install -e "packages/markitdown[all]"
```

**Verify** (either command succeeding is enough):

```bash
markitdown --version
```

or:

```bash
python -m markitdown --version
```

If the command is not found, ensure your Python **Scripts** folder is on the **user or system PATH**. Explorer-launched tools may see a smaller PATH than your terminal; adding that **Scripts** path to user environment variables usually fixes it.

---

## 3. Install the Explorer context menu

1. **Get the scripts**  
   Clone this repository and keep the folder `scripts/windows/` (contains `install-markitdown-context-menu.ps1`, `markitdown-convert.ps1`, `markitdown-convert-launcher.vbs`).

2. **Register the menu item**  
   Open PowerShell at the repository root and run:

   ```powershell
   Set-Location <repository-root>
   .\scripts\windows\install-markitdown-context-menu.ps1
   ```

   If execution policy blocks scripts, use:

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\windows\install-markitdown-context-menu.ps1"
   ```

3. **Refresh the menu**  
   If the new verb does not appear immediately, restart **Windows Explorer** in Task Manager, or sign out and back in.

4. **Use**  
   Right-click a file → **Convert to Markdown (MarkItDown)**.

   **Where the output goes:** the `.md` file is written **in the same folder** as the source file, with the same base name.

   **Existing files are never replaced.** If `report.md` already exists, the new file is `report (1).md`, then `report (2).md`, and so on. Your existing file stays as it is.

   **A Markdown file is not converted.** Choosing the command on a `.md` file shows a message and does nothing.

   **Temporary files:** while a conversion runs, a file named `report.tmp-markitdown-<id>.md` may appear in the same folder. It is removed when the conversion ends, whether it succeeded or not.

> The installer writes **absolute paths** under `HKCU`. If you **move** this repository, run the install script again from the new location.

---

## 4. Uninstall the context menu

From the repository root:

```powershell
.\scripts\windows\install-markitdown-context-menu.ps1 -Uninstall
```

This removes only the context-menu entry. It does not uninstall MarkItDown or Python, and it does not delete any `.md` files you created.

---

## 5. Time limit

Each conversion stops after **300 seconds** by default. If the converter does not finish in time, it is stopped, together with the processes it started, and you see this message:

> The conversion did not finish within 300 seconds and was stopped…

**To change the limit**, set the `MARKITDOWN_TIMEOUT_SECONDS` environment variable to a whole number of seconds between **1** and **3600**.

For the current user, in PowerShell:

```powershell
[Environment]::SetEnvironmentVariable("MARKITDOWN_TIMEOUT_SECONDS", "600", "User")
```

Explorer normally reads environment variables when you sign in, so **sign out and back in** after changing it. A value outside 1 to 3600, or one that is not a whole number, is ignored: the default of 300 seconds is used and the event is written to the log.

To remove the setting, run `[Environment]::SetEnvironmentVariable("MARKITDOWN_TIMEOUT_SECONDS", $null, "User")`.

---

## 6. Errors and the log

Messages are short. Technical detail is written to a log file, not shown in the dialog.

| Message starts with | Meaning | What to do |
|---|---|---|
| `The file is already Markdown` | The selected file ends in `.md`. | Nothing to convert. |
| `Input file not found` | The file was moved or deleted. | Select the file again. |
| `The output folder is not writable` | Windows refused to create a file in that folder. | Check the folder's permissions, or move the file. |
| `Could not find "python" or "markitdown"` | MarkItDown is not on PATH. | Install MarkItDown (section 2). |
| `Could not start Python` | The command could not be started. | Check the installation, and that Python is on PATH. |
| `Conversion failed` | The converter returned an error. | Open the log for the reason. |
| `The converter produced an empty file` | The converter finished but found no text. Images without text behave this way. | Nothing was written. |
| `The conversion did not finish within …` | The time limit was reached. | Increase `MARKITDOWN_TIMEOUT_SECONDS` (section 5). |
| `The file path is longer than Windows allows` | The path is too long for Windows by default. | Move the file to a shorter folder, or enable long paths. |

**Log file:** `%LOCALAPPDATA%\MarkItDown\convert.log`. Open it with Notepad: press **Win + R**, type `%LOCALAPPDATA%\MarkItDown`, and press Enter.

To write the log somewhere else, set `MARKITDOWN_LOG_DIR` the same way as the time limit.

**What the log contains:** the time, the **file name** (not the folder), the exit code, and the **last line** of the converter's error output, which states the cause. Folder paths in that line are written as `<folder>`, and the line is truncated to 300 characters. The cause line can occasionally include text from the document, so treat the log as private.

---

## 7. Running the tests (developers)

The tests are plain PowerShell scripts with no external modules. They run under **Windows PowerShell 5.1** and **PowerShell 7**.

```powershell
cd scripts\windows\tests

# Full suite with a fake markitdown package (no real conversion needed)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Test-ConvertScript.ps1
pwsh.exe       -NoProfile -ExecutionPolicy Bypass -File .\Test-ConvertScript.ps1

# Real conversions of the sample files (needs markitdown[all] installed for python)
pwsh.exe -NoProfile -ExecutionPolicy Bypass -File .\Test-ConvertScript.ps1 -UseRealMarkItDown
```

The exit code is `0` when every check passes and `1` otherwise. A check that cannot run on the current host is reported as `SKIP`, and skipped checks are not counted as passed.

The same tests run in GitHub Actions on `windows-latest` for both shells: `.github/workflows/windows-tests.yml`.

---

*Upstream MarkItDown: <https://github.com/microsoft/markitdown>*
