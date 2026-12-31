# Right Click to Markdown · Windows 右键一键转为 Markdown

 [简体中文](README.zh-CN.md) | [English](README.md)

在资源管理器中右键文件，选择 **Convert to Markdown (MarkItDown)**，会在**同目录**生成与源文件同名的 `.md` 文件。已存在的文件不会被覆盖，新文件会命名为 `name (1).md`、`name (2).md` 等；`.md` 文件不会被转换。转换引擎来自 [MarkItDown](https://github.com/microsoft/markitdown)；本仓库在 `scripts/windows/` 中提供右键菜单安装与无控制台调用封装。

---

## 一、环境要求

- **操作系统**：Windows 10/11（右键菜单仅适用于 Windows）
- **Python**：3.10 及以上（与 MarkItDown 一致）
- 建议使用 **虚拟环境**（下文以 `venv` 为例，Anaconda 亦可）

---

## 二、安装 MarkItDown

**方式 A：从 PyPI 安装（常用）**

在 PowerShell 或「命令提示符」中执行：

```bash
python -m pip install --upgrade pip
python -m pip install "markitdown[all]"
```

若只需部分格式，可将 `[all]` 换成 `[pdf,docx,pptx]` 等组合。

> 未安装可选依赖时，Word、Excel、PowerPoint 和 PDF 文件会转换失败（`MissingDependencyException`）。除非确定只需要某些格式，请使用 `[all]`。

**方式 B：从本仓库源码可编辑安装**

若已克隆本仓库并希望使用本地包开发或调试：

```bash
cd <本仓库根目录>
python -m pip install -e "packages/markitdown[all]"
```

**验证安装**（任选一条成功即可）：

```bash
markitdown --version
```

或：

```bash
python -m markitdown --version
```

若找不到命令，请确认所用 Python 安装目录下的 `Scripts` 已加入**用户或系统 PATH**。从资源管理器右键运行时，PATH 可能比当前终端更少，建议把该 `Scripts` 配进用户环境变量。

---

## 三、安装本仓库的右键菜单

1. **获取脚本**  
   克隆本仓库，并确保存在目录 `scripts/windows/`（内含 `install-markitdown-context-menu.ps1`、`markitdown-convert.ps1`、`markitdown-convert-launcher.vbs`）。

2. **安装菜单**  
   在仓库根目录打开 PowerShell，执行：

   ```powershell
   Set-Location <本仓库根目录>
   .\scripts\windows\install-markitdown-context-menu.ps1
   ```

   若提示无法运行脚本（执行策略），可改用：

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\windows\install-markitdown-context-menu.ps1"
   ```

3. **使菜单生效**  
   若右键未出现新项：在任务管理器中重启「Windows 资源管理器」，或注销/重新登录。

4. **使用**  
   在文件夹中右键目标文件 → **Convert to Markdown (MarkItDown)**。

   **输出位置：** `.md` 文件写在与源文件**同一文件夹**，基本名相同。

   **已有文件不会被替换。** 若 `report.md` 已存在，新文件为 `report (1).md`，再次转换为 `report (2).md`，以此类推。原有文件保持不变。

   **Markdown 文件不会被转换。** 对 `.md` 文件使用该命令时只显示提示，不做任何操作。

   **临时文件：** 转换过程中，同一文件夹可能出现 `report.tmp-markitdown-<id>.md`。无论成功与否，转换结束时都会删除它。

> 安装脚本会把**绝对路径**写入当前用户注册表。若**移动了**本仓库所在文件夹，需在新路径下**重新运行**安装命令。

---

## 四、卸载右键菜单

在仓库根目录执行：

```powershell
.\scripts\windows\install-markitdown-context-menu.ps1 -Uninstall
```

此操作只删除右键菜单项，不会卸载 MarkItDown 或 Python，也不会删除你已生成的 `.md` 文件。

---

## 五、转换时间限制

每次转换默认在 **300 秒**后停止。若转换器未能按时完成，它与其启动的进程会被一并停止，并显示如下提示：

> The conversion did not finish within 300 seconds and was stopped…

**修改时间限制**：将环境变量 `MARKITDOWN_TIMEOUT_SECONDS` 设为 **1 到 3600** 之间的整数（秒）。

对当前用户，在 PowerShell 中执行：

```powershell
[Environment]::SetEnvironmentVariable("MARKITDOWN_TIMEOUT_SECONDS", "600", "User")
```

资源管理器通常在登录时读取环境变量，因此修改后请**注销并重新登录**。超出 1 到 3600 范围或不是整数的值会被忽略：使用默认的 300 秒，并把该事件写入日志。

删除该设置：执行 `[Environment]::SetEnvironmentVariable("MARKITDOWN_TIMEOUT_SECONDS", $null, "User")`。

---

## 六、错误提示与日志

提示信息简短。技术细节写入日志文件，而不显示在对话框中。

| 提示开头 | 含义 | 处理方式 |
|---|---|---|
| `The file is already Markdown` | 所选文件扩展名为 `.md`。 | 无需转换。 |
| `Input file not found` | 文件已被移动或删除。 | 重新选择文件。 |
| `The output folder is not writable` | Windows 不允许在该文件夹中创建文件。 | 检查文件夹权限，或移动文件。 |
| `Could not find "python" or "markitdown"` | MarkItDown 不在 PATH 中。 | 按第二节安装 MarkItDown。 |
| `Could not start Python` | 无法启动命令。 | 检查安装，并确认 Python 在 PATH 中。 |
| `Conversion failed` | 转换器返回错误。 | 打开日志查看原因。 |
| `The converter produced an empty file` | 转换器完成，但未找到文本。无文字的图片会出现这种情况。 | 未写入任何文件。 |
| `The conversion did not finish within …` | 已达到时间限制。 | 增大 `MARKITDOWN_TIMEOUT_SECONDS`（见第五节）。 |
| `The file path is longer than Windows allows` | 路径超过 Windows 默认长度。 | 将文件移到更短的路径，或启用长路径。 |

**日志文件：** `%LOCALAPPDATA%\MarkItDown\convert.log`。在 Win + R 中输入 `%LOCALAPPDATA%\MarkItDown` 即可打开所在文件夹。

若要把日志写到其他位置，可像修改时间限制那样设置 `MARKITDOWN_LOG_DIR`。

**日志内容：** 时间、**文件名**（不含文件夹）、退出代码，以及转换器错误输出的**最后一行**（即失败原因）。该行中的文件夹路径会写为 `<folder>`，并截断为 300 个字符。原因行偶尔可能包含文档中的文字，因此请将日志视为私密文件。

---

## 七、运行测试（开发者）

测试是纯 PowerShell 脚本，不依赖外部模块，可在 **Windows PowerShell 5.1** 和 **PowerShell 7** 下运行。

```powershell
cd scripts\windows\tests

# 使用伪造 markitdown 包的完整测试（无需真实转换）
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Test-ConvertScript.ps1
pwsh.exe       -NoProfile -ExecutionPolicy Bypass -File .\Test-ConvertScript.ps1

# 对示例文件进行真实转换（需要为 python 安装 markitdown[all]）
pwsh.exe -NoProfile -ExecutionPolicy Bypass -File .\Test-ConvertScript.ps1 -UseRealMarkItDown
```

所有检查通过时退出代码为 `0`，否则为 `1`。当前环境无法执行的检查会显示为 `SKIP`，跳过的检查不计入通过数。

同样的测试会在 GitHub Actions 的 `windows-latest` 上针对两种 shell 运行：`.github/workflows/windows-tests.yml`。

---


*转换核心与上游文档：<https://github.com/microsoft/markitdown>*
