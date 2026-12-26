# 05｜Windows Word COM 与 PowerShell 工程化避坑

> 适用环境：Windows 10/11，Microsoft Office 桌面版（非 Office 网页版/WPS 混用），Python `pywin32`，PowerShell 7（`pwsh`）。

## 1. `PermissionError: [Errno 13]` 保存 docx 失败——Word 后台残留进程锁文件

### 现象
用 `python-docx` 修改文档后执行 `doc.save(path)`，抛出：

```
PermissionError: [Errno 13] Permission denied: 'D:\\...\\报告.docx'
```

或者 `ZipFile(pkg_file, "w")` 打开失败。文件属性并不是只读（`Attributes: Archive`），当前也没有任何交互式 Word 窗口开着。

### 真凶：带窗口标题的 `/Automation -Embedding` 残留 Word
之前跑 Word COM 自动化脚本时，如果脚本中途报错退出、被强杀，或者调用方忘了 `word.Quit()`，系统里会留下一个以 `/Automation -Embedding` 参数启动的 `WINWORD.EXE`。

**关键反直觉点**：很多人清理残留 Word 时写：

```powershell
Get-Process WINWORD -ErrorAction SilentlyContinue |
    Where-Object { $_.MainWindowTitle -eq '' } |
    Stop-Process -Force
```

结果**根本没杀掉**！因为自动化 Word 一旦用 `Documents.Open()` 打开了文档，它的 `MainWindowTitle` 就不再为空，会变成类似 `"某报告.docx - Word"`（甚至会莫名打开同目录其他 docx）！所以只按“无窗口标题”过滤会漏掉真正的占用元凶。

### 正确的精确定位与清理方法
用 CIM 读取命令行参数，**只找命令行含 `/Automation` 的进程**（用户双击打开的交互式 Word 命令行只是 `WINWORD.EXE` 路径加文件参数，不含 `/Automation`）：

```powershell
# 1. 查看候选进程（先看再杀，心里有数）
Get-CimInstance Win32_Process -Filter "Name='WINWORD.EXE'" |
    Select-Object ProcessId, CreationDate, CommandLine

# 2. 只结束命令行带 /Automation 的自动化残留进程
Get-CimInstance Win32_Process -Filter "Name='WINWORD.EXE' AND CommandLine LIKE '%Automation%'" |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }

# 3. 等 1~2 秒让操作系统释放文件句柄
Start-Sleep -Seconds 2

# 4. 清理遗留的 ~$xxx.docx 所有者锁文件（注意 PowerShell 中 $ 要转义）
Get-ChildItem -LiteralPath $wordDir -Force -Filter "~`$*" |
    Remove-Item -Force -ErrorAction SilentlyContinue
```

**三条安全纪律**：
1. **绝不盲目 `taskkill /IM WINWORD.EXE /F`**：可能把用户自己开着还没保存的论文/报告杀掉，导致未保存内容丢失。
2. 结束进程后给 OS 1～2 秒释放句柄的时间，不要马上重试写入。
3. 如果仍然占用且确认没有 Word 进程，用 PowerShell 测试独占句柄确认占用状态，排查预览窗格或同步软件：
   ```powershell
   $fs = [System.IO.File]::Open($path, 'Open', 'ReadWrite', 'None'); $fs.Close()
   ```
   独占打开测试通过后，立即执行写入，不要拖很久让其他进程又打开它。

## 2. 稳健的 Word COM 导出 PDF 模板

参考实现见 `scripts/export_word_pdf.py`。核心要点：

1. **`DispatchEx` 而不是 `Dispatch`**：`win32com.client.DispatchEx('Word.Application')` 强制启动一个全新的 Word 实例，不会附着到用户桌面上已经打开的 Word 窗口里乱弹窗或误关用户文档。
2. **隐藏与静默**：`word.Visible = False`、`word.DisplayAlerts = 0`，避免保存兼容性提示、只读提示框卡死后台脚本。
3. **分页与目录顺序**：先 `doc.Repaginate()` 让 Word 完成真实分页计算，再**两轮**更新 `doc.TablesOfContents` 的 `.Update()`；随后更新页眉页脚域（页码域）。
4. **严格配对关闭与退出**：

   ```python
   import pythoncom
   import win32com.client as win32

   pythoncom.CoInitialize()
   word = win32.DispatchEx('Word.Application')
   word.Visible = False
   word.DisplayAlerts = 0
   try:
       doc = word.Documents.Open(docx_path, ReadOnly=False)
       try:
           doc.Repaginate()
           for _ in range(2):
               for toc in doc.TablesOfContents:
                   toc.Update()
           doc.Save()
           doc.ExportAsFixedFormat(OutputFileName=pdf_path, ExportFormat=17)  # 17 = wdExportFormatPDF
       finally:
           doc.Close(False)
   finally:
       word.Quit()
       pythoncom.CoUninitialize()
   ```
   即便中途导出 PDF 报错，`finally` 也会关闭文档并退出 Word，避免制造下一个锁文件的残留进程。
5. **多线程/COM 套间注意**：如果脚本里用线程并发操作 COM（不推荐对同一个 Word 实例并发），每个线程必须分别调用 `pythoncom.CoInitialize()`。串行循环最稳，一份 20 多页的说明书通常 10～20 秒完成导出。

## 3. PowerShell 7 工程化执行 Python 的常见坑

### 坑 1：here-string 内嵌套 Python 原始三引号 `r'''...'''` 引发解析错乱
在 PowerShell 里写 `$py = @' ... '@` 时，如果 Python 代码内部又用了大量 `r'''`、引号和 Windows 反斜杠路径，某些拼接/转义组合会导致 PowerShell 解析器把后续内容当成字符串或表达式的一部分，报莫名其妙的 `ParserError`（exit code 1），而且报错行号指不到真正的位置。

**稳妥做法**：
- 复杂脚本一律用文件写入工具（如编辑器、Write 工具）写成 **UTF-8 编码的 `.py` 文件**，然后执行 `python "C:\full\path\script.py"`。
- 只有几行的临时查询才用 `$py = @' ... '@; $py | python`（here-string 终结符 `'@` 必须顶格写在一行的开头，前面不能有空格！）。

### 坑 2：`&&` 与 `||` 的版本差异，以及末尾空结果导致的“假失败”
- Windows 自带的 Windows PowerShell 5.1 **不支持** `&&` / `||`（用了直接语法报错）；PowerShell 7（`pwsh`）支持。如果用户偏好要求“禁用 PowerShell 5.1”，统一使用 PowerShell 7 工具执行。
- PowerShell 里只要最后执行的一条命令返回了非零退出码（或报错），整条命令对外返回的 `exit code` 就可能是 `1`——**哪怕前面的 Python 已经全部成功打印了 `ALL_DONE`**。
  - 典型场景：Python 跑完打印成功，紧接着收尾跑 `Get-Process WINWORD`（此刻已经没有 Word 进程了），`Get-Process` 抛非终止错误导致整条命令 `exit code = 1`。
  - 避免方法：判断成功看 Python 进程自身的退出码和明确成功标记，例如：
    ```powershell
    python my_script.py
    $pyExit = $LASTEXITCODE
    Write-Host "PY_EXIT=$pyExit"
    # 清理动作后面加 -ErrorAction SilentlyContinue，并以显式 exit $pyExit 结尾
    exit $pyExit
    ```
  - 不要因为工具层报了 `exit code 1` 就不看 stdout 直接盲目重跑——对于非幂等的插入脚本（例如“在文档开头插入封面”），盲目重跑会插入两份封面！
  - 给非幂等脚本加**幂等保护**：比如检查备份目录是否非空、检查文档前几个段落是否已经包含目标封面标题/说明文字，若已处理则拒绝重复插入或直接跳过。本例实战中就因为切换环境期间脚本在后台跑过一次，后来重跑触发了备份目录非空保护才避免了双重插入。

## 4. 多环境 / 多设备切换时的执行环境陷阱（AI 助手特别注意）

如果你在支持多执行环境（例如本机 Windows PC + 云端 Linux 主机）的 AI 客户端里让助手干活，还要注意：
- 用户从桌面端切到手机端或云端设备时，执行环境可能会自动切到 `vm`（Linux 云主机）。Linux 云主机上**既没有你的 `D:\` 盘文件，也没有安装 Microsoft Word 桌面版**。
- 跨环境切换前，助手应显式确认当前环境 ID 和操作系统（`manage_environment` 切换后检查返回的 `env_id`），所有操作文件路径必须是当前环境能访问到的本地路径。
- 在非幂等文件修改期间如果发生环境切换，重新上手第一件事是**检查目标文件当前内容和时间戳、检查备份目录是否已生成**，确认前一次脚本到底执行了没有，再决定是继续还是回滚。
