---
name: chem-design-automation-pitfalls
description: 化工流程模拟与报告自动化避坑指南，覆盖 Aspen Plus COM 模型收敛修复与液相稳定性提示判别、共沸脱水建模（塔内两相+塔外分相器）、组分代号与化学计量核验、Casebook 原生泵/换热器选型复核、python-docx 封面跨文档复制/首行缩进清零/OMML 公式规则以及 Windows Word COM 导出与残留进程锁文件清理。当处理 Aspen Plus 精馏塔收敛报错或相稳定性警告、化工设计说明书编写、用 python-docx 批量生成或统一封面/公式、以及 Word COM 导出 PDF 遇到文件占用时使用。
---

# 化工设计模拟与报告自动化避坑（Agent Skill）

用于避免在 Aspen 模型修复、设备选型核对、python-docx 报告生成与 Word COM 导出中重复踩坑。

## 核心工作流与红线

### 1. 动 Aspen 模型前先备份，修好后必须冷启动验证
- **永远保留原始 `.bkp` / `.apw` 只读副本**；正式回写前先用独立文件试跑。
- **不要只看界面“运行完成”**：读取并交叉核对 `CVSTAT`、`converged`、撕裂流股误差、模块 `blkstat` 和进出料质量/能量闭合。
- 用 COM `Run2` 内存收敛后，**重新打开保存的文件独立冷启动再跑一次**（条件允许做 2～3 次冷启动），排除撕裂流初值带来的假收敛。
- 收敛达标的模型立即“锁定”：后续生成说明书只读快照，不再用 COM 反复打开修改同一正式文件。

### 2. 强非理想共沸脱水：优先“塔内两相 + 塔外分相器”
- 水/甲苯、水/环己烷等部分互溶体系，塔内强制多液相容易让 Newton/BP 发散、物料不闭合。
- 稳妥路线：`RadFrac` 按常规 V-L 两相 + `NEWTON` 算法求解，塔顶冷凝液送入下游显式 `Decanter`（分相器）模块做油水分离，油相回流、水相外排。
- **`blkstat = 2` 液相稳定性提示（`PROBLEM(S) ENCOUNTERED DURING PHASE STABILITY CHECK`）不等于结果错误**：
  - 若 `CVSTAT=0`、进出料质量相对误差接近 0、焓差与冷凝/再沸负荷闭合、下游分相器 `status=0` 且分出清晰油/水两相、产品纯度达标，可判定为可接受的相态提示。
  - 不要为了消掉非致命提示去乱改 NRTL 或开启塔内三相求解把已收敛模型改崩。
  - 详见 `references/01-aspen-convergence-and-phase-stability.md`。

### 3. 写进报告的数据先做物性/计量交叉核验
- **组分代号绝不靠猜**：用分子量（MW）和沸点核对流股主成分归属，尤其注意字母相近的醇/酮、酸/酯代号。
- **反应计量按真实机理**：烯烃与乙酸加成酯化**不生成水**（碳数、H/O 与 MW 求和验证）；醇脱氢生成酮 + H₂ 摩尔数翻倍；串联反应器区分“单块转化率”和“多块组合表观净转化率”。
- 反应器容积若按变摩尔体系精确计算，用积分停留时间 \(V=\int F_{A0}\,\mathrm{d}X/(-r_A)\)，不要不加说明地把定容空时 \(V/Q_v\) 当成精确动力学停留时间。
- 详见 `references/02-composition-and-stoichiometry-audit.md`。

### 4. 设备选型软件结果只作草稿，必须手算复核
- Casebook 等工具的原生泵选型可能取外管网 `ΔZ=0`、`Σhf=0`（只有 Aspen 泵块进出口压升）、缺饱和蒸气压 `pv` 导致 NPSH 无法判定、效率用小数（如 `0.5616`）显示；其原生换热器选型可能缺 `cp/λ/μ` 输运物性校核、未乘温差校正因子 `F`。
- 交付前自己补算扬程（含位高与管阻裕量）、NPSHa、换热面积（\(A = Q/(K \Delta T_{lm} F)\)）和标准管壳结构参数；**不合格的原生选型文件宁可不交付，也不要混进正式成果**。
- 储罐选型核对“公称容积 × 装填系数（如 0.85） ≥ 所需有效容积”。
- 详见 `references/03-casebook-and-equipment-selection.md`。

### 5. python-docx 封面与 OMML 的五条铁律
1. **跨包复制封面图片**：不能只 `deepcopy` XML 而不改 `r:embed`。用源图片 blob 调目标 `part.get_or_add_image(io.BytesIO(blob))` 重新关联（哈希部件名防覆盖目标已有图片），并重写所有 `wp:docPr/@id` 唯一、随机化 `wp14:anchorId`。
2. **封面居中段落显式清零缩进**：必须同时设 `w:ind` 的 `left="0" right="0" leftChars="0" rightChars="0" firstLine="0" firstLineChars="0"`，去掉行尾空格。否则目标 Normal 样式的 `firstLineChars="200"` 会被 Word 物化成具体 `firstLine` 缇值，导致大标题整体右偏。可用 `scripts/copy_docx_cover.py` 自动处理。
3. **防空白页**：封面末尾的 `<w:sectPr>` 分节符段落设为 1 磅精确行高紧凑段（或删掉多余空行）；正文另起页用目标首段的 `<w:pageBreakBefore/>`，不要在封面末尾放空段加 `<w:br w:type="page"/>`（分页段自己溢到新页就会多一页空白）。判断空白页属于哪一节：**看该页有没有页眉页脚、是哪一节的页眉页脚**。
4. **OMML 拼接红线**：`\mathrm{...}` 内部只放纯文本/Unicode 上下标（如 `\mathrm{m³}`），不要在里面写 `_`、`^{}`、`\cdot`、`\rightarrow`；化学式写成 `\mathrm{C}_{6}\mathrm{H}_{10}`；复合底数上标必须包花括号 `{...}^{0.2}`。最终每个 `m:t` 内不得残留 `\`、`^`、`_`。保存后用 `scripts/check_docx_quality.py` 离线质检。
5. **页眉左右分置制表位**：`tab_stops.clear_all()` 只清段落级制表位，默认 `Header` 样式里的居中制表位仍会截获第一个 `\t`。必须连样式元素 `<w:pPr><w:tabs>` 一起删掉，再设页面正文宽度对应的右对齐 tab（A4 四边 2.5 cm 时为 `Cm(16)`）。
- 详见 `references/04-python-docx-cover-and-omml.md`。

### 6. Word COM 与 PowerShell 工程纪律
- 一律 `DispatchEx('Word.Application')`、`Visible=False`、`DisplayAlerts=0`；先 `Repaginate()` 再**连续两轮**更新 `TablesOfContents` 并更新页眉页脚域；`try/finally` 中保证 `doc.Close(False)` 与 `word.Quit()`。
- 遇到 `PermissionError: [Errno 13]` 保存 docx 失败，先用 CIM 查 `Win32_Process` 中 `CommandLine LIKE '%Automation%'` 的 `WINWORD.EXE`——**不要只按 `MainWindowTitle -eq ''` 过滤**（自动化进程一旦打开了文档就有窗口标题），也**不要盲杀所有 WINWORD**（可能误关用户正在编辑的文档）。清理后再删残留的 `~$*.docx`。
- Python 脚本统一用 UTF-8 文件保存后执行，避免在 PowerShell `@'...'@` 里嵌套 Python `r'''...'''` 引发解析错乱；判断成功看脚本打印的明确成功标记与退出码，不要依赖脚本末尾空结果 `Get-Process` 的返回码。
- 详见 `references/05-windows-com-and-powershell-pitfalls.md`。

## 自带脚本速查

| 脚本 | 作用 | 快速验证 |
|---|---|---|
| `scripts/check_docx_quality.py` | 纯标准库离线检查 OMML 残留字符、XML 良构、词边界禁用词 | `python scripts/check_docx_quality.py --self-test` |
| `scripts/copy_docx_cover.py` | 安全跨文档复制封面并清零缩进、重映射图片、紧凑分节符 | `python scripts/copy_docx_cover.py --self-test` |
| `scripts/export_word_pdf.py` | Windows Word COM 两轮更新目录导出 PDF、精确管理自动化残留进程 | `python scripts/export_word_pdf.py --help` |
