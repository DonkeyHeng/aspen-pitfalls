# chem-design-automation-pitfalls

> 化工设计竞赛与工程流程模拟自动化踩坑手册，附可直接安装的 Agent Skill 与经过自测的辅助脚本。

## Overview (English)

A practical, field-tested handbook and Agent Skill for chemical engineering design competitions and process-simulation/report automation. It documents real, reproducible pitfalls (and their verified fixes) in:

- **Aspen Plus convergence & phase behavior**: heterogeneous azeotropic dehydration (toluene/water, water/hydrocarbon mixtures under NRTL), why forcing in-column three-phase solving diverges, why **two-phase V-L columns + external decanters (`Decanter` blocks)** often work, and how to distinguish non-fatal `blkstat = 2` liquid-phase stability warnings from genuine convergence failures.
- **Thermodynamic & stoichiometric data auditing**: verifying unknown stream/component aliases by molecular weight and boiling point, addition esterification vs. condensation esterification stoichiometry, dehydrogenation mole-number doubling, and distinguishing reactor-block conversion from cascaded block net conversion.
- **Automated equipment selection tools (e.g. Casebook)**: why native pump/heat-exchanger auto-selection outputs must not be trusted blindly (zero piping pressure drop assumptions, missing saturation vapor pressure for NPSH, missing transport property outputs, uncorrected LMTD vs. `F`-corrected area), plus filling-fraction checks for storage tanks.
- **Word report automation (`python-docx` + OMML + Word COM)**: cross-package image relationship remapping and part-name collisions, inherited first-line indents skewing centered cover titles (`firstLineChars`), compact section-break paragraphs and `pageBreakBefore` vs. empty page-break paragraphs, inherited Header tab stops, and OMML exponent/subscript rules.
- **Windows / PowerShell / Office COM automation**: leftover `/Automation -Embedding` `WINWORD.EXE` processes locking `.docx` files (`PermissionError: [Errno 13]`), exact process cleanup without killing interactive user Word sessions, and `try/finally` COM lifecycle management.

Everything is sanitized: no personal names, student IDs, team names, school crests, or private local paths.

## 目录结构与阅读入口

```
chem-design-automation-pitfalls/
├── SKILL.md                                  # Agent Skill 入口（渐进式披露索引 + 红线清单）
├── references/                               # 中文详细手册（人类阅读 & Agent 按需读取）
│   ├── 01-aspen-convergence-and-phase-stability.md
│   ├── 02-composition-and-stoichiometry-audit.md
│   ├── 03-casebook-and-equipment-selection.md
│   ├── 04-python-docx-cover-and-omml.md
│   └── 05-windows-com-and-powershell-pitfalls.md
├── scripts/                                  # 可独立运行的辅助脚本（带 --self-test）
│   ├── check_docx_quality.py                 # 纯标准库：OMML 残留字符 / XML 良构 / 禁用词检查
│   ├── copy_docx_cover.py                    # 跨文档安全复制封面（重映射图片、清缩进、防空白页）
│   └── export_word_pdf.py                    # Word COM 目录更新 + PDF 导出 + 自动化进程清理
├── LICENSE
└── .github/workflows/selftest.yml            # GitHub Actions 自动跑脚本自测
```

## 详细手册目录（中文正文）

1. **[Aspen Plus 收敛、共沸脱水与液相稳定性提示](references/01-aspen-convergence-and-phase-stability.md)**
   - `CVSTAT`、`blkstat`、`converged` 与 Casebook `severity` 的区别
   - 强非理想共沸体系为什么塔内三相容易发散，塔外分相器方案怎么搭
   - 液相稳定性提示到底有没有影响：物料闭合、能量闭合、下游分相器复核四步法
   - 模型锁定与独立冷启动验证
2. **[组分代号、物料平衡与反应计量核对](references/02-composition-and-stoichiometry-audit.md)**
   - 拼音/字母缩写不能猜：用分子量、沸点和化学计量交叉核验产品归属
   - 烯烃加成酯化不产水、脱氢摩尔数倍增、串联块本体转化率 vs 组合表观转化率
   - 空管体积、空时 `V/Q` 与变容反应积分停留时间的区别
3. **[Casebook 原生选型与设备参数复核](references/03-casebook-and-equipment-selection.md)**
   - 泵选型：裸压升扬程未计管网 `ΔZ` 与 `Σhf`、缺 `pv` 导致 NPSH 无法判定、效率小数口径
   - 换热器：默认未开输运物性（`cp`、`λ`、`μ`）节点、`F` 温差校正面积差异、`Heater` 与双物流 `HeatX` 混排
   - 储罐：公称容积 × 装填系数 < 所需工作容积的隐性缺口
4. **[python-docx 封面、页眉、OMML 公式与目录](references/04-python-docx-cover-and-omml.md)**
   - 跨文档复制封面图片关系重映射、部件名冲突与 `docPr` ID 唯一性
   - 封面标题偏右根因：Normal 首行缩进物化（`firstLine=1446`）与清零写法
   - 分节符段落溢出产生空白页的诊断诀窍（看页眉页脚属于哪一节）与紧凑分节符写法
   - OMML `\mathrm{}` 不解析下划线/宏、`^{}` 漏字面量、`Header` 样式继承制表位
5. **[Windows Word COM 与 PowerShell 工程化避坑](references/05-windows-com-and-powershell-pitfalls.md)**
   - `PermissionError` 锁文件：精确识别并清理 `/Automation` 残留 Word 进程（不误杀用户窗口）
   - `DispatchEx`、目录两轮更新、`Repaginate` 与 `finally: Quit()` 模板
   - PowerShell 7 here-string 嵌套 Python 三引号解析坑、空管道返回码误判

## 作为 Agent Skill 使用

本仓库根目录带有标准 `SKILL.md`（遵循渐进式披露约定：Skill 入口保持精简，详细手册放在 `references/`，辅助工具放在 `scripts/`）。

把仓库克隆到任意支持 Agent Skills 的目录即可使用，例如：

```bash
# 方式一：通用 skills CLI（如果本地使用 npx skills 管理技能）
npx skills add DonkeyHeng/chem-design-automation-pitfalls

# 方式二：手动克隆到用户技能目录（按你的客户端约定选择其一）
git clone https://github.com/DonkeyHeng/chem-design-automation-pitfalls.git ~/.agents/skills/chem-design-automation-pitfalls
git clone https://github.com/DonkeyHeng/chem-design-automation-pitfalls.git ~/.claude/skills/chem-design-automation-pitfalls
```

> 不同客户端的技能目录约定略有差异（例如 `.claude/skills`、`.agents/skills` 或客户端自带的 `.user_skills`），请以你所用客户端的官方目录为准。

## 脚本直接使用（无需安装为 Skill）

环境要求：Python 3.10+。只有 `copy_docx_cover.py` 和 `export_word_pdf.py` 需要第三方库：

```bash
pip install python-docx lxml pywin32   # pywin32 仅 Windows Word 导出需要
```

### 1. Word 离线质量门禁（纯标准库，无需 Word）

```bash
# 自测
python scripts/check_docx_quality.py --self-test

# 检查自己的 docx：禁用特定词，且对短英文词使用词边界匹配（避免 "AI" 误伤 "MAIN"）
python scripts/check_docx_quality.py report.docx --forbid 代码 --forbid 脚本 --forbid-word AI --forbid-word Python
```

### 2. 跨文档复制封面模板

```bash
python scripts/copy_docx_cover.py --self-test

python scripts/copy_docx_cover.py \
  --source cover_template.docx --target my_report.docx --output out.docx \
  --mode replace-before-sectpr --title-index 6 --title "塔设备设计说明书" \
  --member-index 8 --note "注：本文件在原作品基础上后完善"
```

### 3. Word COM 更新目录并导出 PDF（仅 Windows）

```bash
python scripts/export_word_pdf.py --help
# 清理残留的 /Automation Word 后台进程（默认只列出、不杀；加 --kill 才结束）
python scripts/export_word_pdf.py --clean-automation
```

## 核心原则速览

- **先验证收敛与守恒，再谈设计与出报告**：`CVSTAT=0`、进出料质量闭合、焓差与热负荷闭合是底线。
- **软件自动选型结果一律视为“草稿”**：未输入管长/管件/位高就给出泵扬程、未给温差校正因子就给出换热面积的结果不能直接交付。
- **跨文档复制 XML 必做三件事**：重映射外部关系（图片 `r:embed`）、重写全局唯一 ID（`docPr`）、显式清零不该继承的段落格式（`w:ind`）。
- **所有“写完了”都必须经过渲染验证**：python-docx 写文件成功 ≠ Word 打开排版正确。导出 PDF 看页数、看封面图、看空白页和目录页码。

## 免责声明

本仓库记录的是特定版本软件环境（如 Aspen Plus V14 / 41.0、Microsoft Word 桌面版、Windows PowerShell 7、python-docx 1.x）下的工程实践经验。不同软件版本、物性包（NRTL / PR-BM 等）和模型设置的表现可能不同，使用时请结合自己的模型参数核实，不要把示例数值直接套用到自己的装置设计中。
