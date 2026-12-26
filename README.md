# Aspen Plus 使用与修模避坑手册（aspen-pitfalls）

> **聚焦 Aspen Plus 本身使用中遇到的真实问题**：不收敛调参、相稳定性提示、压力与泵/换热器建模输入、反应计量与动力学单位、数据树读取与单位换算、无界面 COM / `.bkp` 批处理。全部来自真实工程模型踩坑实测与数据树核对，附可自测的 Python 工具。

## Overview (English)

A battle-tested **Agent Skill and practical troubleshooting handbook for Aspen Plus** users (engineers, students in chemical design competitions, and researchers doing flowsheet simulation and automation on Windows):

- **Convergence, errors and phase stability**: root-cause input errors before touching solver settings (unit/decimal typos like `117 bar` vs `1.17 bar` cascading through flowsheet pressures; using a `Pump` block for pressure reduction producing negative head `-85.8 m` and negative power `-3.41 kW` instead of a `Valve`); correctly reading `CVSTAT` vs `BLKSTAT` (`0/1/2`) without false-green traps (`Run2()` returning `False` or never-run `.bkp` models producing all `None` block statuses that naive scripts miscount as "0 errors"); judging `BLKMSG` phase-stability warnings (`BLKSTAT=2`) via mass/energy closure and downstream decanter checks; field-proven RadFrac convergence recipes (`NEWTON` + `NONIDEAL`, `T-EST` temperature profiles, pressure drop, `D:F` and `BASIS_RR` ranges, why forcing 3-phase inside a column often fails versus two-phase V-L + external decanter, tear-loop isolation, warm start vs `Reinit()`).
- **Model inputs, reaction stoichiometry, and pump / heat-exchanger design checks**: component ID vs CAS anchors and missing binary interaction parameters in non-ideal thermodynamics; RStoic/RPlug stoichiometric traps (molar-volume expansion in dehydrogenation, H₂ stoichiometry and ethanol co-product in ester hydrogenation) and kinetic unit pitfalls (activation energy `kJ/mol` vs `kJ/kmol`, Arrhenius temperature in K vs °C); pump selection pitfalls using Aspen results (Aspen stream pressures omit gravitational elevation head by default, leading to underestimated `NPSHa` unless liquid level and suction losses are accounted for; two-phase suction limits; `VFLOW` in `l/min`, `IN_PRES` being ΔP and `RHO_LIQ` molar density); Shortcut `HeatX` "circular area" (Aspen's area `HX_AREAC2` is simply computed backward from your user-input `U` such as `850 W/(m²·K)` with `HX_FMTD=1.0`), LMTD correction factor `F_t ≥ 0.75`, film-resistance based `K` design and allowable pressure-drop checks.
- **Extracting Aspen results and headless automation**: real vs flag nodes (`TEMP_OUT` flag vs `RES_TEMP`), container nodes returning `.Value = 1` even with `bar` units (`PL`), reading `PBUB` / `MUMX` / `CPMX` / `KMX` via Property Sets (`STRM_UPP`) with explicit `Vapor` + `Liquid` phase qualifier columns, version-dependent `PBUB` paths (V11 `...\MIXED\LIQUID` vs newer `...\MIXED\TOTAL`), IT-calorie (`4.1868 J`) unit conversion, `InitFromArchive2` failing on `.apwz`, hidden save prompts hanging `Quit()`, per-candidate subprocess isolation for COM RPC engine crashes, STA single-thread COM worker & named-mutex ownership, and headless/offline parsing of run `.bkp` result sections (`LSET`/`IDSET`/`UNITSET` expansion, `(D, U)` unit variant lookup via `Unit Table`, `HTX_STRM` hot/cold sides, `MCompr` `WNET` shaft power and internal cooler `QNET` energy accounting).

All cases are anonymized and generalized. The handbook and `SKILL.md` are written in Chinese; helper scripts in `scripts/` include cross-platform `--self-test` suites.

---

## 中文内容导航：按你遇到的问题找答案

仓库按使用 Aspen 时最常见的 **3 类问题场景** 组织：

### 1. 模型不收敛、报错、相稳定性告警与闭合校验
📄 **[references/01-aspen-convergence-and-phase-stability.md](references/01-aspen-convergence-and-phase-stability.md)**

- **输入错误排查**：压力参数 `117` vs `1.17` 数量级笔误造成泵扬程 1482 m 连锁异常；降压位置误用 `Pump` 块导致负扬程/负功率（应改用 `Valve` 块 `P-OUT`）；`.bkp` 文本改块类型的三处同步。
- **状态码与报错判读**：`RSTAT`/`CVSTAT`/`CSSTAT`/`PPSTAT`/`UOSSTAT`/`PER_ERROR`/`ITSTAT` 真实含义对照表（含实测未收敛模型出现 `CVSTAT=2`，统一按非 0 判失败）；`BLKSTAT` 0/1/2 与 `BLKMSG`；Run-Status 没有 `ERRTXT` 节点、ControlPanel 附加态报错怎么办。
- **两大假绿勾**：没 Run 过的模型和 `Run2()` 明确返回 `False` 的失败候选都会出现“77 个模块全 None，统计 status==1 得到 0 个报错”；另一面，Aspen Plus 41.x 上**成功**的 `Run2()` 返回的是 `None` 而不是 `True`，写成 `if not doc.Run2()` 会把成功误判失败。正确的三步拦截判定法。撕裂流误差 `1e-14` 和 `ERR > ERR_TOL` 的误读纠正。
- **相稳定性提示 `Phase Stability Check`（`BLKSTAT=2`）**：四步核查法判断影响大小；塔顶去下游分相器正常分离时为什么不必硬消提示。
- **塔不收敛实测修复**：干涸塔 `T-EST`+`DP-COL`+`D:F`+`NEWTON` 修复；硬开三相几十组实测失败对照表，改两相 `V-L`+塔外 `Decanter` 收敛；清理 `L2-COMPS`/`L2-STAGES` 残留段；断开外循环诊断法；`Reinit()` 与温启动使用的准确边界；物料/能量守恒核算的正确口径（摩尔数可变、质量必须守恒、单级压缩机效率差不是漏热、**内置级间冷却的 `MCompr` 须把内冷 `QNET` 排热算入能量账**）。

### 2. 建模输入、反应化学计量与泵/换热器设计衔接
📄 **[references/02-model-inputs-and-equipment-selection.md](references/02-model-inputs-and-equipment-selection.md)**

- **组分与热力学**：自创组分缩写 ID 对照、CAS 解析全锚点防子串误匹配、`\Data\Components` 分组文件夹陷阱；非理想体系二元交互参数缺失时 Aspen 只给默认近似警告却照样收敛的隐蔽风险。
- **反应器与动力学**：加成不产水、脱氢摩尔膨胀 4 倍、酯加氢耗 `2H₂` 副产乙醇、RStoic 转化率分母；RPlug/RCSTR 活化能单位（`kJ/mol` vs `kJ/kmol`）、Arrhenius 温标（必须 K 不能 ℃）、速率基准（体积基 vs 催化剂质量基）三大坑。
- **压力与规格框**：出口压力 `PRES` 与压降 `DP` 填反导致负绝压；换热器热负荷/温度过约束与温度交叉。
- **泵选型四大物理陷阱**（重点）：
  1. **Aspen 流股压力默认不含重力位差**：塔底液柱静压不会自动加进泵入口流股压力，导致 `(p_流股 - p_v)/(ρg)` 算出接近 0 的假 NPSHa——必须补入液柱高度差和吸入管阻力（或确认已建位差管段模块，避免重复加）；蒸气压必须是入口温度下实时算的 `PBUB`，别拿旧温度缓存值。
  2. 两相进口（`vap_frac > 1e-4`）混合密度不能套离心泵公式；`None` 时按液相估需注明。
  3. `HEAD_CAL` 不含外管路 ΔZ 和 Σhf；`VFLOW` 是 `l/min`（×0.06 得 m³/h）；`CEFF` 是常数效率小数；型号须查厂家样本 H-Q 曲线。ENG 单位 `ft-lbf/lb`、`lbmol/cuft` 换算。
  4. 泵块 `IN_PRES` 是压升不是进口压，`RHO_LIQ` 是摩尔密度（`mol/cc` 要乘 1000），泵内密度与流股 `m/V` 差异说明。
- **换热器选型陷阱**（重点）：**简捷 `HeatX` 面积是用你输入的 `U` 反算的循环结果**（实测 4 台 `U` 全为 850 W/(m²·K) 且 `F=1.0` 的对照表）；手算设计 `K`（膜系数+污垢热阻）流程；多管程 `F_t`（≥0.75）导致手算面积比 Aspen 大的正常原因；`HeatX` 与 `Heater`（工艺侧 vs 公用工程侧、`Q/Δh` 算蒸汽量）区分与压降校核。
- **物性集导出实操**：为什么 `cp`/导热/粘度在默认数据树里全部 `None`（实测 121 流股命中 0）且不会报错提示；Property Set → Report Options → 重跑的完整三步（结果摘要表加列无效！）；**泵/管/换热通用五项物性代号与默认单位精确表（`PBUB`/`MUMX`/`CPMX`/`KMX`/`PL`，含属性号）**；**限定符相态必须显式配 `汽相`+`液相` 两列**（只勾一相另一相读空，含 V15 手动选两列操作细节）；`PBUB` V11 无 `TOTAL` 层的路径回退；`CPMX` 摩尔比热折质量比热单位链；粘度 `cP`/`poise` 换算与定性平均温度取物性。

### 3. 提取 Aspen 结果、单位换算与 COM/.bkp 自动化
📄 **[references/03-result-extraction-and-com-automation.md](references/03-result-extraction-and-com-automation.md)**

- **连接**：`.bkp` 用 `InitFromArchive2`（`.apwz` 报错 2041）vs `.apw/.apwz` 用 `Open`/`GetObject`；附着已开窗口用 `GetObject(path)` 或 ROT 枚举（`GetActiveObject` 报 `MK_E_UNAVAILABLE`）；权限/沙箱 ROT 隔离；`doc.FullName` 是 exe 路径；区分 `DispatchEx` 自有实例与附着实例（后者绝不 `Quit`）。
- **COM 遍历与性能**：**数据树入口是 `doc.Tree.FindNode(...)`，`Apwn.Document` 上没有 `FindNode`**（直接调抛 `AttributeError`）；`doc.Visible=False` 打开前赋值报 COM 2002；叶子节点读 `.Elements` 抛 COM 2010；单次 `FindNode` ~6 ms，含组成全读 ~40 s（巡检与全量导出分开、做缓存）；`UnitString` 方法/属性兼容；`AttributeValue(6)` 传整数与流股 `HasAttribute(6)`；吸收塔也返回 `RadFrac`；`.Name` 遍历时单个元素 `AttributeError` 防御。
- **字段真假**：`TEMP_OUT` 等开关位 vs `RES_*`；容器节点 `.Value=1` 且 `PL` 假带 `bar` 单位（`Elements.Count>0` 过滤代码）；`HMX_FLOW\MIXED` 焓流率直接求和；`B_TEMP` 在 RPlug 上是 `1`；`COND_DUTY` 负 / `REB_DUTY` 正；`IN_STRMID` 与 `FEED_STAGE` 键值颠倒；通用拓扑 `SOURCE`/`DESTINATION` 与 HeatX 四端口；排除 `HEAT`/`WORK` 热流股。
- **单位换算**：IT 卡 `4.1868` vs `4.184`（全厂偏低 0.067% 的根源）与常用功率单位换算表；`HX_UAVD` 单位 `cal/sec-sqcm-K` 乘 `41868` 的推导（`cm²` 不是 `m²`）、`sqm` vs `m2`；`cum` 是立方米而 `cuft` 是立方英尺；`ton/hr` 是美制短吨 907.18 kg；`K` 与 `C` 温标/温差区分。
- **无界面自动化**：`Run2()` 返回值两面坑（成功可能返回 `None`、只有明确 `False` 才是失败）；退出前 `SuppressDialogs=True` + `Saved=True`（只读属性要包 try）防隐藏保存弹窗挂死 `Quit()`；批量测试子进程隔离 + 300 s 硬超时 + 只杀本次新增无窗口标题 `AspenPlus` 进程；`.bkp` 用 `latin-1` 编码、保留 `<20>`/`<22>` 单位码、`T-EST` 段语法；**多线程 COM 的 STA 单 worker 线程与命名互斥锁线程所有权**；**GUI 自动化配物性集防中文输入法拦截、模态框轰炸与勿强杀交互中脚本卡死 Aspen**；正式交付三种格式关进程冷启动 `Reinit`+`Run2` 复现。
- **离线解析已运行 `.bkp` 结果段（不开 Aspen）**：
  - 入口硬闸区分 `.apw` 二进制工程文件、`FLAVOR "NO"` 未运行输入备份与已运行结果备份；
  - **结果数值 `<U>` 是量纲 `D` 内部的 1-based 单位变体序号**（`<3>` 可同时是 K/atm/kg·h⁻¹），结合 `UNITSET` 缺省回退与 COM 根下 `Unit Table` 节点 `(D, U)` 查官方单位字符串，`*` 溢出留空，标况体积 `MMscmh` 不猜基准；
  - `LSET`/`IDSET` 递归语法（嵌套括号、`&` 模板叉积重复、`#N` 计数模板）与按流股/设备位号聚合子记录；
  - 核心属性键速查（`RES_STR`/`STR_MAIN` 焓/`STRM_XY`/`RAD_PRO2` 塔板剖面/`MCMP_RES` 的 `WNET`/`QNET`/泵 `IN_PRES` 压升），`HTX_STRM` 补换热器冷热侧 `side` 让冷侧焓平衡不再假 `no_data`；
  - 运行状态码防 `RPTSTAT` 同名诱饵与 `STATUS` 星号组覆盖；快照容器类型（如 `utilities` dict）一致性与全链路 `check_db` 入库验收；`RUN-STATUS VERS` 含本机用户名和主机名的脱敏。

---

## 辅助脚本（`scripts/`）

两个脚本都只在真正连接 Aspen 时才加载 `pywin32`，纯函数核心支持在任意平台（含 Linux CI）直接运行 `--self-test`。

### 1. Aspen 收敛状态只读体检：`scripts/aspen_check.py`

快速判断一个模型到底是正常、仅有软告警、有硬错误，还是**根本没跑出结果（empty）**：

```powershell
# 离线逻辑自测（跨平台）
python scripts/aspen_check.py --self-test

# Windows 本机有 Aspen：无界面加载 .bkp，Reinit 并运行一次后检查，退出前自动清理自有实例
python scripts/aspen_check.py --file "D:\models\plant.bkp" --run --json result.json

# 只读已有结果、不重跑
python scripts/aspen_check.py --file "D:\models\plant.bkp"

# 附着到桌面已打开并运行过的模型（只读，绝不 Quit 用户窗口）
python scripts/aspen_check.py --attach "D:\models\plant.apw"
```

退出码：`0` = `ok` 或 `warning`（可用）；`2` = `error` 或 `empty`（不可用）；`1` = 脚本异常。

### 2. Aspen 物料闭合与泵/换热器健康审计：`scripts/aspen_flowsheet_audit.py`

直接从 Aspen 模型（或保存的 JSON 快照）检查：
- 全局边界进料 vs 出料质量闭合，以及各模块（自动排除 `HEAT`/`WORK` 流股、要求进出口连接齐全）的物料平衡；
- 泵：反向负压升/负功率提醒、两相进口提醒、汽化率缺失提醒、饱和蒸气压 `PBUB` 是否已导出、NPSHa 估算（支持传入 `--static-head-m` 液柱静压高度与 `--suction-loss-m` 吸入管阻力，专门解决 Aspen 流股压力不含位差导致 NPSHa 算成 0 的问题）；
- 换热器：简捷面积是否为 `Q/(U·LMTD·F)` 循环结果、`F_t < 0.75` 过低提醒、冷热端温度交叉提醒；附带流股物性时检查 `cp`/导热/粘度是否齐全。

```powershell
python scripts/aspen_flowsheet_audit.py --self-test

# 直接连 Aspen 模型审计（可加 --run 先 Reinit 并 Run2）
python scripts/aspen_flowsheet_audit.py --file "D:\models\plant.bkp" --run --dump extracted_data.json --out audit_report.json

# 已知泵前液柱静压 8 m、吸入管阻力 1.5 m 液柱时补算 NPSHa（仅对流股压力未含位差的情况）
python scripts/aspen_flowsheet_audit.py --file "D:\models\plant.bkp" --static-head-m 8.0 --suction-loss-m 1.5

# 离线读上次 dump 出的数据重算
python scripts/aspen_flowsheet_audit.py --json extracted_data.json
```

离线 JSON 数据格式就是脚本 `--dump` 保存的格式（`codes`、`blocks`、`streams`、`connections`，字段带明确工程单位后缀，见脚本源码 docstring）。

## 作为 Agent Skill 使用

仓库根目录的 `SKILL.md` 已按标准 Agent Skill 格式编写（frontmatter 名称为 `aspen-pitfalls`）。可将整个仓库放入技能目录，例如：

```bash
git clone https://github.com/DonkeyHeng/aspen-pitfalls.git ~/.agents/skills/aspen-pitfalls

# 或支持 skills CLI 的环境：
npx skills add DonkeyHeng/aspen-pitfalls
```

## 开源许可

MIT License，详见 [LICENSE](LICENSE)。本仓库为独立的技术经验总结，与 AspenTech 公司无隶属或商业关联。
