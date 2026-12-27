# aspen-pitfalls｜Aspen Plus 软件自动化与结果读取避坑手册

> **面向谁**：用代码（含 AI 辅助编程）开发 **Aspen Plus 相关软件、COM 读取器、批处理工具、离线文件解析器或 MCP/接口封装**的开发者。
> **解决什么**：帮你避开「怎么驱动 Aspen、怎么读写参数、怎么读数据树和物性、怎么离线解析 `.bkp`、怎么判运行结果、怎么管进程/线程」上的工程实现坑，全部经真实 COM 数据树与 `.bkp` 实测核对。
> **不包含什么**：**不讲设备选型计算**（如 NPSHa 选型公式、换热器面积与膜系数设计），也**不教工艺调参配方**（怎么设初值、回流比把塔调收敛）——本仓库专注软件与 Aspen 交互的正确性。

## Overview (English)

`aspen-pitfalls` is an **Agent Skill and developer-focused troubleshooting handbook** for engineers building **software and AI-assisted automation around Aspen Plus on Windows** (COM wrappers, headless batch runners, offline `.bkp` parsers, and tool/MCP servers):

- **Run-state interpretation & false-green guards**: correctly interpreting `CVSTAT` (non-zero including `2`, never `None`), `BLKSTAT` (`0/1/2`), `CSSTAT`/`PPSTAT=2`, unreliable `PER_ERROR`/`UOSSTAT`/`ITSTAT`; why `BLKSTAT==1` counting gives false "0 errors" on never-run or failed models; `Run2()` returning `None` on success versus explicit `False`; protecting previously valid results when `Reinit()` clears data and re-run fails; tear-stream residual misreads; rejecting never-run `FLAVOR "NO"` `.bkp` files.
- **Writing model inputs & reading component / stream-property nodes**: hyphen vs underscore parameter naming between `.bkp` and COM `Input`, `PRES` vs `DP` vs `P-OUT`, writing values in node `UnitString` with Input echo readback; reading real component IDs from stream `Output\X` or `ID_NCC` instead of `\Data\Components` folders and exact `DSET CASN CASN` anchors; enabling Property Sets (`STRM_UPP`) with `PBUB`/`MUMX`/`CPMX`/`KMX`, explicit `Vapor` + `Liquid` qualifier columns, V11 `LIQUID` vs newer `TOTAL` paths and molar/mass unit conversion chains; distinguishing `MATERIAL` vs `HEAT`/`WORK` streams and misleading field names (`IN_PRES`, `CEFF`, `RHO_LIQ`).
- **COM data tree, units, concurrency & offline `.bkp` result-section parsing**: `doc.Tree.FindNode` vs missing `doc.FindNode`, container `.Value == 1` traps, IT calorie (`4.1868 J`) and `cal/sec-sqcm-K` (`×41868`) unit traps, `GetObject` / ROT attach rules, `Quit()` hidden save dialogs, per-candidate subprocess isolation for RPC crashes, single STA worker thread + named mutex thread ownership, GUI automation input/modal traps; and field-verified **offline parsing of run `.bkp` result segments** (`LSET`/`IDSET` recursive `&` and `#N` grammar, `(D, U)` unit-variant lookup via COM `Unit Table` with `UNITSET` fallback, `STR_MAIN`/`RES_STR`/`STRM_XY`/`RAD_PRO2` property IDs, `HTX_STRM` hot/cold `side`, `MCMP_RES` `WNET`/`QNET`, run-status key groups, end-to-end persistence type contracts and personal-info sanitization).
- **Newly verified integration pitfalls (2026-12-27, Aspen Plus V15)**: ROT enumeration missing `.apt` monikers for unsaved template models (and why `.apt` paths fail source-model gates); `\Data\Utilities` reading traps (`UTILITY_TYPE` truncated to `REFRIGERATIO`, air reported as `GENERAL`, dummy `UTL_DUTY = 1 cal/sec`, missing source pressures except 3 items in `DESCRIPTION` with `psia`/`atm` units, and mirror-pair `125↔124 ℃` utility matching requiring type + temperature-change sign + tolerance); near-bubble non-zero `VFRAC` residuals inflating stream two-phase volume flow vs pump liquid `VFLOW`; and safe on-demand stream-property caching contracts (same model + same `RUNID` double gate, no all-`NULL` cache rows, no derived `cp` persisted as measured).
- **New field-map reference (`references/04-data-tree-layer-field-map.md`)**: layer-by-layer map of Aspen data-tree paths (`\Data\Streams`, `\Data\Blocks`, `\Data\Utilities`, `\Data\Components`, `\Data\Results Summary`, `Unit Table`) showing base directory, direct scalar leaves vs container/array nodes, descend whitelist order, and unit conversion chains; field tokens cross-checked against production reader constants.

All examples are anonymized. The handbook and `SKILL.md` are written in Chinese; helper scripts in `scripts/` include cross-platform `--self-test` suites (no Aspen or `pywin32` needed to run the tests).

---

## 中文内容导航：按软件开发场景找答案

### 1. 运行状态判读、假绿勾与自动化运行边界
📄 **[references/01-aspen-convergence-and-phase-stability.md](references/01-aspen-convergence-and-phase-stability.md)**

- **自动化安全边界**：不为凑绿勾后台偷改工艺参数；`Input` 写入前回读校验；`Reinit()` 清空结果后重跑失败不覆盖已验证可用快照。
- **状态码判据表**：`CVSTAT`（非 0 含 `2`）、`BLKSTAT`（`0/1/2`）、`CSSTAT`/`PPSTAT=2` 常态、`UOSSTAT`/`PER_ERROR`/`ITSTAT` 为什么不参与硬判；Run-Status 下无 `ERRTXT` 节点、`ControlPanel` attach 报错；相稳定性提示归入软告警由人判断。
- **假绿勾与 `Run2()` 两面坑**：全 `None` 状态被 `==1` 统计成 0 报错；41.0 上成功 `Run2()` 返回 `None`；可直接抄的四步 `severity` 判级 Python 函数（`ok`/`warning`/`error`/`empty`）；撕裂流误差两个判读误区。
- **离线文件判级**：`FLAVOR "NO"` 未运行硬闸、`OLDSTAT` 完整非空组与 `RPTSTAT` 诱饵原则、在线与离线同判级规则。

### 2. 参数写入接口、物性节点开启与组分/流股读取
📄 **[references/02-model-inputs-and-equipment-selection.md](references/02-model-inputs-and-equipment-selection.md)**

- **COM 写参数**：连字符 vs 下划线命名、`PRES`/`DP`/`P-OUT` 区分、按节点 `UnitString` 换算写入值并回读 echo；参数冲突时 `Run2()` 返回 `False` 不抛异常；`.bkp` 改块类型三处同步（一般优先 COM）。
- **读组分与 CAS**：`\Data\Components` 是分类文件夹陷阱；从流股 `X` 子节点或 `ID_NCC` 取真实组分 ID；缩写组分 ID 展示映射；CAS 全锚点 `DSET CASN CASN` 与 `ID_NCC` 顺序对齐。
- **物性集（`STRM_UPP`）完整读取约定**：为什么默认全是 `None` 且不报错；`PBUB`/`MUMX`/`CPMX`/`KMX` 代号、默认单位与属性号对照表；**显式 `汽相`+`液相` 两列限定符**（含手动配两列操作细节）；「结果汇总表加列」不写数据树；`PBUB` 的 `TOTAL`/`LIQUID` 版本路径回退；比热摩尔基折质量基、粘度 `cP`、热导 `kcal-m/hr-sqm-K`→`W/(m·K)`（`×1.163`）单位链；离线 `STRM_UPP` 位置向量说明。
- **流股类型与模块字段**：`AttributeValue(6)` 区分 `MATERIAL`/`HEAT`/`WORK` 及能流股在软件各层的处理规则；`IN_PRES`（压升非进口压）、`VFLOW`（`l/min`）、`CEFF`（无量纲小数）、`RHO_LIQ`（摩尔密度）、`B_TEMP` 容器值 `1` 等命名陷阱。

### 3. COM 数据树、单位换算、并发与 `.bkp` 离线结果解析
📄 **[references/03-result-extraction-and-com-automation.md](references/03-result-extraction-and-com-automation.md)**

- **连接与树遍历**：`.bkp` `InitFromArchive2` vs `.apw/.apwz` `Open`；`GetObject`/ROT 附着与权限隔离；**`doc.Tree.FindNode` 而非 `doc.FindNode`**；`doc.Visible` 打开前设报 2002；叶子 `.Elements` 抛 2010、单次 `FindNode` ~6 ms 性能与缓存策略。
- **真假字段与容器值**：`TEMP_OUT` 开关位 vs `RES_*`；容器 `.Value=1` 与 `PL` 假带 `bar` 单位（附 `read_scalar` 代码）；`HMX`/`HMX_MASS`/`HMX_FLOW` 叶子层级；`IN_STRMID`/`FEED_STAGE` 键值颠倒；`SOURCE`/`DESTINATION` 与 HeatX 四端口。
- **单位换算**：IT 卡 `4.1868` 与功率换算表；`cal/sec-sqcm-K` 乘 `41868`；`ton/hr` 美制短吨、`cum` vs `cuft`；输入 `U` 设定字段与输出面积字段的语义区分。
- **COM 并发、无界面退出与 GUI 辅助自动化**：STA 单 worker 线程与命名互斥锁线程所有权；纯读与写库接口隔离；隐藏保存弹窗挂死 `Quit()`；子进程隔离 + 300 s 超时 + 精确 PID 清理（应对 RPC 崩溃 `-2147023170`）；`.bkp` `latin-1` 编码与参数格式语法；桌面自动化剪贴板绕输入法、模态框检测与**切勿强杀交互中脚本导致 Aspen 永久卡死**。
- **离线解析已运行 `.bkp` 结果段（重点新章）**：
  - 入口硬闸（`.apw` OLE2、`FLAVOR "NO"` 输入备份、错误消息去绝对路径）；
  - **`<U>` 是量纲 `D` 内部的单位变体序号**（非全局单位码），结合 `UNITSET` 缺省与 COM `Unit Table` 节点 `(D, U)` 官方单位表离线换算；标签别名、`MMscmh` 不猜系数、`*` 溢出留 `None`；
  - 按流股/设备位号聚合子记录（防 726 伪流股）；`LSET`/`IDSET` 递归展开（嵌套括号、`&` 模板重复、`#N` 计数模板、引号空格保护分词与严格长度对齐）；
  - 属性键速查表（`STR_MAIN` 焓、`STRM_XY` 分片、`RAD_PRO2` 塔剖面、`MCMP_RES` 的 `WNET`/`QNET`、泵 `IN_PRES`、`BLKIN`/`BLKOUT` 杂质过滤）；`HTX_STRM` 补冷热侧 `side`；离线状态码提取（`OLDSTAT` 非空整组、`RPTSTAT` 诱饵）；
  - 端到端持久化容器类型契约验证（防源头 dict 下游按 list 校验）、`RUN-STATUS VERS` 用户名/主机名与 `source_json.origin` 双重脱敏，以及 MCP/stdio 暴露给 AI 的纯净度、测试交互与副作用审批要点。
- **`.apt` moniker、公用工程节点与相态/缓存契约（2026-12-27 新增）**：
  - `.apt` moniker 后缀漏枚举误报「没开模型」，以及 `.apt` 模板路径为何匹配不上已存工况（`references/03` §1.5）；
  - 公用工程源表 `UTILITY_TYPE` 截断 `REFRIGERATIO`、空气归 `GENERAL`、`UTL_DUTY` 假值 `1`、源表压力仅 3 项在 `DESCRIPTION` 标出（`psia`/`atm` 单位）且其余缺省不补 0、镜像温度对须校验类型码+温变方向（`references/03` §4.5）；
  - 泡点附近 `VFRAC` 非零残差导致流股两相体积流量比泵 `VFLOW` 大 2.3 倍的字段口径区分；按需补读流股物性的同模型+同 `RUNID` 双门禁、拒写全 `NULL` 缓存行、派生 `cp` 不入实测缓存与旧快照读数不自动刷新原则（`references/03` §8）。
- **读数交叉自洽校验清单（`references/03` §9）**：读数后防「读错节点但数字像真的」：泵 `IN_PRES` 压升折水头对 `HEAD_CAL`、流股 `m/V` 密度与 `RHO_LIQ` 摩尔密度量级、三种焓字段互核、换热器 `HMX_FLOW` ΔH 对 `QCALC`（实测误差 0.00%）、压缩机约 5% 效率口径差属正常勿乱改、泵 `VFLOW` 对流股总体积流量偏离定位两相体积。

### 4. 数据树分层字段速查表（哪一层读到什么数据）
📄 **[references/04-data-tree-layer-field-map.md](references/04-data-tree-layer-field-map.md)**

- **五大根目录与工具节点总览**：`\Data\Streams`、`\Data\Blocks`、`\Data\Utilities`、`\Data\Components`、`\Data\Results Summary` 及根级 `Unit Table` 各放什么、读取粒度与不可整树深挖的原因；
- **流股层字段全表**：`Output` 下 6 个 `RES_*` 直接标量与 `SOURCE`/`DESTINATION`、三个焓字段 `MIXED` 下钻、`X/Y/MASSFLOW3` 组分目录、`STRM_UPP` 下 `PBUB`/`MUMX`/`CPMX`/`KMX` 候选路径与层深（相态在 `MIXED` 后）、下钻白名单与空分支回退规则、`MW` 分子量回退路径；
- **设备层与分类型字段**：通用热负荷/功率/面积候选字段、连接关系四级来源与 `Name`/`Value` 颠倒对照、HeatX 专有 `HX_*`、泵块 `IN_PRES`（压升）/`RHO_LIQ`（摩尔密度）与进口流股拼接口径、塔逐板五字段数组按子键对齐读法；
- **公用工程、运行状态与组分 CAS 层**：`Utilities` 的 `Output` 六项与 `UTILITY_TYPE` 三候选、Run-Status 状态码与脱敏字段、撕裂流四平行数组、`\Data\Components` 6 个候选父路径；文末附可直接复用并验证过的最小下钻读取代码骨架。字段名已脚本核对源码常量无遗漏。
- **端口噪声过滤与版本自适应（§3.2 补充、§9）**：端口流股名集合匹配滤除 `CALC_NSHELLS=NO` 噪声、`SOURCE/DESTINATION` 判边界流股；V11/V12.1/V15 实测布局差异对照与「不写死版本号」的四层自适应读取链（有序候选 → 白名单下钻 → 有界关键字扫描 → 诚实降级）。

---

## 辅助脚本（`scripts/`）

三个脚本只在真正连接 Aspen 时才惰性加载 `pywin32`，纯函数核心支持在任意平台（含 Linux CI）直接运行 `--self-test`。

### 1. Aspen 收敛状态只读体检：`scripts/aspen_check.py`

快速判断一个模型是正常（`ok`）、仅有软告警（`warning`）、有硬错误（`error`），还是**根本没跑出结果（`empty`）**：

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

### 2. 运行与数据读取完整性检查：`scripts/aspen_flowsheet_audit.py`

面向写数据管线的开发者（**不做选型或工艺设计计算**），在收敛判级基础上检查快照能否安全交给下游：
- **字段完整性与类型**：`MATERIAL` 流股核心标量（温度/压力/质量流量）是否缺失或为 `None`（不补 0）；数值字段混入字符串、`True`/`False` 布尔值或非有限数时报警（`HEAT`/`WORK` 能流股不参与物料标量判缺）；压力 `<= 0`、汽化率超出 `[0,1]` 时提示检查单位或字段读错；`BLKSTAT` 不是 0/1/2 整数时提示容器误读。空模型只报总状态不刷屏。
- **拓扑引用完整性**：连接引用了快照里不存在的流股（如 `.bkp` 解析混入端口号/UUID 杂质导致的悬空流股边）报 error；连接指向未知模块名报 warning；非法 `direction`、重复 `(block, stream, direction)` 边提示；`HeatX` 连接没有 `hot`/`cold` 侧标签时提醒从 `COLDIN/HOTIN` 或 `HTX_STRM` 补齐。

```powershell
python scripts/aspen_flowsheet_audit.py --self-test

# 直接连 Aspen 模型提取并检查（可加 --run 先 Reinit 并 Run2，只作用于自有实例）
python scripts/aspen_flowsheet_audit.py --file "D:\models\plant.bkp" --run --dump extracted_data.json --out integrity_report.json

# 离线读上次 dump 出的快照 JSON 复查
python scripts/aspen_flowsheet_audit.py --json extracted_data.json
```

离线 JSON 格式即脚本 `--dump` 保存的快照结构（`codes`、`run2_return`、`blocks`、`streams`、`connections`；流股标量键为 `temp_c`/`pres_bar`/`mass_flow_kgh`/`mole_flow_kmolh`/`vap_frac`/`volume_flow_m3h`/`stream_type` 等带明确单位后缀的键，详见脚本 docstring）。退出码：`0` = 无 error 级问题；`2` = 存在 error 级问题（如模型未跑出结果或悬空流股引用）；`1` = 脚本异常。

### 3. 只读数据树与物性落点探针：`scripts/aspen_node_probe.py`

遇到字段返回 `None`、容器标志值 `1`、单位对不上，或 V11/V12.1/V15 布局拿不准时，用它只读探测字段在数据树里的真实落点与层深（**绝不自动 Reinit / Run，附着模式绝不 Quit 用户实例**）：

- `--stream <位号>`（可重复）：探测流股 `Output` 基础标量、焓 `HMX*` 下钻落点，以及 `PBUB`/`MUMX`/`CPMX`/`KMX` 命中的精确叶子路径、`relative_to_output` 相对路径、层数、`UnitString` 和值；未命中的物性单独列入 `missing_properties` 并给出物性集检查提示。
- `--block <位号>`（可重复）：读取模块类型 `AttributeValue(6)` 与常见 `Output`/`Input` 字段实际存在的路径、单位与值。
- `--inspect <路径> [--depth 1]`：列出某路径下子节点名称/单位/值，硬限制深度 ≤3、访问节点预算，防误扫整树；`--find <关键字> --under <限定根路径>`：只在指定子树下搜节点名（两者必须一起用）。
- `--json <路径>` 保存完整 JSON（模型路径自动脱敏为文件名）；`--no-values` 省略所有数值只输出路径/结构/单位，可安全发给他人排查路径；`--model <关键字>` 在同时打开多个模型时指定附着对象（支持 `.apt` moniker）。

```text
python scripts/aspen_node_probe.py --self-test

# 附着已打开的 Aspen（多个模型开着时用 --model 关键字指定）
python scripts/aspen_node_probe.py --attach --model plant --stream S1 --block P101

# 查某物性在哪一层、单位是什么，并导出不含数值的可分享排查文件
python scripts/aspen_node_probe.py --attach --stream S1 --json probe.json --no-values
```

退出码：`0` = 探测正常执行；`1` = 连接/脚本异常；`2` = 参数用法错误（argparse 标准用法错误码）。详细路径原理配合 [`references/04`](references/04-data-tree-layer-field-map.md) 查阅。

---

## 作为 Agent Skill 使用

仓库根目录的 `SKILL.md` 已按标准 Agent Skill 格式编写（frontmatter 名称为 `aspen-pitfalls`）。可将整个仓库放入技能目录，例如：

```bash
git clone https://github.com/DonkeyHeng/aspen-pitfalls.git ~/.agents/skills/aspen-pitfalls

# 或支持 skills CLI 的环境：
npx skills add DonkeyHeng/aspen-pitfalls
```

## 开源许可

MIT License，详见 [LICENSE](LICENSE)。本仓库为独立的技术经验总结，与 AspenTech 公司无隶属或商业关联。
