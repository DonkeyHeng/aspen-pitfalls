# 04. Aspen Plus 数据树分层字段速查表（哪一层读到什么数据）

> **用途**：给开发读取器的人查「某个物理量挂在数据树的哪一级目录、相对路径是什么、是直接读叶子还是要往下钻一层、数组子键叫什么名字」。
> **核对依据**：以下路径常量与下钻逻辑均来自经真机脱敏夹具回归的读取器实现，于 **Aspen Plus V15（版本号 41.0）** 实测核对，并保留 V11 / V12.1 的已知布局分支（核对日期 2026-12-27）。单位一律先读节点 `UnitString` 再换算，表中单位仅为该版本常见默认单位示例。
> **范围边界**：本表只解决「去哪读、读到什么」的数据提取问题，不讲选型计算公式与工艺配方。运行状态判级算法见 `references/01`，物性集在 GUI 里的开启步骤与限定符配置见 `references/02` §3，容器值与单位陷阱详解见 `references/03`。

## 0. 三条总原则（先看这三条再查表）

1. **顶层根目录只能枚举一层名字，绝不对 `\Data\Streams` 或 `\Data\Blocks` 整棵子树无限递归**：
   - 每次 `FindNode` 都是跨进程 COM 调用（单次约 6 ms），对几百条流股递归枚举所有子节点会产生数万次 RPC，轻则读数耗时几分钟，重则进程被系统杀掉。
   - 正确节奏：先 `child_names(root)` 枚举一层拿到所有流股/设备位号列表，然后对每条位号**按本文表格里写明的确定路径定点取叶子**。
2. **记清相对路径的基准目录（base）**：
   - 流股物性/结果相对路径表中的 `STRM_UPP\...` 接在 **`\Data\Streams\<流股>\Output`** 后面（不是接在流股根目录下）；
   - 设备输出相对字段接在 **`\Data\Blocks\<设备>\Output`** 后面，标注 `Input\...` 的才在设备 `Input` 下；
   - `child_names(node)`（即 `node.Elements` 遍历）只用来**拿子键名列表**；判断是不是叶子要看有没有子节点，不能只看 `.Value` 非空（目录节点 `.Value` 常为标志 `1` 且自带单位）。
3. **下钻白名单与分支回退（`STRM_UPP` 物性通用规则）**：
   - 目录白名单顺序：`total` → `mixed` → `liquid` → `liq` → `vapor` → `vap` → `gas`（比较时子节点名 `.lower()`，拼接路径用真实子节点名），最大下钻深度 **5 层**；
   - **必须「逐个分支尝试、钻到非 `None` 值才返回」**：气相流股的 `CPMX\MIXED` 下可能同时挂着 `VAPOR` 和 `LIQUID` 两个目录，但 `LIQUID` 分支是空的（返回 `None`）。如果代码看见 `LIQUID` 目录名就直接返回其空值、不再尝试 `VAPOR`，气相流股的比热/粘度/导热会全空；
   - 子节点名不在上述白名单里（如 `PL\MIXED\LIQUID\<组分名>` 下的组分节点）直接停止、返回 `None`——这条规则同时挡住了 `PL` 目录下的组分叶子被误当混合物总压。

---

## 1. 数据树根（`\Data`）一级目录速查

| 一级路径 | 下面放什么 | 正确读取粒度 | 不要踩的坑 |
| --- | --- | --- | --- |
| `\Data\Streams` | 全部流股节点（物料、能流股、虚拟流股等，子节点名即流股位号） | 枚举一层子节点名 → 逐个进 `\Data\Streams\<S>\Output` 定点读字段 | 根目录下直接翻深层节点 |
| `\Data\Blocks` | 全部模块节点（子节点名即设备位号） | 枚举一层或遍历 `root.Elements` → 用 `AttributeValue(6)` 取模块类型 → 按设备类型读对应 `Output`/`Input` 字段 | `IN_STRMID` 只在部分模块存在（见 §3.2） |
| `\Data\Utilities` | 模型引用的公用工程（含模板源公用工程 `U-1`…`U-22` 或自定义位号如 `MS`） | 枚举一层名字 → 读 `\Data\Utilities\<U>\Output` 标量与类型码 | `UTL_DUTY` 是假值 `1 cal/sec`；公用工程无 `STRM_UPP` |
| `\Data\Components` | 组分定义（第一层是分类分组，不是组分） | 按候选父路径试（见 §6），不拿第一层子节点当组分 | 把 `Assay`/`Comp-Lists` 等分组数成组分（曾误数出 14 个假组分） |
| `\Data\Results Summary` | 全局运行状态、收敛汇总（`Run-Status`、`Conv-Sum` 等） | 按固定子路径读取标量与平行数组（见 §5） | Run-Status 下没有 `ERRTXT` 节点 |

---

## 2. 流股层：`\Data\Streams\<S>` 与 `\Data\Streams\<S>\Output`

### 2.1 类型与 `Output` 下直接标量（不需要下钻，直接读 `.Value` 并换算 `UnitString`）

以下路径相对 **`base = \Data\Streams\<S>\Output`**（除注明根节点外）：

| 完整路径模式 | 含义 / 存入字段语义 | 常见默认单位 | 注意事项 |
| --- | --- | --- | --- |
| `\Data\Streams\<S>` 的 `AttributeValue(6)`（先判 `HasAttribute(6)`） | 流股类型字符串：`MATERIAL` / `HEAT` / `WORK` | 无（字符串） | 建议 `.upper()` 归一；`HEAT`/`WORK` 能流股没有物料物性与组成，应单独处理 |
| `base\RES_TEMP` | 流股温度（`temperature_c`） | `C` | `TEMP_OUT` 是开关位不是真值 |
| `base\RES_PRES` | 流股压力（`pressure_bar`，绝压） | `bar` / `kPa` / `psia` | 按 `UnitString` 转 bar |
| `base\RES_MASSFLOW` | 质量流量（`mass_flow_kgh`） | `kg/hr` / `kg/sec` / `lb/hr` | `kg/sec` 乘 3.6；美制 `ton/hr` 是短吨 907.18474 kg |
| `base\RES_MOLEFLOW` | 摩尔流量（`mole_flow_kmolh`） | `kmol/hr` | 注意 kmol 与 mol 差 1000 |
| `base\RES_VFRAC` | 汽化率（`vap_frac`，摩尔气相分率） | 无量纲 | 泡点处可能残留微小非零残差，见 `03` §8.1 |
| `base\RES_VOLFLOW` | 总体积流量（`vol_flow_m3h`） | `cum/hr`（m³/h）/ `l/min` / `l/hr` | 两相时是**两相总体积流量**，不等于泵块液体 `VFLOW` |
| `base\SOURCE` | 上游来源模块位号（字符串） | 无 | **最通用的连接来源**，值是设备位号字符串 |
| `base\DESTINATION` | 下游去向模块位号（字符串） | 无 | 同上；流股未连接时为空字符串 |

### 2.2 流股焓：目录节点，必须向下解析到 `MIXED` 叶子

同样相对 `base = \Data\Streams\<S>\Output`。直接读下面三个目录名拿到的常是标志值 `1`；子节点情况分三种：无子节点→直接读该节点；有子节点且为 `MIXED`→读 `<字段>\MIXED`；只有一个子节点→读该唯一子节点；若同时有多个非 `MIXED` 的分相子目录（`LIQ`/`VAP`）→**不猜，返回 `None`**。

| 目录节点 | 推荐目标叶子路径 | 含义 | 常见单位与说明 |
| --- | --- | --- | --- |
| `base\HMX_MASS` | `base\HMX_MASS\MIXED` | 质量比焓（`enthalpy_kjkg`） | `J/kg` / `kJ/kg` / `kcal/kg`；读不到它时用 `m·h` 反算能量流 |
| `base\HMX` | `base\HMX\MIXED` | 摩尔比焓（`enthalpy_kjkmol`） | `J/kmol`（注意是 kmol 还是 mol，看 `UnitString`） |
| `base\HMX_FLOW` | `base\HMX_FLOW\MIXED` | 能量流率（`enthalpy_flow_kw`） | `Watt` / `cal/sec`；已是流率，**不要再乘流量**；缺它时用 `质量焓(kJ/kg) × 质量流量(kg/h) ÷ 3600` 兜底 |

### 2.3 流股组成（组分摩尔分数与组分质量流量）

相对 `base = \Data\Streams\<S>\Output`，三个都是**按组分 ID 展开的子节点目录**：

| 路径模式 | 子键（`child_names` 枚举） | 叶子读数 | 说明 |
| --- | --- | --- | --- |
| `base\X\<组分ID>` | 组分 ID 列表（优先用它枚举组分顺序，没有 `X` 时用 `Y`） | 液相摩尔分数 `x` | 子节点名就是模型里的真实组分 ID |
| `base\Y\<组分ID>` | 同上组分 ID | 气相摩尔分数 `y` | 单相液流股的 `Y` 各值常为 `0` |
| `base\MASSFLOW3\<组分ID>` | 组分 ID | 该组分质量流量（`kg/hr` 等，读 `UnitString`） | **名字叫 `MASSFLOW3` 但它是目录**，每个子节点才是一个组分的质量流量 |

> **避坑**：`Output\MASSFRAC` 或 `MOLEFRAC` 下只有一个 `MIXED` 子目录、值恒为 `1`——它们不是组分组成，别拿它们的子节点当组分列表。

### 2.4 流股物性 `STRM_UPP`（泡点压力 `PBUB`、粘度、比热、导热）

**全部挂在 `base = \Data\Streams\<S>\Output\STRM_UPP\` 容器下**（`STRM_UPP` 是 Aspen 存放物性集结果的固定容器名，前提是在「报告选项 → 流股 → 物性组」里挂上了物性集并重跑）。下表路径均为相对 `base\Output` 的候选路径（按命中优先级排列，匹配到非 `None` 叶子后按 `UnitString` 换算；物性组未挂时这些节点整个不存在，`FindNode` 返回 `None` 不报错）：

| 物性 | 推荐首选相对路径（相对 `\Output`） | 层深 / 下钻方式 | 常见原始单位与换算链 |
| --- | --- | --- | --- |
| **泡点压力 `PBUB`**（常用作 `p_v`） | `STRM_UPP\PBUB\MIXED\TOTAL` → `PBUB\MIXED\TOTAL` → `STRM_UPP\PBUB\MIXED\LIQUID`（V11 布局）→ `STRM_UPP\PBUB`（后由白名单下钻） | 典型 4 层（`\Output` 后数）：`PBUB(1)\MIXED(2)\TOTAL(3)`；候选路径本身也交给白名单下钻函数处理 | 通常 `bar`；换算 bar 后做有效性检查（`p_v ≤ 0` 视为无效返回 `None`） |
| **混合物粘度 `MUMX`**（首选名） | `STRM_UPP\MUMX\MIXED\TOTAL` → `STRM_UPP\MUMX\MIXED\VAPOR` / `LIQUID`（候选顺序接白名单自动下钻） | `MUMX\MIXED\{VAPOR\|LIQUID}`——**相态在 `MIXED` 后面** | 常见 `cP`；换算 `cP`：`cP`/`mPa-s`×1，`Pa-s`×1000，`P`/`poise`×100，`lb/ft-hr`×0.4133789，`lb/ft-s`×1488.16394 |
| **混合物定压比热 `CPMX`**（`CP`/`CPMASS` 候选在后） | `STRM_UPP\CPMX\MIXED\VAPOR` / `LIQUID` / `TOTAL` → `STRM_UPP\CPMX\MIXED` → `STRM_UPP\CPMX`（另备 `CP`/`CPMASS` 同名层级） | 同 `MUMX`；候选全试完后可扫 `STRM_UPP` 直接子项名（含 `CP`、`HEATCAP`、`CPMASS` 关键字）兜底 | `CPMX` 常为摩尔基 `cal/mol-K`：先按 `UnitString` 转成摩尔热容 `J/(mol·K)`，再乘 `1000 ÷ MW` 得质量基 `J/(kg·K)`（`MW` 见下） |
| **混合物热导 `KMX`**（首选名） | `STRM_UPP\KMX\MIXED\VAPOR` / `LIQUID` / `TOTAL` → `STRM_UPP\KMX\MIXED` → `STRM_UPP\KMX`（另备 `KTH`/`KVMX`/`LAMBDA` 候选） | 同 `CPMX`；子项扫描兜底关键字 `THK`、`KMX`、`KTH`、`KVMX`、`LAMBDA`、`COND` | `kcal-m/hr-sqm-K`（即 `kcal/(m·h·K)`）→ `W/(m·K)` 乘 **`1.163`**；**`THK` 只是物性方法名，默认模型没有 `THK` 节点**，放候选末尾 |
| **液相压力 `PL`（不推荐当 `p_v`）** | 仅作最后兜底：`STRM_UPP\PL\MIXED\TOTAL` | 目录 `.Value` 恒为 `1` 且带 `bar` 单位；真正的值在 `PL\MIXED\LIQUID\<组分>` 分压下 | 白名单下钻遇到组分名会停止返回 `None`，因此通常读不到 `PL` 总压——**优先用 `PBUB`** |

补充两点：
- **流股平均分子量 `MW`**（换算摩尔比热必需）：在 `base = \Data\Streams\<S>\Output` 下按顺序试 **`MW` → `MWMX` → `MW_GAS` → `MW_LIQ`**，取第一个数值 `> 0` 的标量（单位 `g/mol`，数值上等于 kg/kmol）。若摩尔热容折质量基换算失败，字段留 `None` 并记入单位缺口（`unit_gaps`），不要用固定分子量猜。
- **物性随温度压力变**：缓存流股物性时建议同时存取数时的温度/压力或 `RUNID`；流股状态变了或模型重跑了，旧物性缓存不能盲目复用。

---

## 3. 设备层：`\Data\Blocks\<B>`

### 3.1 设备类型、通用 `Output` 标量与 `Input` 字段

设备节点本身：用 `node.AttributeValue(6)` 取模块类型字符串（如 `'Pump'`、`'HeatX'`、`'Heater'`、`'RadFrac'`、`'Column'` 等；比较前建议 `.strip().lower()` 或按原字符串匹配类型集合）。下面相对路径的 `base` 均为 **`base = \Data\Blocks\<B>\Output`**：

| 完整路径 / 相对路径 | 适用设备 | 读到什么 | 单位与取值规则 |
| --- | --- | --- | --- |
| `base\QCALC` → `base\QNET` → `base\HX_DUTY` | 通用热负荷类设备 | 模块热负荷 `duty_kw` | 按候选顺序取**第一个有值且为标量**的节点（若节点下有子键数组则跳过不当标量）；默认常见 `cal/sec` → kW 乘 `0.0041868` |
| `base\BRAKE_POWER` → `base\ELEC_POWER` | 泵、压缩机等 | 轴功率 / 电功率 `power_kw` | 优先 `BRAKE_POWER`（轴功率 kW）；回退到 `ELEC_POWER`（电功率）时记下来源 `power_source`，折轴功率乘电机效率（如 0.95），后续选电机不再重复除效率 |
| `base\HX_AREAC` → `base\HX_AREAC2` → `base\HX_AREAP` | 换热器 | 换热面积 `area_m2` | 常见 `sqm`（m²）；实测第一项常为空、后两项常有值 |
| `base\COND_DUTY` / `base\REB_DUTY` | 塔（RadFrac 等） | 冷凝器 / 再沸器负荷 | 常见 `cal/sec`；**冷凝负荷常为负值、再沸为正**，原样保留符号 |
| `base\BLKSTAT` | 全部模块 | 模块运行状态码 | `0`=正常、`1`=错误、`2`=告警 |
| `base\BLKMSG` | 全部模块 | 模块报错/告警原文（字符串） | 这是读错误原因最可靠的位置（Run-Status 下没有 `ERRTXT`） |
| `\Data\Blocks\<B>\Input\UTILITY_ID` | `Heater` / `HeaterX` | 引用的公用工程位号字符串（如 `MS`） | 拿它去 `\Data\Utilities\<UTILITY_ID>\Output` 读温度焓；空字符串归一成 `None` |
| `\Data\Blocks\<B>\Input\NSTAGE` | 塔类 | 理论级数 `nstage` | 数值整数 |
| `base\B_TEMP`（无子节点）或 `base\B_TEMP\<第1级>` / `<最后级>` | 塔与其它模块 | 顶温 / 底温（或模块温度） | **塔上 `B_TEMP` 是数组目录**（子键 `"1"`…`"n"`，顶温取子键列表首个、底温取末个）；部分非塔模块 `B_TEMP` 是标量叶子；注意部分模块上 `B_TEMP` 恒为标志 `1`，配合子节点判断 |

### 3.2 连接关系（设备 ↔ 流股）去哪一层读最靠谱

| 优先级 / 来源 | 读取路径 | 子节点或值的结构 | 适用范围与坑 |
| --- | --- | --- | --- |
| **1. 主来源（最通用）** | `\Data\Streams\<S>\Output\SOURCE` 和 `DESTINATION` | 标量字符串（模块位号） | 所有设备通用；`SOURCE` 非空则生成一条 `(上游块, 出, S)`，`DESTINATION` 非空生成 `(下游块, 进, S)` |
| **2. 互校补充** | `\Data\Blocks\<B>\Output\IN_STRMID` / `OUT_STRMID` | 子节点映射：**Name=端口号，Value=流股名** | 实测大量非塔设备**没有这两个字段**（67 台设备里仅 8 台塔有），只能作补充 |
| **3. 换热器分侧** | `\Data\Blocks\<B>\Output\COLDIN` / `COLDOUT` / `HOTIN` / `HOTOUT`（回退 `Input\FCOLD` / `FHOT`） | 标量字符串（流股位号） | 给换热器连接标上 `side = cold / hot` 冷热侧归属；不标 `side` 冷热侧会在下游混用 |
| **4. 塔进料板号** | `\Data\Blocks\<B>\Input\FEED_STAGE` | 子节点映射：**Name=流股名，Value=板号** | 注意与 `IN_STRMID` 的 Name/Value 含义**正好相反**！把板号 `int(float(Value))` 挂到对应进料流股上 |

**连接子表的「端口噪声过滤」与去重（实测规则）**：
- **通用端口判据**：当某个节点（如 `FCOLD` 或数组子项）可能是流股名时，不要直接信任字符串内容，而是判 **「值或子节点 Name 是否命中当前模型已知的真实流股名集合」（大小写不敏感匹配）**。这样 `FCOLD` 里的 `'0104'` 会被认成流股，而同名 Input/Output 树里常见的 `CALC_NSHELLS = 'NO'`、`REPORT = 'REPORT'` 这类文本噪声会被自动滤掉。
- **多来源合并键**：同一连接会被上述 1~4 条来源重复看到，入库/汇总前按 `(设备位号, direction in/out, 流股位号)` 三元组去重合并，并把首次非空的 `side`/`stage` 补上，记录来源标签（`stream` / `strmid` / `hx` / `feed_stage`）。
- **边界流股判定（无需外部拓扑表）**：在物料流股 `Output` 下，**`SOURCE` 为空字符串的流股是进界/进料边界流股，`DESTINATION` 为空字符串的流股是出界/产品边界流股**（实测覆盖率 `SOURCE`/`DESTINATION` 在约百流股规模模型上分别为 94/98、89/98，少数能流股/特殊流股为空属正常，配合流股类型 `AttributeValue(6)` 过滤）。

### 3.3 按设备类型的专用 `Output` 字段表

#### （1）换热器 `HeatX` / `MHeatX`（除上表通用项外）

| 路径（`base\...`） | 字段含义 | 常见原始单位与换算 |
| --- | --- | --- |
| `base\HX_UA` | UA 热导乘积 | `cal/sec-K` → `W/K`（×4.1868） |
| `base\HX_DTLM` | Aspen 算的对数平均温差 | ℃（是否含 F 修正未验证，F 另读下一行） |
| `base\HX_FMTD` | 温差修正系数 F | 无量纲小数（Shortcut 单壳程常为 1.0） |
| `base\HX_UAVD` | 设计/输入传热系数 U（显示名像校核 U，Shortcut 模式实测常是设定假设值如 850） | `cal/sec-cm²-K`（即 `cal/sec-sqcm-K`）→ `W/(m²·K)` 乘 **`41868`** |

#### （2）泵 `Pump`（块字段 + 进口流股派生字段怎么拼）

泵块 `\Data\Blocks\<P>\Output` 下的标量（直接读叶子，`UnitString` 换算）：

| 路径 | 读到什么 | 关键坑（实测确认） |
| --- | --- | --- |
| `base\HEAD_CAL` | 压升扬程（`head_m`） | 单位 `meter`（m），按 `length` 换算；仅是压升 `Δp/(ρg)`，不含外部管损与位差 |
| `base\VFLOW` | 泵体积流量（`flow_m3h`） | 单位 `cum/hr`（m³/h）或 `l/min`（×0.06），按 `UnitString` 换算 |
| `base\IN_PRES` | **压升 Δp（`dp_bar`）** | **名字叫 `IN_PRES` 但实测是压升 ΔP，不是进口压力！** `Δp/(ρg)` 与 `HEAD_CAL` 逐台吻合；真正的进口压力去进口流股读 `RES_PRES` |
| `base\CEFF` | 泵效率（`pump_eff`） | 无量纲小数（0.78 等），不要当成 78 百分数 |
| `base\RHO_LIQ` | 液相**摩尔密度** | 单位 `kmol/cum` 或 `mol/cc`：换质量密度需乘液相分子量 `MW_LIQ`（下面）；摩尔密度本身换算成 kmol/m³ 时 `mol/cc` ×1000 |
| `base\MW_LIQ` | 液相分子量 | 数值上 kg/kmol = g/mol，用于把摩尔密度折成质量密度 `kg/m³` |

泵在软件里常用的聚合字段（不从泵块直接出、而是由连接关系+进口流股拼成）：
- **进口/出口压力**：取该泵进口物料流股的 `RES_PRES`、出口物料流股的 `RES_PRES`（不要用 `IN_PRES`）；
- **进口泡点压力 `p_v`**：读进口流股的 `Output\STRM_UPP\PBUB\...`（见 §2.4），读不到留 `None` 不拿进口压力顶替；
- **进口粘度 `μ`**：读进口流股的 `Output\STRM_UPP\MUMX\...`；
- **进口密度 `ρ`**：单相流股优先用进口流股 `质量流量 m ÷ 体积流量 V`（与流量守恒自洽）；两相流股 `m/V` 是混合密度，退回 `RHO_LIQ(摩尔) × MW_LIQ` 折质量密度，或留空提示；
- **进口汽化率**：取进口流股的 `RES_VFRAC`；多进口泵若指定了吸入流股，压力与物性来源要明确对应到所选流股。

#### （3）塔类 `RadFrac` / `Absorber` 逐板剖面（数组层级）

路径：`base = \Data\Blocks\<塔>\Output`，以下五个节点下面按**级号子键**展开（先用 `child_names(find(base + "\B_TEMP"))` 拿级号列表，如 `"1".."n"`，再用同一个级号字符串 `st` 拼各字段路径）：

| 路径模式 | 数据 | 换算说明 |
| --- | --- | --- |
| `base\B_TEMP\<级号>` | 该级温度 | 按 `temperature` 换算 ℃ |
| `base\B_PRES\<级号>` | 该级压力 | 按 `pressure` 换算 bar |
| `base\LIQ_FLOW\<级号>` | 该级液相流率（数值+原单位） | `float(value)`，同时保存原 `unit`（原口径未强制换算，用时看 `unit`） |
| `base\VAP_FLOW\<级号>` | 该级气相流率（数值+原单位） | 同上 |
| `base\DUTY\<级号>` | 该级热负荷（`duty_kw`） | 按 `power` 换算 kW；实测多数塔中间级为 0，只有首级（冷凝器）与末级（再沸器）非零——只做能量平衡首尾校核时可只取 `names[0]` 与 `names[-1]` 两级省 COM 调用 |

> 阵列读取通用规则：读前先检查候选节点有没有子节点（`child_names(node)` 非空即数组目录，`_first_converted` 遇到有子节点的节点会跳过、不把它当标量）；数组下标用 `child_names` 返回的真实子键名（如 `"1"`、`"2"`），不要假定从 0 开始连续。

---

## 4. 公用工程层：`\Data\Utilities\<U>`

相对 `base = \Data\Utilities\<U>`（模型引用的公用工程位号，如 `MS`、`LS` 或模板 `U-1`…）：

| 完整相对路径 | 类型 | 读到什么 | 单位与注意事项 |
| --- | --- | --- | --- |
| `base\Output\UTL_IN_TEMP` / `base\Output\UTL_OUT_TEMP` | 标量 | 公用工程进/出口温度 | 按 `UnitString` 转 ℃ |
| `base\Output\UTL_B_TEMP` | 标量 | 泡点/基准温度参考 | 按 `temperature` 换算 |
| `base\Output\UTL_TRATE` | 标量 | 公用工程质量流率 | 按 `mass_flow` 换算 kg/h |
| `base\Output\UTL_ENTH_IN` / `base\Output\UTL_ENTH_OUT` | 标量 | 公用工程进出口单位质量焓（物性唯一实测线索） | 实测默认单位 `cal/gm`（= kcal/kg），转 `kJ/kg` 乘 **`4.1868`**；显热 `cp ≈ Δh/ΔT`、等温冷凝取焓差作潜热（标记非三项实测） |
| `base\Output\UTILITY_TYPE` → `base\Input\UTILITY_TYPE` → `base\Input\UTL_TYPE` | 文本标量 | 公用工程原始类型码（`STEAM`/`WATER`/`REFRIGERATIO`/`GENERAL`…） | 三条候选依次回退取首个非空字符串；保留原始码并做别名归一（见 `03` §4.5） |
| `base\Output\UTL_DUTY` | **假字段（禁用）** | 实测返回常量 `1`，单位 `cal/sec` | **不要当热负荷读！** |
| `base\Input\TIN` / `base\Input\TOUT` | 标量（源定义） | 内置源公用工程模板设定进/出口温度 | 源表模板未运行时也有输入值，实测单位 `C`；用户模型普通公用工程以 `Output` 实测值优先 |
| 源表 `DESCRIPTION` 说明文字 | 文本 | 部分源项标称压力说明（如 `127 psia`、`572 psia`、`1.0 atm`） | 解析说明文字中的压力需按文字里的单位显式换算并标来源为标称值，其余源项源定义无压力 |

---

## 5. 运行状态与收敛汇总层：`\Data\Results Summary\`

### 5.1 运行状态 `base = \Data\Results Summary\Run-Status\Output`

全部为 `base\<字段名>` 直接标量叶子：

| 字段名 | 含义与判读（代码实测口径） |
| --- | --- |
| `RSTAT`、`CSSTAT`、`UOSSTAT`、`PPSTAT`、`SENSSTAT`、`ITSTAT`、`PER_ERROR` | 状态记录项：`CSSTAT=2`/`PPSTAT=2` 常为常态；`UOSSTAT`/`PER_ERROR` 区分不了告警与错误（有告警模块时也常为 1），只记录或作软提示，不参与硬判错误 |
| `CVSTAT` | 收敛块状态：`0` 正常；**非 0（含 `2`）且非 `None` 判硬错误** |
| `RUNID` | 本次运行唯一标识（`run_id`），增量补读/物性补读门禁必比对该值 |
| `ITDATE` | 运行日期字符串 |
| `VERNO` | Aspen 版本号 |
| `USER`、`MACHINE`、`NODENAME` | **含 Windows 登录用户名与机器名**：入库脱敏（如 `user`）或导出前清除，尤其不要写进公开样本库 |

> `base\ERRTXT` 实测 V15 **不存在**（返回 `None`）：报错原文请去各模块 `\Data\Blocks\<B>\Output\BLKMSG` 读；整体判级逻辑见 `references/01`。

### 5.2 撕裂流误差平行数组 `base = \Data\Results Summary\Conv-Sum\TEAR-SUMMARY\Output`

下面 4 个节点都是数组目录，**按相同的子键名 `i` 对齐**（先 `ids = child_names(find(base + "\STREAMID"))`，再对 `i` 循环拼路径，不要按下标 0 到 N 假设）：

| 路径模式 | 读出字段 | 判读提醒 |
| --- | --- | --- |
| `base\STREAMID\<i>` | 流股位号字符串 | — |
| `base\VARID\<i>` | 变量名字符串（可能是 `INFO-VAR` 等信息变量） | 变量类型影响误差可比性 |
| `base\ERR\<i>` | 误差数值 | — |
| `base\ERR_TOL\<i>` | 容差数值 | 即使 `ERR > ERR_TOL`，若 `CVSTAT=0` 且无模块错误，也只作**软提示**列出原值，不替 Aspen 判未收敛（详见 `01`） |

---

## 6. 组分定义与 CAS 层：`\Data\Components\`

`\Data\Components` 的直接子节点是**分组文件夹**，不是组分本身。要找一个组分 `comp` 的定义节点，按下列候选父路径依次尝试 `find(<父路径>\<组分ID>)`，哪个存在用哪个（实测候选顺序）：

1. `\Data\Components\Attr-Comps`
2. `\Data\Components\Comp-Lists`
3. `\Data\Components\Pseudocomponents`
4. `\Data\Components\Input`
5. `\Data\Components\Comp-Groups`
6. `\Data\Components`（最后兜底直挂）

- 在找到的 `<组分基础路径>` 下做**最多两层**的叶子枚举（允许 `...\Alias\CAS` 这类多一层子目录的布局）：字段名比较前统一转小写并去掉空格、下划线、连字符和斜杠后匹配——
  - CAS 字段名归一集合：`cas`、`casno`、`casnumber`、`casnum`、`casregistrynumber`；
  - 数据库名（DBNAME）字段名归一集合：`dbname1`、`dbname`、`databankname`。
- 若 COM 树上定位不到 CAS，可从已存模型 `.bkp` 文件离线解析 `(COMPONENTS)` 的 `DSET CASN CASN` 与 `ID_NCC` 顺序对齐兜底（方法与注意事项见 `references/02` §2）。

---

## 7. 根级单位表 `Unit Table` 与 `UnitString` 读取速记

- **`UnitString`**：读取单位字符串时兼容「属性/零参方法」两种返回——`u() if callable(u) else u`。
- **`Unit Table`（离线 `.bkp` 单位换算的官方依据）**：挂在 COM 树根下的 `Unit Table` 节点，其直接子节点的 `.Value` 是量纲编号 `D`；该量纲子节点下的 `Elements` 按顺序（1-based 第 `U` 个）给出的 `.Name` 就是该量纲下的单位字符串。离线 `.bkp` 数值后的 `<U>` 是**该量纲 `D` 内部的变体序号**而非全局单位码，详细算法见 `references/03` §6.2。

---

## 8. 最小可用分层读取骨架（供直接复用）

```python
# 约定：session.find(path) 内部封装 doc.Tree.FindNode(path)（取不到返回 None，不抛异常）；
#       session.fetch(path) 返回 (value, unit_str)；child_names(node) 安全返回子节点名列表。

WHITE_LIST = ("total", "mixed", "liquid", "liq", "vapor", "vap", "gas")

def lower_leaf(find, child_names, fetch, path: str, depth: int = 5):
    """从给定候选路径向下按白名单钻到非 None 叶子；目录标志 1 不会误当读数。"""
    if depth <= 0:
        return None, ""
    node = find(path)
    if node is None:
        return None, ""
    kids = child_names(node)
    if not kids:
        return fetch(path)  # 叶子:返回 (value, unit),由上层按 UnitString 换算
    lowered = {str(k).lower(): k for k in kids}
    for want in WHITE_LIST:
        real_key = lowered.get(want)
        if real_key:
            value, unit = lower_leaf(find, child_names, fetch, rf"{path}\{real_key}", depth - 1)
            if value is not None:  # 空分支(如气相流股的 LIQUID 空目录)会继续尝试下一相态分支
                return value, unit
    return None, ""  # 白名单外子键(如组分名)或全部空分支 → 返回 None,不拿目录标志 1 顶替

def read_stream_basics(find, child_names, fetch, stream_id: str) -> dict:
    base = rf"\Data\Streams\{stream_id}\Output"
    out = {}
    for key, field in (("t_c", "RES_TEMP"), ("p_bar", "RES_PRES"), ("m_kgh", "RES_MASSFLOW"),
                       ("vap", "RES_VFRAC"), ("v_m3h", "RES_VOLFLOW")):
        out[key] = fetch(rf"{base}\{field}")  # 实际工程中接 units.convert(quantity, value, unit)
    # 焓:HMX_MASS 下钻到 MIXED;泡点压力:沿候选 PBUB 路径用 lower_leaf
    for hf in ("HMX_MASS", "HMX"):
        node = find(rf"{base}\{hf}")
        kids = child_names(node)
        leaf = rf"{base}\{hf}" + (r"\MIXED" if kids and "MIXED" in kids else "")
        out[hf] = fetch(leaf) if (not kids or leaf.endswith("MIXED")) else (None, "")
    for pv_rel in (r"STRM_UPP\PBUB\MIXED\TOTAL", r"STRM_UPP\PBUB\MIXED\LIQUID", r"STRM_UPP\PBUB"):
        val, unit = lower_leaf(find, child_names, fetch, rf"{base}\{pv_rel}")
        if val is not None:
            out["p_v"] = (val, unit)
            break
    return out
```

---

## 9. 版本差异对照与自适应读取模式（不写死版本号）

### 9.1 实测版本差异对照表（只列已实测核对过的项）

| 字段 / 能力 | 已实测布局或行为 | 实测版本与备注 |
| --- | --- | --- |
| 泡点压力 `PBUB` 在 `STRM_UPP` 下的叶层级 | 布局 A：`...\PBUB\MIXED\TOTAL`；布局 B：`...\PBUB\MIXED\LIQUID`（少一层 `TOTAL` 用 `LIQUID` 替代） | 布局 A 在 V12.1 与 V15 实测；布局 B 在 V11 实测。只写死 `TOTAL` 会在 V11 整列读空 |
| 物性集结果容器位置 | 挂在 `Output\STRM_UPP\<物性条目名>\...` 下；若用户自定义物性集名则挂在 `STRM_UPP\<自定义名>` 子目录下 | V15 实测（粘度最初漏写 `STRM_UPP` 前缀导致模型算出了也读不到） |
| 混合物粘度 `MUMX`、比热 `CPMX`、导热 `KMX` 层结构 | 典型结构 `物性名\MIXED\{VAPOR\|LIQUID}`（相态在 `MIXED` 后；液相流股只有 `LIQUID` 有值，气相流股只有 `VAPOR` 有值） | V15 全流程实测（2026-11-24）；其它小版本具体子层未逐一实测时交白名单下钻处理 |
| 公用工程 `UTILITY_TYPE` 节点位置 | `Output\UTILITY_TYPE` → `Input\UTILITY_TYPE` → `Input\UTL_TYPE` 三条候选回退 | 不同版本/输入态落点不一致，实测需候选列表兼容；字段值存在 10 字符截断 `REFRIGERATIO` |
| 泵块 `VFLOW` 单位、`IN_PRES` 语义 | `VFLOW` 按 `UnitString` 给 `cum/hr` 或 `l/min` 等；`IN_PRES` 实测为压升 ΔP 而非进口压力 | V12.1 / V15 实测（`IN_PRES` 折水头与 `HEAD_CAL` 21 台吻合验证）；单位始终随 `UnitString` 走 |
| ROT 中打开模型的 moniker 后缀 | 常规 `.apw`/`.bkp`/`.apwz`/`.bkpz`，新建未另存模板为 `.apt` | V15 实测未另存模板注册为 `BlankSimulation.apt`；更早版本 `.apt` 注册行为未专门实测，但枚举白名单纳入 `.apt` 不会误伤其它后缀 |
| 压缩机/多级机输出子记录 | 离线 `.bkp` 的 `<U>` 单位变体序号、运行状态码 `OLDSTAT`/`RPTSTAT` 行为 | 见 `references/03` §6 的在线/离线对拍记录（以 `03` §6.2 所述实测环境为准） |

### 9.2 工程模式：能力探测优于版本号硬编码

1. **不要用 `if version == "V11"` 决定读取路径**：
   - 同一 Aspen 大版本下，不同用户模型的**单位集**（`MET`/`METCBAR`/`ENG`）、**物性集是否挂接**、**物性条目命名**差异，往往比 V11 与 V15 之间的差异更大；
   - `VERNO` 只读出来写进日志/报告元数据供排障参考，**不拿它做 `if/else` 分支依据**。
2. **推荐四层自适应读取链（所有字段读取器通用）**：
   - 第 1 层：**有序候选路径列表**——把该版本/最常见命中的精确路径放最前（如 `PBUB` 先试 `STRM_UPP\PBUB\MIXED\TOTAL`），命中即短路返回，节省 `FindNode` 跨进程调用次数；
   - 第 2 层：**白名单下钻（`lower_leaf`）**——候选路径给的是父容器时也允许向下按 `total→mixed→liquid→vapor` 白名单自动找叶子（空分支要继续尝试下一分支），自动吸收版本间目录层数差异；
   - 第 3 层：**关键字扫描兜底（有界预算）**——候选路径全未命中时，仅在已知容器（如 `Output\STRM_UPP`）下扫描直接子项名，用关键字白名单（如比热找 `CP`/`HEATCAP`，导热找 `KMX`/`KTH`/`LAMBDA`）匹配用户自定义物性条目名；扫描节点访问数设上限（如 50~100 个直接子项），绝不无限深挖；
   - 第 4 层：**诚实降级与原始证据留存**——仍读不到返回 `None`（不拿 0、不拿目录标志 `1`、不猜经验值顶替）；单位字符串不在换算表里时不默认乘 1，保留原始数值与原始单位字符串供自诊断（`unit_gaps` 思路），并在输出里带上实际命中的 `hit_path` 方便定位。
3. **用探针脚本现场核实陌生版本**：
   - 遇到未在表中列过的 Aspen 版本或用户特殊模板时，先运行 `python scripts/aspen_node_probe.py --attach --stream <位号> --json probe.json --no-values` 看实际命中的 `relative_to_output` 与层数，确认结构后再把新分支加入候选路径列表，并补进自测假树夹具。

