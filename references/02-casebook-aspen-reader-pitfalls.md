# 02｜Casebook 读取 Aspen 的连接、字段与单位坑（源码级核对）

> 核对基线：Casebook v1.11.1（2026-12-25 模块路径重构后的代码，模块 `app/aspen/`、`app/services/`）。
> Casebook 是一个连接 Aspen Plus 读取数据快照并做衡算/管道核算/设备台账的工具。它的很多设计很严谨（例如读不到 `p_v` 就明确返回 `None`，绝不拿 0 顶替），但外围用户在**连接方式、字段物理含义、单位换算、物性集缺失**上踩的坑非常集中。以下细节均可在 Casebook 源码（如 `app/aspen/connect.py`、`units.py`、`reader_nodes.py`、`reader_props.py` 及 `docs/aspen-field-map.md`）中得到印证。

## 1. 连接机制：Casebook 是“只读附着”，不会替你 Run 模型

### 1.1 `LiveReadService` / `casebook --read` 只读已打开模型
Casebook 的读取层是严格只读的——它**不会执行 Run、不会 Reinit、不会 Save**，也不会替你打开磁盘文件到 GUI 里运行（`app/services/live.py` 明确注明：先把模型在 Aspen 里跑完并保存，再进来读快照）。

这带来三个最常见的误解：
- **改了参数但忘了在 Aspen 里 Run 就跑 Casebook `--read`**：Casebook 读到的是**上一次 Run 的旧结果**。如果你刚在外部脚本里改了某个塔的回流比，但没先让模型求解完成，Casebook 给你的快照里输入是新的、输出是旧的，物料不平衡！
  - **正确顺序**：自己的脚本改参数 → `Reinit()`（大改时）+ `doc.Run2()` 确认收敛 → `doc.Save()`（或另存指定正式文件）→ 再让 Casebook 读。
- **打开 `.bkp` 但没运行**：`.bkp` 是纯输入文件，用 `InitFromArchive2` 导入后数据树里没有任何 `Output` 结果。若此时让 Casebook 读，存进库里的是 `severity="empty"`、`converged=False` 的空壳快照（只有流股名和塔板数 `NSTAGE`，结果字段全 `None`）。
- **连接方式必须走文件路径 moniker（`GetObject(path)`）或枚举 ROT**，不能用 `GetActiveObject("Apwn.Document")`：
  - 在 Aspen GUI 里手动打开 `.apw` 模型后，Aspen 在 Windows 运行对象表（ROT）里注册的是**带文件路径的 moniker**，ProgID 名不会以 `Apwn.Document` 暴露成活动对象——`GetActiveObject("Apwn.Document")` 会抛 `com_error (-2147221021, '操作无法使用。')`（`MK_E_UNAVAILABLE`）。
  - 可靠写法：已知完整文件路径时直接 `win32com.client.GetObject(path)`；不知道路径时枚举 ROT 条目（`pythoncom.GetRunningObjectTable()`），筛选显示名以 `.apw`/`.bkp`/`.apwz`/`.bkpz` 结尾（或含 `!\\` 后缀去掉后匹配）的 moniker，匹配完整路径（Windows 下大小写不敏感）。

### 1.2 权限、ROT 沙箱与 COM 进程可见性
- **管理员权限隔离**：如果 Aspen 是以“管理员身份”运行的，而 Python（或调用 Casebook 的终端/Agent）以普通用户权限运行，枚举 ROT 看不到 Aspen 文档——Casebook 界面会显示“Aspen 未打开任何模型”，让你白排查半天连接代码。解决办法是两边权限等级对齐（Python 也用管理员跑，或 Aspen 用普通权限跑）。
- **沙箱/隔离会话内 ROT 为空**：在部分 Agent 沙箱环境（如 DSH 沙箱会话）里运行 Python 时，Windows ROT 视图可能是隔离的，`GetObject` 失败或 ROT 列表为空，尽管桌面任务栏里明明开着 Aspen 窗口。这类情况下要在**本机真实交互桌面会话**里执行读取。
- **`doc.FullName` 和 `doc.Name` 都不是模型文件名**：
  - `doc.FullName` 返回的是 Aspen 服务端可执行程序路径（类似 `...\Aspen Plus 41.0 OLE 服务` 对应的程序 exe 路径）；
  - `doc.Name` 返回的是类似 `"Aspen Plus 41.0 OLE 服务"` 的字符串。
  - 真正的模型路径来自打开/附着它的文件 moniker。Casebook 的 `ConnectSession` 也是专门用 `moniker` 反推 `model_path` 的；自写脚本若把 `doc.FullName` 当模型路径存进 Casebook 快照（`model.path`），后续模型哈希计算与工况匹配全会错位（见第 03 篇 §4）。

### 1.3 `DispatchEx` vs `GetObject` 的使用场合
- 想**让 Python 自己开一个干净 Aspen 实例**跑 `.bkp`（无界面、不影响用户 GUI）：用 `win32com.client.DispatchEx("Apwn.Document")`，用完负责 `Quit()`。
- 想**读用户桌面已经打开的模型**（或用 `GetObject(path)` 打开一个模型）：不要在读完后调用 `doc.Quit()`，否则会把用户桌面的模型窗口一起关掉！跟踪一个布尔变量 `own_instance`（仅 `DispatchEx` 时为 True）再决定是否 `Quit()`。

## 2. COM 遍历性能与节点 API 细节

### 2.1 跨进程 COM 调用很慢：组成本身就要上十次调用
实测在 121 条流股的模型上：
- 每次 `FindNode(path)` 跨进程往返耗时约 **6 ms**；
- 全量读取一次（不读组分组成）约 **9 s**；如果把每条流股的液相/气相组分（18 个组分 × 2 相 × 121 流股 ≈ 6000 次 `FindNode`）全读一遍，耗时跳到 **41 s**。

**对策**：自写巡检或调参循环时，不要每步都全量抓组成。收敛巡检只读 `CVSTAT`、`BLKSTAT`、`BLKMSG` 和关键温度压力（77 个块几十次调用，<1 s）；确实需要组成时一次读完并本地缓存。用 Casebook 批量脚本时同理，长任务放后台线程跑，别放在 UI 线程里同步等 40 秒。

### 2.2 节点 `.Value`、单位与遍历异常
- **`UnitString` 有时是方法、有时是属性**：在部分节点/版本上它是带括号的方法 `node.UnitString()`，有时是属性字符串 `node.UnitString`。Casebook `reader_nodes.py` 专门写了兼容：
  `u = node.UnitString; unit = str(u() if callable(u) else u)`。自己写代码漏掉括号或误加括号都会报错。
- **容器/数组节点的 `.Value` 会骗人**：很多集合节点的 `Elements.Count > 0`，直接取 `.Value` 不抛异常而是返回 **`1`**（标志位）！最危险的是有些目录节点还自带单位——例如 `Output\PL`（分压目录）的 `UnitString` 是 `bar`，`.Value` 却是 **`1`**（1 bar！），不加判断拿去用就是个离谱的假压力。
  - **通用安全读标量写法**：取 `node.Elements` 看 `Count > 0` 的就是容器/数组，不直接读它的 `.Value`（除非按具体子索引如 `\1` 访问叶子）：

    ```python
    def read_scalar(doc, path):
        try:
            node = doc.FindNode(path)
            if node is None:
                return None
            try:
                els = node.Elements
                if els is not None and int(els.Count) > 0:
                    return None  # 目录/数组容器，直接 .Value 只是标志位 1
            except Exception:
                pass
            v = node.Value
            return v
        except Exception:
            return None
    ```
- **遍历子节点可能抛 `AttributeError`**：在 `\Data\Results Summary\Stream-Sum` 下用 `Elements.Item(i)` 遍历时，个别特殊节点的 `.Name` 属性访问会直接抛 `AttributeError`。遍历子项时每一项都要包 `try/except`，单条坏节点跳过即可（Casebook `child_names` 就是这样防御性写的）。
- **`AttributeValue(6)` 读可读模块类型**：Aspen `Input` 节点上的类型字符串用 `AttributeValue(6)`（整数 6！传字符串参数会直接 `ValueError`）获取，例如返回 `RadFrac`、`Pump`、`HeatX`、`RStoic`。注意两点：
  - 吸收塔如果用 RadFrac 平台建模（如内部 `ABSBR1` 类型），`AttributeValue(6)` 也会返回 `'RadFrac'`——不能只靠它区分精馏塔和吸收塔，必要时结合 `COND_DUTY`/`NSTAGE` 或设备命名判断；
  - `Pump` 在树节点名类型显示为 `Pump`（非缩写），自写分类映射表里别把 `'PUMP'`（大写）和 `'Pump'` 写混而漏掉分支（Casebook 也专门修过 `'PUMP'` vs `'Pump'` 和 `'HEATER'` vs `'Heater'` 大小写问题）。

## 3. 数据树字段真假对照（最常被用错的十几个字段）

### 3.1 流股字段：`TEMP_OUT` 不是温度，`MASSFLOW` 不是流量！
Aspen 流股 `Output` 下有一批名字特别像物理量的节点，实际是**输出开关位（0 或 1）或空壳目录**：

| 错误读取对象 | 实际读到的东西 | 正确读取路径（相对流股 `Output`） | 单位注意 |
|---|---|---|---|
| `TEMP_OUT` | 开关位（常为 1） | `RES_TEMP` | 常为 `C` |
| `PRES_OUT` | 开关位（常为 1） | `RES_PRES` | 常为 `bar` |
| `MASSFLOW` | 开关位 / 容器标志 | `RES_MASSFLOW`（质量流率）、`RES_MOLEFLOW`（摩尔流率 kmol/h） | 看单位 `kg/hr` 等 |
| `DUTY_OUT` | 开关位 | 块上 `QCALC` / `COND_DUTY` / `REB_DUTY` | 块单位不一 |
| `MOLEFRAC` / `MASSFRAC` 直接取 `.Value` | 目录标志 `MIXED=1` 之类 | `X\<组分ID>`（液相摩尔分率）、`Y\<组分ID>`（气相）、`MASSFLOW3\<组分ID>`（组分质量流率 kg/hr） | `MASSFLOW3` 名字像流量却是逐组分子目录！ |
| `VFRAC` | 开关 | `RES_VFRAC`（汽化率） | 无量纲 0–1 |
| 体积流量 | — | `RES_VOLFLOW` | **常为 `l/min`（升/分）！换算成 m³/h 要乘 `0.06`**（Casebook 的 `units.py` 把 `l/min` 定义了 `0.06` 换算系数） |

### 3.2 设备温度与热量：`B_TEMP` 和 `HMX` 的坑
- **反应器 `B_TEMP`**：在 RPlug 上读 `B_TEMP` 得到的是 `1`（它不是床层平均温度标量）。反应器进出口温度用连接流股的 `RES_TEMP`；塔的两端温度用 `B_TEMP\1` 和 `B_TEMP\<NSTAGE>`（数组按板号索引）或连接塔顶/塔釜流股的 `RES_TEMP`。
- **焓值 `HMX` 是目录**：`Output\HMX` 取 `.Value` 是 `1`！真实节点是：
  - `HMX\MIXED`：混合摩尔焓（常为 `J/kmol`）；
  - `HMX_MASS\MIXED`：质量焓（`J/kg`，换算成 `kJ/kg` 除 1000）；
  - `HMX_FLOW\MIXED`：**焓流率（常为 `MW` 或 `cal/sec`）——它已经乘了流量，可直接对同一模块所有进口流股和出口流股求和算 ΔH**（`ΣH_out - ΣH_in`，注意正负号方向：模块净吸热 = `H_out − H_in`），不要再乘一遍流量！
- **塔热负荷**：`DUTY` 是逐级数组；冷凝器负荷 `COND_DUTY` 为**负值**（向外放热，数值取绝对值用），再沸器负荷 `REB_DUTY` 为正值。看热集成闭合时带符号相加（`COND_DUTY + REB_DUTY + Σ其他DUTY` 近似抵消辅助热流），比较换热功率大小时用 `abs`。
- **设备焓平衡校验的常见错误**：拿热流股 `Q1`（`stream_type == 'HEAT'`）去跟物料流股算 ΔH 闭合是不对的；另外压缩机模块流体焓升 `ΔH` 与 `BRAKE_POWER`（轴功率）之比约等于效率（如 `0.95`）——这 5% 差额是机械损失，不是热平衡不平！而 Heater 的 `QCALC` 等于纯物料 `ΔH`，HeatX 冷热两侧总 `ΔH` 之和约等于 0、冷侧 `ΔH` 应等于 `HX_DUTY`。

### 3.3 物流连接拓扑：通用看流股 `SOURCE`/`DESTINATION`，别只找 `IN_STRMID`
- 很多人找一台泵的进口流股，直接去泵块下找 `Input\IN_STRMID` 或 `Output\IN_STRMID`——**`IN_STRMID` 只有 `RadFrac` 塔类块才有**！泵、换热器、压缩机上没有这个节点，结果读出来连接为空。
- **通用可靠的拓扑来源**：遍历流股侧节点：
  - `\Data\Streams\<流股>\Output\SOURCE`：这条流股从哪个模块出来（空字符串 = 装置边界进料流股）；
  - `\Data\Streams\<流股>\Output\DESTINATION`：这条流股流进哪个模块（空字符串 = 装置边界产品流股）。
  - Casebook 的 `connections` 就是同时结合源/目标方向和流股 `SOURCE`/`DESTINATION` 建起来的，记录字段为 `{'block', 'stream', 'direction': 'in'/'out', 'side', 'port', 'stream_type'}`。
- **数组子项的 Name 和 Value 语义会反过来**：
  - 塔的 `Input\IN_STRMID` 数组子项：`el.Name` 是**端口号字符串**（如 `'1'`、`'3'`），`el.Value` 才是**流股名**（如 `'0203'`）；
  - 塔的 `Input\FEED_STAGE` 数组子项：却反过来，`el.Name` 是**流股名**，`el.Value` 是**进料板号整数**！
  写通用解析器时用同一套“Name 是索引 Value 是值”会有一边颠倒出错。
- **换热设备的 `side` 字段差异**（Casebook 实测踩过并修复的坑）：
  - `HeatX` 冷/热两侧连接记录里 `side` 分别是 `'cold'` 和 `'hot'`（或节点 `Input\FCOLD`/`FHOT`）；
  - **`Heater`（公用工程加热器/冷却器）连接的 `side` 是空字符串 `""`**，因为公用工程（蒸汽/冷却水）不是一条普通工艺流股、只在热流侧连接！Casebook 老代码只按 `side in ('hot','cold')` 找流股，导致 `Heater` 的工艺侧流股**一条都读不到**（后来才改成把空 `side` 归到 `'process'` 工艺侧）。
  - 筛换热侧流股时还要按 `stream_type == 'MATERIAL'` 过滤：Aspen 里的热流股（名字常为 `Q1`、`Q2` 或带 `Q-` 前缀，`stream_type == 'HEAT'`）在数据树里没有 `cp`、导热系数、粘度节点，混进去只会读出一堆 `None`。

### 3.4 组分清单别去 `\Data\Components` 第一层数
`\Data\Components` 第一层的子节点是**分组文件夹**（如 `Assay/Blend`、`Attr-Comps`、`Comp-Lists`、`Henry-Comps`、`Pseudocomponents` 等，约 14 个），不是 14 个组分！
正确的组分列表来源：
- 流股 `Output\X` 或 `Input\COMP` 下的子节点名字就是组分的真实 Aspen ID；
- 化学名称、分子量、CAS 号可对照 `.bkp` 文件里的物性组段和 CAS 表（用完整锚点 `DSET CASN CASN`）。

## 4. 单位换算与物性集（`STRM_UPP`）的深坑

### 4.1 Aspen 的“卡”是 IT 卡（4.1868 J），不是热化学卡（4.184 J）
很多做物料/能量衡算的人默认 `1 cal = 4.184 J`，但 Aspen 默认单位制（METCBAR / MET）里的卡路里是**国际蒸汽表卡（International Table calorie）**：
- `1 cal = 4.1868 J`，`1 cal/sec = 4.1868 W = 0.0041868 kW`；
- `1 Gcal/hr`（树单位字符串常写 `gcal/hr`）= `1163.0 kW`（按 4.184 算只有 1162.22 kW）。

**实测后果**：在几十个加热器/塔再沸器上都有几千 kW 负荷时，统一按 4.184 折算会让**所有热负荷一致偏低 0.067%**。虽然单次误差看着小，但当你拿 Python 算出的热负荷与 Aspen 报告逐行对比出现稳定同向偏差时，第一反应应该去查卡换算常数是不是 4.184 而非 4.1868，而不是去怀疑模型！

### 4.2 同一物理量在不同设备/单位集下的单位与字符串写法不一样
- 泵 `BRAKE_POWER` 通常给 `kW`；但 `HeatX` 的 `HX_DUTY` 和加热器 `QCALC` 可能给 `cal/sec`（本案例模型实测就是 `cal/sec`），在另一套单位集下又给 `MW`。务必**逐节点读 `UnitString` 转换**，别写死 `* 1.0` 当 kW。
- 换热系数 `U` 单位字符串常见写法：`kcal/hr-sqm-K`、`cal/sec-sqcm-K`、`W/sqm-K`、`cal/sec-m2-K`——`sqm` 和 `m2`、乘号写法不统一，自写换算表漏一种写法，`U` 就静默变成 `None`，后面“需求换热面积 `A = Q/(U·ΔT)`”直接算不出来（Casebook `units.py` 的换热系数转换表也专门为 `cal/sec-sqcm-K`、`kcal/hr-sqm-K` 等逐个做了映射，并曾因 `sqm` 拼写漏项导致面积列空白）。
- 泵 `HEAD_CAL` 单位若为 `m-kgf/kg`：这就是**米液柱（m 液柱）**，数值直接用，**不要再除以 9.81**（只有比能量 `J/kg` 才需要除以 g 换成米扬程）。ENG 单位制下扬程单位字符串可能是 `ft-lbf/lb`（注意尾部是 `/lb` 不是 `/lbm`），密度单位可能是 `lbmol/cuft`（不是 `ft3`）——自写单位字典若只收 `ft-lbf/lbm` 和 `lbmol/ft3`，ENG 单位制模型的扬程和密度会**整列读成 None**（Casebook `units.py` 专门收录了 `ft-lbf/lb` 别名、补充了 `lbmol/cuft`）。
- 质量流率 `ton/hr` 是**美制短吨（907.18474 kg/h）**，公制吨是 `tonne/hr`（1000 kg/h）。Aspen 英制单位集里看到 `ton/hr` 不要直接当公吨！

### 4.3 泵块专属字段：`IN_PRES` 是压升，`RHO_LIQ` 是摩尔密度且未必是进口状态
- **泵块 `Output\IN_PRES` 的真实含义是压升 ΔP（bar）**，名字起得极具误导性！在反向自流工况（入口 9.013 bar、出口 2.0 bar）实测泵块 `IN_PRES` 为 **`-0.70 bar`（负的压升）**，而用 `HEAD_CAL × ρg` 反推压升也能对上。要拿泵进口压力，去读进口流股的 `RES_PRES`（泵块另有 `PRES_IN` 或直接用流股值核对，别用 `IN_PRES` 当入口压）。
- **泵块 `Output\RHO_LIQ` 是摩尔密度**，单位常为 `mol/cc`（= `1000 kmol/m³`，数值上要乘 1000 再乘 MW 才是 kg/m³）或 `kmol/cum`（直接乘 MW）。而且 `RHO_LIQ × MW_LIQ` 算出来的是**泵模型内部状态的液相密度，不一定等于进口流股 `m/V`**：
  - Casebook 实测过某案例进口为纯液相（`vap_frac=0`）但泵块算出的质量密度 `1060.3 kg/m³`、进口流股 `m/V` 只有 `801.3 kg/m³`（相差约 24%）的情况（流体在泵内压力/温度或平衡相态不同引起）。
  - 在另一个修复后的模型上测 6 台泵两者相差 0.0%——说明**相态/内部平衡状态一致时才碰巧相等**。
  - **稳妥口径**：算 NPSHa 或吸入口水力参数时，液相密度优先用进口流股的 `RES_MASSFLOW / RES_VOLFLOW`（注意单位换算成 kg/h 与 m³/h）；两相进口（`vap_frac > 1e-4`）的 `m/V` 是气液混合密度，更不能拿去当液相密度算汽蚀余量！

### 4.4 泡点压力 `PBUB`、蒸气压与输运物性：默认不在数据树里！
**这是整个 Casebook 联动中最容易让人抓狂的一点**：Aspen 跑完收敛后，数据树 `\Data\Streams\<name>\Output` 里**默认没有蒸气压 `PBUB`、比热 `CPMX`、导热系数和粘度 `VISC` 的节点**（只有总焓 `HMX` 有）。

- **它们在哪**：全在 `\Data\Streams\<name>\STRM_UPP`（Property Set 计算结果目录）下面，前提是你在 Aspen 界面里：
  1. 到「物性集（Property Sets）」里新建一个物性集，往里面加 `PBUB`（或 `PL`）、`VISC`、`CPMX`、导热系数 `K`（或 `COND` 视版本属性代号）等物理量，相态选液相/气相；
  2. 到「报告选项（Report Options）→ 流股（Stream）→ 物性集（Property Sets）」里把这个物性集挂上去；
  3. **重新运行模型（Run）**，Aspen 才会把结果写进数据树的 `STRM_UPP`！
- **最大的误区**：只在「结果摘要（Results Summary）→ 流股表」里右键“添加物性”或插入一列显示 `PBUB`/`CP`——那只是在 GUI 报表里临时显示一列数字，**数据树里依然不会生成节点**，你的 Python / Casebook 照样读不到！
- **读 `STRM_UPP` 下钻路径随版本变化（V11 vs V12+/V15）**：
  - `PBUB` 在 Aspen V12.1/V15 里路径是 `STRM_UPP\PBUB\MIXED\TOTAL`；
  - 在 **Aspen V11** 里路径是 **`STRM_UPP\PBUB\MIXED\LIQUID`（没有 `TOTAL` 这一层）**！
  - 如果代码写死只找 `...\MIXED\TOTAL`，在 V11 上所有蒸气压都会变成 `None`；更坑的是粘度 `VISC` 本身就走 `MIXED\LIQUID` 路径，结果出现“**粘度读得到、蒸气压全空**”的怪现象，让人误以为是物性集没挂对而不是路径层数问题。写读取器时建议同时尝试 `TOTAL` 与 `LIQUID` 两层并检查子节点是否存在。
- **`PL` 陷阱再强调**：`STRM_UPP\PL`（或 `Output\PL`）是各组分**分压目录**，不是泡点压力！且容器节点 `.Value=1` 带 `bar` 单位，必须跳过有子节点的容器，取叶子值。
