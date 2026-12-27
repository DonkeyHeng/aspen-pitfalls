---
name: aspen-pitfalls
description: 面向用代码/AI 开发 Aspen Plus 软件与自动化工具的工程避坑手册（COM 数据树与字段、物性节点 STRM_UPP 开启、单位换算、无界面批处理与进程隔离、多线程 STA、离线解析 .bkp 结果段与 LSET/IDSET/UNITSET；不含设备选型计算与工艺调参配方）。当开发者遇到 Aspen COM 节点返回空或容器标志 1（TEMP_OUT/PL/HMX）、PBUB 路径版本差异或物性节点全 None、MUMX/CPMX/KMX 单位换算、CVSTAT/BLKSTAT 全 None 假绿勾、Run2 返回 None 被误判失败、InitFromArchive2 打不开 apwz、GetActiveObject 附着失败、Quit 弹保存框挂死、跨线程 COM STA 报错、多入口并发读 Aspen 互斥、离线解析 .bkp 结果段 <U> 单位标签含义或 LSET 展开错位、HTX_STRM 冷热侧缺失、BLKIN/BLKOUT 混入端口号/UUID 产生幽灵流股、GUI 自动化弹模态框或卡死、ROT 漏掉 .apt moniker 误报没开模型、UTILITY_TYPE 截断成 REFRIGERATIO、UTL_DUTY 假值 1、源公用工程压力缺失或镜像温度匹配串档、泡点附近 VFRAC 微小残差导致体积流量放大、按需补读物性写入全 NULL 缓存空行、查询 Aspen 数据树某一层路径能读到什么字段（RES_TEMP/HMX_MASS/STRM_UPP/IN_PRES 层级速查）等问题时使用。
---

# Aspen Plus 软件自动化与结果读取避坑清单

本 Skill 面向**用代码（含 AI 辅助编程）开发 Aspen Plus 相关软件、读取器、批处理脚本或 MCP/接口工具**的开发者：目标是不让你在「怎么驱动 Aspen、怎么读数据、怎么离线解析、怎么写接口」上重复踩坑。
**本仓库不教化工工艺调参配方（怎么调回流比/初值收敛塔），也不教泵/换热器选型计算。** 详细技术细节与代码片段见 `references/` 四篇手册（`01` 运行判级、`02` 写输入与物性集/组分、`03` COM/单位/并发/离线 `.bkp` 解析、`04` 数据树分层字段速查表），可跨平台离线自测的工具脚本在 `scripts/`。

## 数据树分层速查：去哪一层读什么（完整字段表见 `references/04-data-tree-layer-field-map.md`）

> 顶层 `\Data\Streams` / `\Data\Blocks` 只枚举一层位号再按确定路径定点取叶子，**绝不整棵递归深挖**（跨进程 RPC 爆炸会拖垮进程）。`FindNode` 入口是 `doc.Tree.FindNode`；相对 `STRM_UPP\...` 物性路径全部接在 **`Output`** 后面。

| 树层级（`base`） | 直接标量叶子（读 `.Value` + `UnitString` 换算） | 目录 / 数组（需向下钻一层或按子键读） | 不在该层、别走错地方的项 |
| --- | --- | --- | --- |
| 流股根 `\Data\Streams\<S>` | —（只取属性 `AttributeValue(6)` 得 `MATERIAL`/`HEAT`/`WORK`） | — | 泡点/粘度不在流股根下，在 `Output\STRM_UPP` |
| 流股结果 `base = ...\Output` | `RES_TEMP`、`RES_PRES`、`RES_MASSFLOW`、`RES_MOLEFLOW`、`RES_VFRAC`、`RES_VOLFLOW`、`SOURCE`（上游块名）、`DESTINATION`（下游块名） | `HMX\MIXED`（摩尔焓）、`HMX_MASS\MIXED`（质量焓）、`HMX_FLOW\MIXED`（能量流）；组成 `X\<组分>`、`Y\<组分>`、`MASSFLOW3\<组分>`；物性 `STRM_UPP\PBUB` / `MUMX` / `CPMX` / `KMX`（下钻白名单 `total→mixed→liquid→vapor`，空分支要继续换分支试） | `TEMP_OUT` 是开关位；`PL` 目录值恒 1；`MASSFRAC` 下只有假 `MIXED`；`HMX` 直接读是 `1`；`MASSFLOW3` 是组分目录不是总流量 |
| 设备 `base = \Data\Blocks\<B>` | `Output\QCALC`(`QNET`/`HX_DUTY`)、`BRAKE_POWER`(`ELEC_POWER`)、`HX_AREAC2`(`HX_AREAC`/`HX_AREAP`)、`COND_DUTY`/`REB_DUTY`、`BLKSTAT`/`BLKMSG`；`Input\UTILITY_ID`、`NSTAGE` | `Output\IN_STRMID`（Name=端口 Value=流股，覆盖率低，连接主读流股 `SOURCE`/`DESTINATION`）；`Input\FEED_STAGE`（Name=流股 Value=板号）；塔剖面数组 `Output\{B_TEMP,B_PRES,LIQ_FLOW,VAP_FLOW,DUTY}\<级号>`；泵块 `HEAD_CAL`、`VFLOW`、`IN_PRES`（是压升 ΔP）、`CEFF`、`RHO_LIQ`（摩尔密度） | `IN_STRMID` 多数非塔设备没有；`HX_UA`/`HX_DTLM`/`HX_FMTD`/`HX_UAVD` 仅 HeatX 系有；Heater 温度去 `\Data\Utilities` |
| 公用工程 `base = \Data\Utilities\<U>` | `Output\UTL_IN_TEMP`/`UTL_OUT_TEMP`/`UTL_B_TEMP`/`UTL_TRATE`、`Output\UTL_ENTH_IN`/`UTL_ENTH_OUT`（`cal/gm`×4.1868→kJ/kg）、`UTILITY_TYPE`（三条候选路径） | 源模板温度 `Input\TIN`/`TOUT` | `UTL_DUTY` 恒为 `1 cal/sec` 假值禁用；无 `STRM_UPP` 物性；源表压力大多未标 |
| 运行与收敛 `\Data\Results Summary` | `Run-Status\Output` 下 `RSTAT/CVSTAT/CSSTAT/UOSSTAT/PPSTAT/SENSSTAT/ITSTAT/PER_ERROR` 与 `RUNID/ITDATE/USER/VERNO`（`USER/MACHINE` 脱敏） | `Conv-Sum\TEAR-SUMMARY\Output` 下 `STREAMID/<i>`、`VARID/<i>`、`ERR/<i>`、`ERR_TOL/<i>` 按同一子键 `<i>` 对齐 | `Run-Status` 下无 `ERRTXT`（原文在各块 `BLKMSG`）；`CVSTAT` 非 0 含 2 才硬判错误 |

## 场景一：软件判读模型运行状态，不拿假绿勾也不误杀软告警（详见 `references/01`）

1. **硬判据与软告警分开**：
   - 硬错误：`CVSTAT` 非 `None` 且 `!= 0`（实测未收敛模型也会出现 `CVSTAT=2`，别写死 `==1`），或任一模块 `BLKSTAT == 1`。模块报错原文读 `Output\BLKMSG`（`Run-Status` 树节点下**没有 `ERRTXT`**；全局文本在 `_<runid>.sum` 或 `.bkp` 的 `DSET RUN-STATUS ERRTXT`）。
   - 软告警：`BLKSTAT == 2`（如 `Phase Stability Check` 提示）——结果可用但标 `warning` 并附原文，**不要为了消告警在后台悄悄改用户工艺参数**。
   - `CSSTAT=2`、`PPSTAT=2` 是常态（正常模型也常为 2）；`UOSSTAT=1`、`PER_ERROR`（可能为 `1` 或 `None`）、`ITSTAT` 只记录不参与硬判。`doc.Engine.ControlPanel` 在 attach 态抛异常，用遍历 `BLKSTAT` 替代（与面板警告名单一致）。
2. **严防「全空模型算出 0 个报错块」的假绿勾**：
   - 没 Run 过的模型和 `Run2()` 明确返回 `False` 的失败候选，都会出现 `BLKSTAT=None`、`CVSTAT=None`——写 `sum(1 for s in statuses if s == 1)` 会得到 `0` 个报错。
   - **`Run2()` 成功时也可能返回 `None` 而不是 `True`**（实测 Aspen Plus 41.0 OLE 上 `Reinit()` 后 `Run2()` 返回 `None` 但结果全部重算填满）：禁止写 `if not doc.Run2(): 判失败` 或 `bool(doc.Run2())`；标准写法 `ret = doc.Run2(); run_return = None if ret is None else bool(ret)`，只有明确 `False` 才是失败。
   - 判级顺序：先看 `Run2` 明确 False / 空状态与流股填充率（区分 `empty` 与 `error`）→ 再看 `CVSTAT` 与 `BLKSTAT==1` → 再看 `BLKSTAT==2` 软告警 → 才给 `ok`。撕裂流误差 `1e-14` 或 `ERR > ERR_TOL` 都不能当收敛开关。
3. **`Reinit()` 会清空结果数据**：`Reinit()` 后 `RES_TEMP` 立即变 `None`；若紧接着 `Run2()` 失败，数据树全空——软件若把这次失败空快照存库覆盖上次可用快照就会丢好数据。运行批次要隔离，失败重跑不覆盖已确认可用的历史结果。

## 场景二：写输入参数、开物性节点与读组分/流股类型（详见 `references/02`）

1. **参数写入接口**：
   - `.bkp` 文本用连字符参数（`BASIS-RR`/`DP-COL`/`NO-PHASE`），COM `Input` 节点用下划线（`BASIS_RR`/`DP_COL`/`NO_PHASE`），`D:F` 两边都是冒号；不同模块参数名不通用（如 `Pump` 用 `PRES` 而 `Valve` 用 `P-OUT`）。写前先遍历 `Input` 子节点确认真实节点名。
   - 分清出口压力 `PRES` 与压降 `DP`/`DP-COL`（往 `DP` 框写出口压力值可能算出负绝压）。**写值单位按该节点的 `UnitString`**（压力框可能是 psi 或 MPa 不一定是 bar），写完在 `Run` 前**回读 echo** 核对 `Value`。
   - 参数互斥/物理矛盾时 `Run2()` 往往**不抛 COM 异常而是返回 `False`**，错误处理不能只靠 `try/except`。
   - `.bkp` 文本改块类型需三处同步（块段头、`FLOWSHEET` 的 `BLKTYPE`/`MDLTYPE`、参数字段名），否则残留旧参数报未知输入；一般改值优先用 COM `Input`。
2. **读组分列表与 CAS 号**：
   - `\Data\Components` 第一层是十几个**分类文件夹**不是组分（曾误数出 14 个假组分）；真实组分 ID 读物料流股 `Output\X` 子节点 `.Name`，或 `.bkp` 的 `(COMPONENTS)` `ID_NCC` 定义。
   - 用户常给组分起自创字母缩写 ID：软件展示层要映射名称/MW/CAS，内部逻辑键仍用原始 ID；`MASSFLOW3` 名字像流量其实是按组分展开的目录。
   - `.bkp` 提取 CAS 用完整锚点 **`DSET CASN CASN`**（防子串匹配 `IDSET CASN (PROPERTIES)`）；`CASN` 列表顺序与 `ID_NCC` 组分顺序一一对应，缺项写 `None` 别错位。
3. **物性（`PBUB`/粘度/比热/导热）默认读不到，必须开物性集写 `STRM_UPP`**：
   - 默认数据树不写混合物性（实测 121 流股比热 0 命中）且 `FindNode` 只返回 `None` 不报错——代码必须显式判 `None`，不能靠「没异常」判断物性已就绪。
   - 推荐泵/管/换热数据读取工具直接引导用户配置物性组五项：**`PBUB`（bar，属性号 `11026`）、`MUMX`（混合物粘度 `cP`，`4001`）、`CPMX`（`cal/mol-K`，`2006`）、`KMX`（混合物热导 `kcal-m/hr-sqm-K`，`4002`）**（`PL` 只是备用液相压力）；挂到「Report Options → Stream → Property Sets」并**重跑模型**。「结果汇总表加列」只显示不写数据树。
   - **「限定符」页相态必须显式配 `汽相`（Vapor）与 `液相`（Liquid）两列并排**：只配一相另一相物性读空，`所有相态` 不如显式两列稳定。两列在相态行横向相邻窄格里配（右键「插入列」在相态行禁用；组合框激活会变宽盖邻格，按 `F2` 进编辑态再点下拉箭头选 `液相`）。
   - 路径版本差异：`PBUB` 新版为 `STRM_UPP\PBUB\MIXED\TOTAL`，**V11 是 `...\MIXED\LIQUID`**——读取器先试 `TOTAL` 再回退 `LIQUID`；`STRM_UPP\PL` 是目录容器（`.Value=1`）别直读。
   - 物性单位换算：`CPMX` 是摩尔基时 `J/(kmol·K) ÷ MW` = `J/(kg·K)`，`cal/(mol·K)` 先乘 `4.1868` 得 kJ 再按 kmol 折 kg（注意 1000 倍）；粘度 `cP`×0.001 = Pa·s（字段命名 `viscosity_cp` 别叫 `cp` 防和比热混）；热导 `kcal-m/hr-sqm-K` 即 `kcal/(m·h·K)`，换算 `W/(m·K)` 乘 **`1.163`**。
4. **流股类型与模块字段陷阱**：
   - `AttributeValue(6)`（**整数参数 6**）区分流股 `MATERIAL`/`HEAT`/`WORK` 与模块类型；`HasAttribute(6)` 先判，类型字符串统一 `.lower()`。
   - `HEAT`/`WORK` 能流股没有物料流量与物性节点（也没有 `RES_STR`），别当残缺物料流股报错，软件统计物料或读流股物性时按 `stream_type` 排除；能流股能量在 `QCALC` 热负荷中，`TBEGIN/TEND` 不是流股温度。
   - 模块字段名：`IN_PRES` 是压升 ΔP 不是进口压力；`VFLOW` 常为 `l/min`（×0.06 = m³/h）；`CEFF` 是 0~1 小数且在 `.bkp` 属性定义里 `dim` 为 None（别按量纲码过滤漏掉）；`RHO_LIQ` 是摩尔密度（`mol/cc` 要 ×1000 才是 kmol/m³）；`B_TEMP` 在 RPlug 上是 `1`。

## 场景三：COM 数据树、单位换算、并发与 `.bkp` 离线解析（详见 `references/03`）

1. **打开/附着与树入口**：
   - `.bkp` 用 `doc.InitFromArchive2(path)`（**不能喂 `.apwz`**，报“无法打开文件 2041”）；`.apw`/`.apwz` 用 `doc.Open(path)` 或 `GetObject(path)`。`.bkp` 是文本备份、`.apw` 是 OLE2 二进制工程文件（文件头 `D0CF11E0`），别把 `.apw` 当文本解析。
   - **数据树入口是 `doc.Tree.FindNode(...)`，`Apwn.Document`（`IHapp`）上没有 `FindNode`**（直接调抛 `AttributeError`）；`tree = doc.Tree` 取一次缓存复用。`doc.Visible=False` 在打开前赋值报 COM 2002（打开前只能设 `doc.SuppressDialogs=True`）。
   - 附着已开模型用 `win32com.client.GetObject(完整路径)` 或枚举 ROT moniker（`GetActiveObject("Apwn.Document")` 报 `MK_E_UNAVAILABLE`）；管理员权限不一致或沙箱隔离会导致 ROT 看不到模型。`doc.FullName` 是 OLE 服务 exe 路径不是模型路径。
   - 自有实例用 `DispatchEx`；只读附着用户实例**绝不 `doc.Quit()`**。单次 `FindNode` 约 6 ms，含全组成读取可达 40 s——轻量巡检与全量导出分开，全量读完缓存 JSON。
2. **真假字段与容器标志**：
   - `TEMP_OUT`/`PRES_OUT`/`MASSFLOW` 是开关位，真值在 `RES_TEMP`/`RES_PRES`/`RES_MASSFLOW`/`RES_MOLEFLOW`/`RES_VFRAC`/`RES_VOLFLOW`。
   - **容器节点 `.Value` 常为标志 `1`**（`PL` 甚至带 `bar` 单位返回 `1`）：读标量前检查 `Elements.Count > 0` 跳过（叶子访问 `.Elements` 抛 COM 2010，整段包 `try/except`）；`HMX` 目录读 `1`，真实焓读 `HMX\MIXED`、`HMX_MASS\MIXED`、`HMX_FLOW\MIXED`（能量流率已乘流量，直接求和别再乘流量）。冷凝 `COND_DUTY` 常为负、再沸 `REB_DUTY` 为正。
   - 数组键值颠倒：塔 `IN_STRMID` 子项 Name=端口号 Value=流股名，`FEED_STAGE` 子项 Name=流股名 Value=板号。通用拓扑用流股 `SOURCE`/`DESTINATION`，换热器冷热侧另读 `COLDIN/COLDOUT/HOTIN/HOTOUT`。
   - `UnitString` 兼容方法/属性（`u() if callable(u) else u`）；遍历子节点 `.Name` 偶发 `AttributeError` 要逐个 try。
3. **单位换算（逐节点按 `UnitString` 转，未知单位返回 None 不默认乘 1）**：
   - IT 卡 **4.1868 J** 非 4.184：`cal/sec`→kW 乘 `0.0041868`（用 4.184 会让全厂热负荷偏低 0.067%），`gcal/hr`→kW 为 `1163.0`。
   - `HX_UAVD` 单位 `cal/sec-sqcm-K` 换算 `W/(m²·K)` 乘 **`41868`**（cm²→m² 差 1 万倍）；`kcal/hr-sqm-K` 乘 `1.163`。温标 `K`→℃ 减 `273.15`，温差 `K`/`C` 系数都是 1。
   - ENG 单位：`ton/hr` 是美制短吨 `907.18 kg/h`（`tonne/hr` 才是公吨 1000）；`cum` 是立方米、`cuft` 是立方英尺；扬程 `ft-lbf/lb` 乘 `0.3048`；摩尔密度 `lbmol/cuft` 乘 `16.01846` 得 kmol/m³。
4. **无界面退出、子进程隔离与多线程 STA（详见 `references/03` §2.3、§5）**：
   - 退出前 `SuppressDialogs=True` 再 `try: doc.Saved=True except`（部分 build 只读）再 `doc.Quit()`，防隐藏保存框挂死；`Quit` 后进程还要几秒消失别急着强杀。
   - 批量候选**每个独立子进程 + 独立 `DispatchEx` + 硬超时（如 300 s）**应对 RPC 崩溃 `-2147023170`；清理只杀本次新增、不在启动前 PID 集合且无窗口标题的 `AspenPlus` 进程，绝不 `taskkill /IM` 强杀用户 GUI。
   - **多线程 COM 走固定单条 STA worker 线程**：线程内 `CoInitializeEx`/`CoUninitialize` 配对，COM session/节点对象不传出线程，跨线程只传纯 Python 句柄与 dict。命名互斥锁（`CreateMutex`/`WaitForSingleObject`）必须**同线程取锁与释放**，且所有读取入口都接同一把锁名才有效。
   - 只读接口区分 `save=False`（纯读内存不写库）与 `save=True`（写库）：底层带 `read_and_save` 的封装不要误当纯只读接口调用。
5. **GUI 自动化辅助操作纪律（详见 `references/03` §5.5）**：
   - 填物性代号用**剪贴板粘贴绕中文输入法**；确认单元格已进入编辑态再粘，防 `Ctrl+A`+粘贴变批量粘贴触发「多个属性」或「重复 ID」模态框吞掉后续点击（辅助循环主动检测并关闭弹窗、核实行结果）。
   - **切勿强杀正在与 Aspen 做 GUI/剪贴板交互的辅助脚本进程**（会把 Aspen 主线程永久卡成「未响应」，只能重开实例）；读窗口标题用 `SendMessageTimeoutW` 加超时防阻塞；注意残留「重新初始化」对话框挡按钮、不同 ribbon 页签按钮坐标不同。
6. **离线解析已运行 `.bkp` 结果段（详见 `references/03` §6，全部经在线 COM 对拍验证）**：
   - **入口硬闸**：`.apw` 是 OLE2 二进制提示另存 `.bkp`；文件头 `FLAVOR "NO"` 且 **0 条 `DSET`** 是从未运行的输入备份，需 `DSET STREAM` 与 `DSET BLOCK` 结果段硬闸。错误消息只带文件名，不泄露完整个人路径。
   - **结果数值后 `<U>` 是量纲 `D` 内部的 1-based 变体序号**（`<3>` 可同时是 `K`/`atm`/`kg/hr`），不是全局单位码！量纲号 `D` 在 `IDSET` 字段 `<D>` 中，缺省 `<U>` 回退输入段 `UNITSET` 向量；官方单位表在 **COM 树根 `Unit Table` 节点**（子节点 `.Value`=D，第 `U` 个 `Elements.Name`=单位字符串），导出成纯常量表即可离线换算且与 COM 零误差。`Watt`/`kg/sec`/`N/sqm` 与换算键加同义别名；`MMscmh` 依赖标况基准温压不猜系数；`*`/`***` 溢出留 `None` 绝不补 0。
   - **按位号聚合子记录**：`DSET STREAM MATERIAL <位号> <子记录>` 位号是 `tokens[3]`，`DSET BLOCK <类型> <位号> <子记录>` 位号也是 `tokens[3]`——一条流股有 7 类子记录，按行算会把 121 流股拆成 726 条。
   - **`LSET`/`IDSET` 递归语法**：`%REF` 嵌套、括号分组、空格并列；**`A & B` = 模板 `A` 按 `len(B)` 整体重复（优先级高于空格拼接，18 组分 & 5 属性 = 90 槽再拼 1 哨兵 = `STRM_XY` 91 值）**；`( #45 )` 是 45 槽计数模板。`@L_xxx` 编号每文件不同须流式实时展开并严格校验 `len(字段表)==len(数值表)`；分词用保护引号内空格的正则。
   - **核心键号（结合官方属性编号表 `rcpropnu.dat` 和 `dim` 判）**：`STR_MAIN` 焓 `41142`/`2002`/`41143`（能量流缺省可 `m*h/3600` 回退）；组成 `STRM_XY` 第 0 片 X、第 3 片 Y、第 4 片组分质量流量；塔剖面 `RAD_PRO2`（优先于 `RAD_PR2S`）按同 key 组取 `31` 板温/`32` 板压/`63` 液流/`64` 气流（后两项按 COM 口径存原值）/`62` 单级 duty（换算 kW）；功率 `BRAKE_POWER(16)→ELEC_POWER(17)`，多级压缩回退 `MCMP_RES` 的 `WNET(22)`（总功率=各级和，别拿单级当总功率），热负荷 `QCALC(1)→QNET(1052)→HX_DUTY(944)`（键 1 须 `dim=13`）；`IN_PRES`(183) 是压升；`BLKIN`/`BLKOUT` 首 token 是个数且含 UUID/`*` 杂质须按已知流股名过滤。
   - **换热器 `side` 读 `HTX_STRM`**（`162` HOTIN / `163` HOTOUT / `167` COLDIN / `168` COLDOUT），否则 `side=None` 会让分侧读取失效且快照自洽重算掩盖问题；`HTX_STRM` 常排在 `BLKIN` 后，要读完后统一回填 `side`。
   - **状态码按属性键**：`RPTSTAT` 有同名诱饵标签；`STATUS` 组含 `*` 占位须整组（125~130 六键）非空才采纳（完整组在 `OLDSTAT`）；`ITSTAT` 键 `115` 在 `IT` 记录（前有带空格引号字符串）；`PER_ERROR` 不参与判级。
   - **端到端契约与脱敏**：`utilities` 这类按名索引的数据在源头是 dict 就别在规范化层按 list 校验（读取几十秒最后写库才报类型错），验收走「读取→规范化→写临时库→重读重算状态判级」全链路。`.bkp` 的 `VERS` 记录含 Windows 用户名与主机名，外发/入库强制 `user` 脱敏并同时清 `source_json.origin` 与 `model_path` 个人目录。

7. **公用工程节点与按需补读物性的交互契约（详见 `references/03` §1.5、§4.5、§8）**：
   - **ROT 枚举后缀带 `.apt`**：未另存的模板新建模型 moniker 是 `BlankSimulation.apt`，只过滤 `.apw/.bkp` 会误报「没有打开模型」；但 `.apt` 路径是模板路径，**补读历史工况仍须同模型路径 + 同 `RUNID` 双门禁**，未另存/空白模板不得回填旧快照。
   - **公用工程源表节点（`\Data\Utilities`）**：`UTILITY_TYPE` 落点有 `Output`/`Input` 三个候选路径，且 `REFRIGERATION` 被截成 `REFRIGERATIO`、空气归 `GENERAL`；`Output\UTL_DUTY` 是读回 `1 cal/sec` 的标志位假值禁用；焓在 `Output\UTL_ENTH_IN/OUT`（实测 `cal/gm` ×4.1868 得 kJ/kg），物性不在 `STRM_UPP`。
   - **源表压力与镜像温度匹配**：内置源表 `U-1~U-22` 源定义大多无压力数值（仅 `U-2`/`U-3`/`U-12` 在 `DESCRIPTION` 标了 `127 psia`/`572 psia`/`1.0 atm`），未运行时压力输出 `None` 绝不补 0；源表含 `U-1`(125→124) 与 `U-14`(124→125) 这类镜像温差对，按温度匹配必须同时校验**归一化类型码 + 温变方向 + 容差**，不凭位号名硬匹配。
   - **泡点 `VFRAC` 残差与体积流量**：泡点液体 `PBUB≈p_in` 时 `VFRAC` 可能残留微小非零值（实测 0.000982），此时流股 `vol_flow` 是两相总体积（645.79 m³/h）而泵块 `VFLOW` 是液体体积（281.41 m³/h），相差 2.3 倍——两个字段分开命名、偏差 >1% 告警，提示写清 `vap_frac` 原值。
   - **按需补物性缓存契约**：工作线程先 `CoInitialize`；只有 Aspen 实测值写缓存（反推 `cp` 在返回层算并标 derived）；**三物性全 NULL 的缓存行拒写库**；模型只输出部分物性时区分「单位认不出」与「未输出」并防每次开面板重复空读；旧快照缺物性是因为读取当时未开物性输出，应引导重读新快照而非只改当前 Aspen 设置。

8. **读数交叉自洽与版本自适应（详见 `references/03` §9、`references/04` §3.2/§9）**：
   - 读数防「读错节点但数字像真的」：泵 `IN_PRES` 压升折水头 `Δp×10⁵/(ρg)` 应对 `HEAD_CAL`（实测吻合到 0.00 m 级）；`RHO_LIQ` 是摩尔密度须乘 `MW_LIQ`；`HMX_MASS` 质量焓×m 应约等于 `HMX_FLOW` 流率（不可再乘流量）；单相换热器 `HMX_FLOW` 进出口差 `ΔH` 对 `QCALC`（实测误差 0.00%）；压缩机 `ΔH` 比轴功率少约 5% 是效率口径差（0.95）**不是读错**，别改数去凑。
   - **连接噪声过滤与边界流股**：`Input/Output` 候选字段的子键 Name 或 Value 必须命中已知流股名集合才算端口连接（滤掉 `CALC_NSHELLS=NO` 类文本噪声）；流股 `SOURCE` 空=进料边界、`DESTINATION` 空=产品边界。
   - **自适应优于版本硬编码**：不写 `if version == "V11"` 决定路径，用「有序候选路径短路 → 白名单下钻吸收层数差异 → 有界关键字扫描兜自定义物性集名 → 读不到留 None 并附 `hit_path`/原单位自诊断」；`VERNO` 只记日志。遇到陌生版本先跑 `aspen_node_probe.py` 查实际落点。

## 数据契约、MCP/stdio 暴露给 AI 的通用坑（详见 `references/03` §7）

- 导出 JSON 字段名自带单位后缀（如 `pressure_bar`、`mass_flow_kgh`）并统一换算；物性缓存附带求值温度/压力防陈旧。
- MCP stdio 日志只写 `stderr`，windowed exe 入口用 `io.FileIO` 重建标准流；测试 stdio 子进程按顺序「`initialize`→读响应→发下一请求→关 stdin」交互，防一次性写完关管道导致 EOF 丢响应。
- 有写库/导出/改配置副作用的工具加用户确认，预览到提交之间文件变化（TOCTOU）按内容哈希拒绝。

## 自带辅助脚本速查

| 脚本 | 作用（纯运行与数据层，不含选型计算） | 常用命令 |
|---|---|---|
| `scripts/aspen_check.py` | Aspen 收敛状态只读体检，严格区分 ok / warning / error / empty（防全 None 假绿勾与 Run2 返回值误判） | `python scripts/aspen_check.py --file D:\models\plant.bkp --run`（加 `--attach` 只读附着已开模型；`--self-test` 离线自测） |
| `scripts/aspen_flowsheet_audit.py` | 运行与数据读取完整性检查：在收敛判级基础上检查物料流股标量完整性与数值类型、压力/汽化率范围、悬空流股/未知模块引用、方向与重复边、HeatX 冷热侧 `side` 是否齐全 | `python scripts/aspen_flowsheet_audit.py --file D:\models\plant.bkp --run --dump data.json`（或 `--json data.json` 离线复查；`--self-test` 离线自测） |
| `scripts/aspen_node_probe.py` | 只读数据树与物性落点探针：探测流股 `PBUB/MUMX/CPMX/KMX` 真实命中路径与层数、列出任意路径子节点与单位、有预算搜索字段（绝不自动 Run，支持 `--no-values` 无值导出） | `python scripts/aspen_node_probe.py --attach --stream S1 --block P1`（多模型加 `--model`；`--inspect <路径>` 或 `--find <词> --under <根>`；`--self-test` 离线自测） |
