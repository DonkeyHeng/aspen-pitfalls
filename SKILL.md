---
name: aspen-pitfalls
description: Aspen Plus 使用、修模收敛、相稳定性告警判断、泵与换热器模拟及选型设定、结果数据树读取与无界面 COM/.bkp 自动化的实战避坑指南。当用户遇到 Aspen Plus 塔不收敛、COLUMN DRIES UP、组分平衡不收敛、Phase Stability Check 告警、压力或回流比调参异常、泵负压升/负功率、NPSHa 算出来接近 0、简捷换热器面积偏大偏小、读取 RES_TEMP/PBUB 物性节点为空、InitFromArchive2 打不开 apwz、COM 批处理进程卡死或报错、多线程读 COM 跨套间报错、离线解析 .bkp 结果段 LSET/IDSET/UNITSET 或 <N> 单位标签含义不明、换热器冷热侧分侧焓平衡读不出、多级压缩机 WNET/内冷负荷口径异常、物性集 MUMX/KMX 限定符或相态不全等问题时使用。
---

# Aspen Plus 使用与自动化避坑清单

本 Skill 聚焦**使用 Aspen Plus 本身遇到的问题**与解决经验。动手改模型或写 COM 脚本前按对应场景自查；详细推导、参数区间与实测对照表见 `references/` 三篇手册，辅助脚本在 `scripts/`。

## 场景一：模型不收敛、报错或状态显示异常（详见 `references/01`）

1. **先查物理输入合理性，不要一上来就改收敛器**：
   - 排查压力数量级笔误：`117 bar` 往往是 `1.17 bar` 漏小数点（实测造成泵扬程 1482 m、功率 131 kW 传染整条下游支路）；`101.3` 进 bar 框（应为 1.013）同理。确认 Aspen 当前「Setup → Units」单位集和你按习惯输入的单位一致。
   - 排查泵压流向：`Pump` 块出口压力设得比进口低时不会报错停机，而是算出负压升和负功率（实测 `HEAD_CAL=-85.8 m`、`BRAKE_POWER=-3.41 kW`）。降压位置应该用 `Valve` 块（`P-OUT`），不是 `Pump`。
2. **收敛硬错误与软提示分开看**：
   - 硬错误：`CVSTAT != 0`（实测未收敛模型也量出 `CVSTAT=2`，不要写死 `==1`；且必须非 `None`）或任一模块 `BLKSTAT == 1`。报错原文看模块 `Output\BLKMSG`（`Run-Status` 下没有 `ERRTXT`，长文本在 `_<runid>.sum` 的 `DSET RUN-STATUS ERRTXT`）。
   - 软告警（可用但注明）：`BLKSTAT == 2`。`CSSTAT=2`、`PPSTAT=2` 是常态；`UOSSTAT=1`、`PER_ERROR=1`（有模型量出空值 `None`）在 `CVSTAT=0` 甚至模块全 `0` 时也会出现，不能单独据此判失败。附加模式下 `doc.Engine.ControlPanel` 会报错，用遍历 `BLKSTAT` 替代即可（结果与控制面板警告列表一致）。
3. **严防“全空模型判成 0 报错”假绿勾**：
   - 从没 Run 过的 `.bkp` 里流股名和 `NSTAGE` 都在，但 `Output\RES_*` 全空、状态码全 `None`；`Run2()` 明确返回 `False` 的失败候选也会出现 77 个模块 `BLKSTAT=None`、`CVSTAT=None`。
   - **`Run2()` 成功时可能返回 `None` 而不是 `True`**：实测 Aspen Plus 41.0 OLE 服务上，`doc.Reinit()` 后 `doc.Run2()` 约 12 s 返回 `None`，但被清空的 `RES_TEMP` 全部重新算出、`CVSTAT=0`、流股填充率 100%。写成 `if not doc.Run2(): 判失败` 或 `bool(doc.Run2())` 会把成功当失败；正确写法 `ret = doc.Run2(); run_return = None if ret is None else bool(ret)`，只有明确 `False` 才是失败。
   - 必须同时检查：`Run2()` 是否明确返回 `False`、`CVSTAT is not None`、非空模块状态比例和流股 `RES_TEMP`/`RES_MASSFLOW` 填充率（0% 是空模型，不是收敛！）。撕裂流误差 `1e-14` 也不能证明塔内部没干涸。
4. **液相相稳定性提示 `BLKSTAT=2`（Phase Stability Check）四步判断**：
   - 全局 `CVSTAT=0` 且无 `BLKSTAT=1` → 各塔物料质量相对误差极小（如 0.0000%）、能量闭合差为 kW 级小量 → 塔顶馏出物送往分相器（Decanter） → 分相器自身 `status=0` 且油相目标溶剂纯度高、水含量极低（如甲苯 99.45 wt%、水 0.01 wt%）。四条全满足则提示不影响工程使用，**别为消提示乱动已收敛模型**（改前先备份）。
   - 若塔顶后没有分相设备、体系部分互溶，则提示是真实分层隐患，需查塔顶温度与回流罐分相设计。
5. **精馏塔不收敛修复套路（实测验证）**：
   - `COLUMN DRIES UP...`（干涸）：合理设 `D:F`（不超轻组分上限）、平滑合理的塔温初值 `T-EST`（塔顶低温到底板高温平滑过渡）、常压塔全塔压降 `DP-COL`（如 0.1–0.3 bar）+ 收敛算法 `NEWTON` 配 `NONIDEAL`，实测干涸塔直接降为 `BLKSTAT=0`。
   - `COMPONENT BALANCE EQUATIONS FAILED TO CONVERGE`：实测在塔内硬开三相（`NO_PHASE=3`、`L2-COMPS` 水相段 2–19 板、自由水段）配合 `AZEOTROPIC` 高回流比导致大量失败/卡死/引擎崩溃；改回**两相 V-L `NEWTON`+`NONIDEAL`**、合理 `D:F`（如 0.855–0.89）与 `BASIS_RR`（4–12 区间），并把相态分层留给塔外 `Decanter` 模块成功收敛。从三相文本改回两相时务必删净残留的 `L2-COMPS`/`L2-STAGES` 段。
   - 循环耦合与温启动：大循环回流振荡时用**断开外循环诊断法**（临时用固定边界进料替代循环回流验证塔单体收敛，再接回循环小步逼近）。大幅改结构/上次运行失败后先 `Reinit()` 清坏初值；在已收敛解附近小步扫回流比时**不要每步 Reinit**，利用上一收敛剖面温启动更快更稳。
6. **跑通后核对质量与能量闭合**：边界进料总 `kg/h` 对总出料 `kg/h`（质量守恒永远成立；脱氢等反应摩尔总数变多不是泄漏！不要把 HEAT/WORK 流股算进质量平衡）；Heater `ΔH` 对比 `QCALC`，HeatX 冷侧 `ΔH` 对比 `HX_DUTY`（先确认冷热侧 `side` 已标上，否则冷侧校验直接落空），单级压缩机流体 `ΔH` 比轴功率小约 5% 是机械效率损失而非漏热；**内置级间冷却的 `MCompr`** 内冷排热 `QNET` 带走大部分压缩热（物料净焓差只有轴功率的零头），必须按 `物料 ΔH ≈ 轴功率 WNET + 内部 QNET` 核算，不能用纯 `ΔH/功率` 比值判死。

## 场景二：建模输入与泵、换热器设计衔接（详见 `references/02`）

1. **组分与物性方法**：
   - 自创缩写组分 ID 必须对照分子式/MW/CAS 核实（`\Data\Components` 第一层是十几个分组文件夹，不是组分列表；看流股 `Output\X` 子节点名才是组分 ID；`.bkp` 搜 CAS 用完整锚点 `DSET CASN CASN`，防误匹配 `IDSET CASN (PROPERTIES)`）。
   - 非理想共沸体系确认选了对的热力学方法（如 NRTL/UNIQUAC）且关键二元对参数齐全：缺二元交互参数时 Aspen 可能只给不起眼警告、默认近似理想解而照样 `CVSTAT=0`，但分离结果全错。查 `.sum` 开头 `BINARY`/`NOT FOUND`/`DEFAULT` 提示。
2. **反应器化学计量与动力学单位**：
   - 加成酯化别多写水产物；脱氢 `C6H12 → C6H6 + 3H2` 摩尔数膨胀 4 倍漏写 `3H2` 会让压缩机/塔顶冷凝全错；酯加氢耗 **`2 H2`** 并副产乙醇，别漏乙醇或错写成水。注意 RStoic 转化率分母是“计量基准组分”。
   - RPlug/RCSTR 动力学三大单位坑：**活化能单位**（`kJ/mol` vs `kJ/kmol` 差 1000 倍，kcal 与 kJ 差 4.1868 倍）、**Arrhenius 温度温标**（必须按 K 代入 `exp(-E/RT)`，设成 ℃ 会让速率爆炸）、**速率基准**（体积基 `m³` 还是催化剂质量基 `kg-cat`，分压/浓度/摩尔分率别写错自变量）。
3. **压力参数框与热规格**：分清出口压力 `PRES` 和压降 `DP`（往压降框填想得到的出口压力数会算出负出口绝压）；换热器不要同时硬指定热负荷与出口温度造成过约束，避免显热换热器设出冷热端温度交叉。
4. **泵模拟结果用于选型时的四个陷阱**：
   - **Aspen 流股压力默认不含重力位差**！塔底液体到泵之间若没建带高差计算的管段模块，泵进口流股压力只等于塔釜设定压力。此时直接拿 `(p_流股 - p_v)/(ρg)` 算 NPSHa 会漏掉液柱静压、把 NPSHa 算成近 0。正确做法：补入上游最低液位到泵中心的高度差 `h_液柱` 并扣除吸入管阻力 `h_f`：`NPSHa = (p_容器压 - p_v)*1e5/(ρg) + h_液柱 - h_f`（若流股压力已含管段位差则不要重复加）。且 `p_v` 必须是**当前入口温度下**的饱和蒸气压，不能拿旧温度缓存的 `p_v` 算新温度（蒸气压随温度变化极敏感）。
   - 泵进口汽化率 `vap_frac > 1e-4` 为两相，混合密度不能代入单相离心泵扬程和 NPSHa 公式；`vap_frac` 为 None 时默认按液相估算必须注明“未确认相态”。
   - `HEAD_CAL` 只是块压升扬程（不含外管路 ΔZ 和 Σhf），选型总扬程应为 `H = ΔZ + Δp/(ρg) + Σhf`；块 `VFLOW` 常为 `l/min`（乘 0.06 得 m³/h）；效率 `CEFF` 是指定常数小数（如 0.56），不是样本曲线查得效率；Aspen 不替你选具体型号，须拿设计 Q/H 对照厂家 IH/CZ/ISG 样本曲线并校核 NPSHr。
   - 泵块 `IN_PRES` 是压升 ΔP（反向可为负）不是进口压力；`RHO_LIQ` 是摩尔密度（`mol/cc` 要乘 1000 才是 kmol/m³），泵内密度×MW 可能与进口流股 `m/V` 差达 24%，吸入口计算优先用进口流股 `m/V`。
5. **换热器模拟结果用于选型时的坑**：
   - **简捷 Shortcut `HeatX` 面积是循环结果**：面积 `HX_AREAC2` 本身就是按你输入的 `U`（如 850 W/(m²·K)）通过 `Q/(U·LMTD·F)` 算出来的，抄去当“选型面积”等于循环论证；且 Shortcut 里 `HX_FMTD` 常为 `1.0`，没考虑实际多管程温差校正因子 `F_t`（工程要求 `F_t≥0.75`，`F_t=0.85` 会让手算面积比 Aspen 大约 18%）。正确流程：拿 Aspen 的热负荷和进出口温度 → 自己算膜系数+污垢热阻得设计 K → 算需求面积乘 `F_t` 选标准面积并留裕量 → 校核壳管侧允许压降（Aspen 简捷压降常按固定设定值走，没按结构算流体阻力）。
   - 区分 `HeatX`（两股物料，侧标 `hot`/`cold`）与 `Heater`（一股工艺物料 + 公用工程）：热流股（`HEAT`/`WORK` 类型）无 cp/导热/粘度节点，筛工艺流股时排除；蒸汽/冷却水流量按 `Q/Δh` 焓差估算，别拿工艺物料流量代替。
6. **物性集导出（解决 `PBUB`、`cp`、导热、粘度全是 None）**：
   - Aspen 默认不在数据树写比热/导热/粘度/泡点压力（实测 121 条流股比热读到 0 条）。必须在「Properties → Property Sets」建物性集加入**混合物性代号**：`PBUB`（bar）、`MUMX`（混合物粘度，`cP`，不是纯组分 `VISC`）、`CPMX`（`cal/mol-K`）、`KMX`（混合物热导，`kcal-m/hr-sqm-K`）（按泵/换热需求配齐，泵 `p_v` 必须有 `PBUB`），挂到「Report Options → Stream → Property Sets」，**并重跑模型**才会写入 `STRM_UPP`。
   - **「限定符」页相态必须显式配 `汽相`（Vapor）与 `液相`（Liquid）两列并排**，只勾一相另一相流股物性读空，`所有相态` 展开不如显式两相稳定；在相态行第一列选 `汽相` 后，右邻空白窄格才是第二相列（右键「插入列」在相态行禁用；下拉框激活会变宽盖邻格，按 `F2` 进编辑态再点箭头选 `液相`）。
   - **在「Results Summary 表格里添加列」只在界面显示，不写数据树**，脚本照样读不到！
   - 检查物性是否齐全直接检查数值是否为 `None`——节点不存在时不报单位错误，只看错误列表为空会误判。
   - `PBUB` 路径新版本常为 `STRM_UPP\PBUB\MIXED\TOTAL`，**V11 是 `STRM_UPP\PBUB\MIXED\LIQUID`（无 `TOTAL` 层）**；`PL` 是分压目录不能当泡点压力。
   - 比热 `CPMX` 常为摩尔比热：`J/(kmol·K)` ÷ `MW(kg/kmol)` = `J/(kg·K)`；`cal/(mol·K)` 先乘 `4.1868` 再折分子量，当心 1000 倍和 4.1868 倍系数。粘度 `cP`×0.001 = Pa·s（`poise`×0.1），温差大时注意按定性平均温度取物性。

## 场景三：读 Aspen 数据树、单位换算与无界面自动化（详见 `references/03`）

1. **打开/附着方式**：
   - `.bkp` 用 `doc.InitFromArchive2(path)`（**不能喂 `.apwz`**，会报“无法打开文件 2041”）；`.apw`/`.apwz` 用 `doc.Open(path)` 或 `GetObject(path)`。
   - **数据树入口是 `doc.Tree.FindNode(...)`，不是 `doc.FindNode(...)`**：`Apwn.Document`（`IHapp`）上没有 `FindNode`，直接调抛 `AttributeError: Apwn.Document.FindNode`；打开后 `tree = doc.Tree` 取一次缓存复用，树上节点支持相对路径（如块节点 `.FindNode(r"Output\BLKSTAT")`）。`doc.Visible = False` 在打开前赋值会报 COM 2002（打开前只能设 `doc.SuppressDialogs = True`）。
   - 附着已打开窗口用 `win32com.client.GetObject(完整路径)` 或枚举 ROT moniker；`GetActiveObject("Apwn.Document")` 会报 `MK_E_UNAVAILABLE (-2147221021)`。管理员权限不一致或沙箱隔离会导致 ROT 里看不到模型。`doc.FullName` 是服务端 exe 路径不是模型路径。
   - 自己测试用 `DispatchEx("Apwn.Document")`；只读附着用户模型时**绝不调用 `doc.Quit()`**。
2. **数据树真假字段与容器值**：
   - `TEMP_OUT`/`PRES_OUT`/`MASSFLOW` 是 0/1 开关位；真值在 `RES_TEMP`/`RES_PRES`/`RES_MASSFLOW`/`RES_MOLEFLOW`/`RES_VFRAC`/`RES_VOLFLOW`；`MASSFLOW3\<组分>` 是逐组分质量流率目录。
   - **容器/数组节点 `.Value` 常为标志 `1`**（`HMX`、`PL` 等，`PL` 甚至带 `bar` 单位返回 `1`！）——读标量前检查 `Elements.Count > 0` 就跳过（对叶子节点访问 `.Elements` 会抛 COM 2010，整个判断必须包在 try/except 里），焓流率读叶子 `HMX_FLOW\MIXED`（已含流量直接求和，别再乘流量）。塔冷凝 `COND_DUTY` 常为负、再沸 `REB_DUTY` 为正；RPlug 的 `B_TEMP` 是 `1`，塔温读 `B_TEMP\1` / `B_TEMP\NSTAGE` 或流股温度。
   - 数组键值颠倒：塔 `IN_STRMID` 子项 Name=端口号 Value=流股名，`FEED_STAGE` 子项 Name=流股名 Value=板号。泵/换热器无 `IN_STRMID`，通用连接拓扑用流股 `Output\SOURCE` 和 `Output\DESTINATION`（空 SOURCE=进料边界，空 DESTINATION=产品边界），HeatX 另可读 `COLDIN/COLDOUT/HOTIN/HOTOUT`。
   - `AttributeValue(6)` 参数传整数 6（模块返回 `'Pump'` 等，流股需先判 `HasAttribute(6)` 返回 `'MATERIAL'`/`'HEAT'`/`'WORK'`）；吸收塔建在 RadFrac 上也会返回 `'RadFrac'`。类型比较统一 `.lower()`。遍历时单个 `.Name` 可能抛 `AttributeError` 要逐个 try/except。
   - `UnitString` 兼容属性/方法：`u() if callable(u) else u`。`FindNode` 找不到返回 None 要判空。COM 单次 FindNode 约 6 ms，全量含组成读取可达 40 s——迭代巡检只读少量状态节点，全量数据一次读完缓存 JSON。
3. **单位换算（逐节点按 UnitString 转）**：
   - Aspen 卡是 **IT 卡 4.1868 J** 不是 4.184：`cal/sec`→kW 乘 `0.0041868`，`gcal/hr`→kW 为 `1163.0`；用 4.184 会让所有热负荷同向偏低 0.067%。同一模型 `BRAKE_POWER` 给 `kW` 而 `HX_DUTY`/`QCALC` 给 `cal/sec`，未知单位宁返回 None 别默认乘 1。
   - 换热系数 `HX_UAVD` 常见单位 `cal/sec-sqcm-K`：乘 **`41868`** 才是 W/(m²·K)（`cm²` 当 `m²` 会把 U 缩错 1 万倍！）；`kcal/hr-sqm-K` 乘 `1.163`。温度 `K` 转 ℃ 减 `273.15`（温差 `K`/`C` 系数都是 1）。
   - ENG 单位坑：扬程 `ft-lbf/lb`（结尾是 `/lb` 不是 `/lbm`）就是英尺液柱乘 `0.3048`；密度 `lbmol/cuft` 乘 `16.01846` 得 kmol/m³；质量流量 `ton/hr` 是**美制短吨 907.18 kg/h**（公吨是 `tonne/hr` 1000 kg/h）；体积 `cum` 是立方米，`cuft` 才是立方英尺。
4. **无界面批处理与 `.bkp` 纪律**：
   - 打开前/退出前设 `doc.SuppressDialogs = True`；`doc.Saved = True` 在部分 build 上是只读属性（赋值抛 `AttributeError: Property 'Apwn.Document.Saved' can not be set`）必须包 `try/except`；再 `doc.Quit()`（实测进程还要几秒才从任务管理器消失，别当卡死急着强杀），否则隐藏的“是否保存修改”模态框会让后台进程永久卡死。
   - 批量参数候选必须**每个候选独立子进程 + 独立 `DispatchEx` + 硬超时（如 300 s）**：引擎崩溃时 COM 抛 `(-2147023170, '远程过程调用失败')`，旧实例不可复用。清理进程只杀本次新增、不在启动前 PID 集合里且 `MainWindowTitle` 为空的 `AspenPlus` 进程，绝不 `taskkill /IM` 强杀用户 GUI。
   - `.bkp` 文本是 **latin-1** 编码（禁默认 UTF-8），保留行尾单位类型码 `<20>`/`<22>`，子节分隔符 `\ \ `，初值段 `T-EST` 按 `/` 分隔板号且插在正确块段位置。`.bkp` 用连字符参数（`BASIS-RR`/`DP-COL`/`NO-PHASE`），COM `Input` 用下划线（`BASIS_RR`/`DP_COL`/`NO_PHASE`）——优先直接改 COM `Input` 节点 `Value` 并在 Run 前回读 echo 确认。
   - 正式交付前把模型保存为 `.bkp`/`.apw`/`.apwz`，**关掉当前进程重开新实例**对三个文件分别 `Reinit()` + `Run2()` 冷启动复现，确认 `CVSTAT` 和关键结果一致再交付。
5. **离线解析已运行 `.bkp` 结果段（不启动 Aspen，详见 `references/03` §6）**：
   - **入口硬闸**：`.apw` 是 OLE2 二进制（文件头 `D0CF11E0`）不能当文本读，提示用户在 Aspen 另存 `.bkp`；文件头 `FLAVOR "NO"` 且 **0 条 `DSET`** 是从没运行过的纯输入备份，必须与 `DSET STREAM`+`DSET BLOCK` 结果段硬闸一起 422 拒绝。报错消息只带文件名，别回显个人绝对路径。
   - **结果数值后的 `<U>` 不是全局单位码，而是该量纲内部的 1-based 变体序号**！`<3>` 在温度后是 `K`、压力后是 `atm`、质量流量后是 `kg/hr`。量纲号 `D` 在 `IDSET` 字段的 `<D>`（如温度 22、压力 20）里，缺省 `<U>` 回退 `UNITSET` 向量对应位；官方查表位置是 **COM 树根节点 `Unit Table`**（子节点 `.Value`=量纲号 `D`，其 `Elements` 第 `U` 项 `.Name`=单位字符串），可导出成纯常量表离线换算（与 COM 误差为 0）。`Watt`/`kg/sec`/`N/sqm` 等标签写法要与换算表键加同义别名；`MMscmh` 依赖标况基准温压不猜系数；`*`/`***` 溢出留 `None`。
   - **按位号聚合子记录**：`DSET STREAM MATERIAL <位号> <子记录>` 里位号是 `tokens[3]`（设备是 `DSET BLOCK <类型> <位号>` 的 `tokens[3]`），每条流股有 `STR_MAIN`/`RES_STR`/`STRM_XY`/`STRM_UPP` 等多条子记录，按行数算会把 121 流股数成 726 条。
   - **`LSET`/`IDSET` 递归展开**：`%REF` 嵌套引用、括号分组、空格并列；**`A & B` 是模板 `A` 按 `len(B)` 整体重复（优先级高于空格拼接，如 18 组分 & 5 属性 = 90 槽 + 1 哨兵 = `STRM_XY` 91 值）**；`( #45 )` 是 45 槽计数模板。`@L_xxx` 编号每文件会变必须实时展开，严格 `len(字段表)==len(数值表)` 才对齐；分词用带引号保护的正则防日期字符串内空格错位。
   - **关键键号（结合 `rcpropnu.dat` 官方编号表与 `dim` 判）**：`STR_MAIN` 焓取 `41142`(质量焓)/`2002`(摩尔焓)/`41143`(能量流 kW)；塔剖面在 `RAD_PRO2`（优先于 `RAD_PR2S`）中按 key `31` 板温/`32` 板压/`63` 液流/`64` 气流(后两项原值)/`62` 单级 duty(kW) 提取；功率 `BRAKE_POWER(16)→ELEC_POWER(17)`，多级压缩回退 `MCMP_RES` 的 `WNET(22)`（=各级功率和），热负荷 `QCALC(1)→QNET(1052)→HX_DUTY(944)`（键 1 须 `dim=13` 才是热负荷）；`CEFF(21)` 效率 `dim=None`；`IN_PRES`(183) 是压升非进口压；`BLKIN`/`BLKOUT` 首 token 是个数且含 UUID 杂质需按已知流股名过滤。
   - **换热器冷热侧 `side` 读 `HTX_STRM`**（键 `162` HOTIN / `163` HOTOUT / `167` COLDIN / `168` COLDOUT）：`BLKIN`/`BLKOUT` 没有 `side`，不补它换热器冷侧平衡会全部静默变成 `no_data`；且 `HTX_STRM` 常排在 `BLKIN` 后面，要全部读完后统一回填 `side`。
   - **状态码按属性键不按标签文本**：`RPTSTAT` 里有同名诱饵标签；`STATUS` 组常含 `*` 占位，只有 6 键（125~130）整组非空才采纳（完整组在 `OLDSTAT`）；`ITSTAT` 键 `115` 在 `IT` 记录；`PER_ERROR` 不参与判定不用抠。
   - **验收要走全链路 + 脱敏**：`utilities` 是 `{名字: 记录}` dict 别误按 list 校验（读取 20 秒最后入库才报类型错最冤）；`HEAT` 能流股无 `RES_STR` 不误报缺失，从 `STR_MAIN` 的 `QCALC` 取能量流，边界 `TBEGIN/TEND` 不当流股温。`.bkp` 的 `VERS` 记录含 Windows 用户名与主机名，入库/外发强制 `user` 脱敏且同时清 `source_json.origin` 与 `model_path`。
6. **多线程 COM 与 GUI 辅助操作纪律（详见 `references/03` §2.3、§5.5）**：
   - COM 节点有 STA 线程亲和：用固定**单条 STA worker 线程**队列执行，线程内 `CoInitializeEx`/`CoUninitialize` 配对，跨线程只传纯 Python 句柄和 dict；命名互斥锁（`CreateMutex`/`WaitForSingleObject`）必须**同线程取锁与释放**，且只接了部分入口时其余入口仍要错开读。
   - 桌面自动化填表用**剪贴板粘贴绕中文输入法**，每次核对单元格编辑态与行结果防触发批量粘贴弹「多个属性」「重复 ID」模态框吞掉后续点击；**切勿强杀正在与 Aspen 做 GUI/剪贴板交互的脚本进程**（会把 Aspen 主线程永久卡成未响应，只能重开实例），窗口标题读取用 `SendMessageTimeoutW` 加超时防阻塞。

## 自带辅助脚本速查

| 脚本 | 作用 | 常用命令 |
|---|---|---|
| `scripts/aspen_check.py` | Aspen 收敛只读体检，严格区分 ok / warning / error / empty（防全 None 假绿勾） | `python scripts/aspen_check.py --file D:\models\plant.bkp --run`（加 `--attach` 只读附着已开模型；`--self-test` 离线自测） |
| `scripts/aspen_flowsheet_audit.py` | 直接从 Aspen（或离线 JSON）审计全厂与逐模块物料闭合、泵负压/两相/NPSHa 缺物性提醒、简捷换热器循环面积与温度交叉 | `python scripts/aspen_flowsheet_audit.py --file D:\models\plant.bkp --run`（可加 `--static-head-m 8 --suction-loss-m 1.5` 补算液柱净正吸入压头；`--self-test` 离线自测） |
