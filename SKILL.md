---
name: chem-design-automation-pitfalls
description: 化工流程模拟与设计自动化避坑指南，专注 Aspen Plus 修模收敛（COM/.bkp 无界面操作、相稳定性告警、塔干涸、压力/泵输入笔误）与 Casebook 联动（字段陷阱、单位换算、物性集缺失、泵与换热器选型边界、SQLite 工况库入库）。处理 Aspen Plus、Aspen COM、bkp 修模、RadFrac 不收敛、Casebook 读取或设备选型任务时使用。
---

# Aspen Plus 与 Casebook 自动化避坑红线清单

动手改 Aspen 模型或用 Casebook 导结果之前，按下面顺序自查。详细的推导、实测对照表和源码行级解释见 `references/` 三篇手册；自带两个带 `--self-test` 的辅助脚本。

## 1. 先查物理输入，再调塔算法
- **扫一遍压力链数量级**：`117 bar` 这类数值很可能是 `1.17 bar` 笔误（本例导致泵扬程 1482 m、管路 117 bar 传染）。`101.3` 进 bar 框、`0.1` MPa 进 bar 框同理。压力异常不解决，调 `CONV-METH` 都是白费。
- **泵不能当阀用**：`Pump` 出口设定压力低于进口压力时不会报错停机，而是输出**负压升和负功率**（实测 `HEAD_CAL=-85.8 m`、`BRAKE_POWER=-3.41 kW`）。需要降压的工艺位置应该改用 `Valve` 块（参数 `P-OUT`）。
- **改块类型要三处同步**：`.bkp` 文本里 `? BLOCK <类型> <位号>` 头、`? FLOWSHEET` 里的 `BLKTYPE`/`MDLTYPE`、参数段参数名（泵 `PRES` vs 阀 `P-OUT`）必须一起改。`.bkp` 用 **latin-1** 读写，别用 UTF-8。

## 2. 收敛判断：严防“全是 None 却判 0 报错”
- **硬错误**：`CVSTAT != 0` 或任一模块 `BLKSTAT == 1`。
- **软告警（可用但注明）**：`BLKSTAT == 2`（如相稳定性提示）。`CSSTAT=2`、`PPSTAT=2` 是常态；`UOSSTAT=1`、`PER_ERROR=1` 在 `CVSTAT=0` 甚至全部块 `BLKSTAT=0` 时也会出现，**不能单独判失败**。
- **假绿勾陷阱**：当 `Run2()` 返回 `False`（或从没 Run 过模型）时，所有块 `BLKSTAT=None`、`CVSTAT=None`，按 `status==1` 统计会得到 `err=0`！必须同时判 `CVSTAT is not None`、块状态非 None 比例、流股 `RES_*` 数值填充率（0% 是 `empty` 不是 `ok`）。
- **撕裂流误差 1e-14 不代表塔没干涸**；`ERR > ERR_TOL` 个别 `INFO-VAR` 列也不代表 Aspen 判不收敛（有实测 `1.656 > 0.0393` 而 `CVSTAT=0`）。错误原文看块 `Output\BLKMSG`（`Run-Status` 下没有 `ERRTXT`，`doc.Engine.ControlPanel` 在附加态报错）。

## 3. 相稳定性提示与塔收敛修复套路
- **液相相稳定性 `BLKSTAT=2` 四步核查**：`CVSTAT=0` → 各塔物料质量闭合（如误差 0%）与能量闭合 → 看塔顶物流是否送往分相器 → 看下游分相器 `status=0` 且油/水相分离纯度正常。水 + 环己烷/甲苯部分互溶体系若分相本就在塔外完成，**不要为消提示硬改收敛参数**。
- **优先“塔内 V-L 两相 + 塔外 Decanter”**：实测硬开 `NO_PHASE=3`（配 `L2-COMPS` 2–19 板、`BLKOPFREWAT=YES`）的几十组候选大量失败/卡死/引擎崩溃；改回两相 `NEWTON` + `NONIDEAL`、合理 `T-EST` 初值、`DP-COL`、`D:F` 和 `BASIS_RR`（4–12 区间）后收敛。改回两相时 `.bkp` 里残留的 `L2-COMPS`/`L2-STAGES` 段务必删干净。
- **外循环耦合拆开查**：用固定边界流股临时替换循环进料（isolate tear loop）确认塔单体收敛，再接回循环小步扫参。
- **`Reinit()` 时机**：改块类型、大改压力/板数/三相切换后必须 `Reinit()`；在一条已收敛解附近小步扫回流比时**不 `Reinit()`**，复用上一工况温启动剖面收敛更快。

## 4. 无界面 COM 自动化纪律
- **按格式选 API**：`.bkp` 用 `doc.InitFromArchive2(path)`（喂 `.apwz` 会报“无法打开文件 2041”）；`.apw`/`.apwz` 用 `doc.Open(path)` 或 `win32com.client.GetObject(path)`。
- **新实例与 Quit 防挂**：自己跑测试用 `DispatchEx("Apwn.Document")`，退出前设 `doc.Saved = True`（防隐藏窗口弹“保存修改”框永久挂死）再 `doc.Quit()`；附着用户已打开的模型时**绝不 `Quit()`**。
- **批量参数实验用子进程隔离**：每个候选独立 Python 子进程 + 独立 `DispatchEx` + 硬超时（如 300 s）。实测引擎崩溃会抛 `(-2147023170, '远程过程调用失败')`，换子进程新实例后后续候选可继续成功。清理进程只杀本次新增的、命令行/窗口标题属于自动化后台的 `AspenPlus` 进程，别一刀切误杀用户 GUI。
- **正式交付做冷启动复现**：保存 `.bkp`/`.apw`/`.apwz` 后**关掉重开**，`Reinit()` + `Run2()` 验证三种文件都能复现收敛，再作为交付件。

## 5. Casebook 读取层避坑（与 Aspen 交互时）
- **只读附着语义**：Casebook `LiveReadService` / `--read` 只读 Aspen 里**已打开且已 Run** 的结果，不会替你 Run/Reinit/Save。必须先在 Aspen 里求解保存，再读。附着已开模型走文件路径 moniker（`GetObject(path)` 或枚举 ROT），`GetActiveObject("Apwn.Document")` 会报 `MK_E_UNAVAILABLE (-2147221021)`；管理员权限和沙箱 ROT 隔离会导致“看得到窗口读不到模型”。
- **假字段与容器标志**：流股 `TEMP_OUT`/`PRES_OUT`/`MASSFLOW`/`DUTY_OUT` 是开关位（0/1），真值在 `RES_TEMP`/`RES_PRES`/`RES_MASSFLOW`/`RES_VFRAC`/`RES_VOLFLOW`（`l/min`→m³/h 乘 `0.06`）。容器/目录节点（`HMX`、`PL`）`.Value` 返回 `1`（`PL` 甚至带 `bar` 单位）——跳过 `Elements.Count > 0` 的节点，焓流率读 `HMX_FLOW\MIXED`（已含流量可直接求和）。
- **连接拓扑**：泵/换热器没有 `IN_STRMID`（只有塔有），通用连通用流股 `SOURCE`/`DESTINATION`；塔 `IN_STRMID`（Name=端口，Value=流股名）与 `FEED_STAGE`（Name=流股名，Value=板号）Name/Value 语义相反；`Heater` 连接的 `side` 是空字符串（`HeatX` 才是 `hot`/`cold`），筛侧线流股要排除 `stream_type == 'HEAT'` 的热流股。
- **单位与物性集**：Aspen 卡是 IT 卡 **4.1868 J**（`cal/sec=0.0041868 kW`），用 4.184 会整体偏低 0.067%。`HX_UAVD` 常为 `cal/sec-sqcm-K`（×41868 = W/(m²·K)），面积真值在 `HX_AREAC2`（`HX_AREAC` 常空）；ENG 单位 `ft-lbf/lb`（少 m）和 `lbmol/cuft` 易漏配。
- **泵块字段反直觉**：`IN_PRES` 是**压升 ΔP**（反向工况为负），不是进口压力；`RHO_LIQ` 是**摩尔密度**（`mol/cc`×1000=kmol/m³，或 kmol/m³×MW），且泵内密度与进口流股 `m/V` 可能差 24%，算 NPSHa 用进口流股 `m/V`。
- **`PBUB` / `cp` / `λ` / `μ` 默认不在数据树**：必须建「物性集」并挂到「报告选项→流股→物性集」再重跑，才会写进 `STRM_UPP`；只在结果摘要表加列，Python 读不到。`PBUB` 路径在 V12+ 是 `STRM_UPP\PBUB\MIXED\TOTAL`，**V11 是 `STRM_UPP\PBUB\MIXED\LIQUID`（无 TOTAL 层）**。

## 6. Casebook 选型与 SQLite 入库边界
- **泵选型不能直接用原生输出交差**：它是“台账记录器”，选扬程时若传 `dz=0, hf=0` 就只是 Aspen 压升 ×1.1，**且 `selection_head_m` 按 `1.1×H` 用 Decimal `ROUND_CEILING` 向上取整成整数米**（`14.05→15 m`）。NPSH 缺 `p_v` 或 `NPSHr` 一律 `unknown`；泡点进料 `PBUB≈p_in` 会算出 `NPSHa=0.0 m`（无过冷度警报，检查静液位/过冷而非造假）。两相（`vap_frac > 1e-4`）拒算 NPSH/设计功率；`vap_frac=None` 不拒算只留 warning“暂按液相估算”（导出别漏 `warnings` 列）。
- **换热器原生面积是循环结果**：Casebook 的 `area_m2` 直接来自 `HX_AREAC2`，简捷模型中它本身就是 `Q/(U_input·LMTD·F)` 算出来的（如 U_input 全为 850 W/(m²·K)）。与手算面积不一致常因 `U` 来源（指定 U vs 膜系数推 K）、`F_t`（Aspen Shortcut 常给 `HX_FMTD=1.0`，手算多管程要乘 `F_t≥0.75`）、`HeatX`/`Heater` 混排或 L2 压降校核（允许压降超标判 `fail`）。
- **物性缓存三件套**：`unit_gaps=[]` **不代表物性齐全**（节点不存在时 `unit_gaps` 也是 `[]`），必须检查 `cp_jkgk`/`k_wmk`/`mu_cp` 三个值非 None（实测默认模型 121 条流股 `cp` 读到 0 条）。`save_hx_props` 只入库 `mu_cp`（是**粘度 μ，单位 cP**，不是 μ×cp！）、`cp_jkgk`、`k_wmk`、`source` 四个键，其他键静默丢弃。
- **SQLite 入库**：默认 `data/cases.db` 共享，实验用 `CASEBOOK_DB` 隔离；备份用 `sqlite3.Connection.backup()` 而非 `shutil.copy`。`save_snapshot` 每次新增 `case_id` 行，但 `model_hash` 按 `model.path` 当前磁盘文件内容算——**先落盘保存模型再入库**，别把内存新结果的 path 指向未保存的旧文件。默认 `inherit_pv=True` 会按同路径从历史工况继承泵 `p_v`——**温度变了以后 `p_v` 会过时**，改过温度/压力参数后建议 `inherit_pv=False` 并重新读 `PBUB`。

## 自带脚本速查

| 脚本 | 用途 | 快速命令 |
|---|---|---|
| `scripts/aspen_check.py` | 无界面或附着式读取 Aspen 收敛状态，防 None/empty 误判（Windows + Aspen，支持 `--run`） | `python scripts/aspen_check.py --file D:\models\plant.bkp --run` / `python scripts/aspen_check.py --self-test` |
| `scripts/casebook_audit.py` | 离线审计 Casebook 快照 JSON 或 SQLite `cases.db`：物料闭合、泵 NPSH/反向/两相、换热器循环面积与物性缺失 | `python scripts/casebook_audit.py snapshot.json` / `python scripts/casebook_audit.py --db cases.db --case-id 12` / `--self-test` |
