# chem-design-automation-pitfalls

> **Aspen Plus 修模收敛 与 Casebook 联动的实战避坑手册 + Agent Skill**

## Overview (English)

A battle-tested **Agent Skill and reference handbook** for chemical engineering flowsheet simulation and design automation on Windows, focusing on **Aspen Plus** troubleshooting and **Casebook** integration:

- **Aspen Plus model repair & convergence**: physical input typos cascading through pressure chains (e.g. `117 bar` vs `1.17 bar`, reverse pumps with negative head/power), distinguishing hard errors (`CVSTAT`, `BLKSTAT=1`) from soft warnings (`BLKSTAT=2` phase stability) and empty/unrun "false-green" states, converging hard-to-solve columns with two-phase V-L + external decanters instead of fragile 3-phase runs, and headless COM / `.bkp` automation traps (`.apwz` not accepted by `InitFromArchive2`, `Run2()` returning `False`, hidden save-dialog hangs on `Quit()`, RPC engine crashes isolated via per-candidate subprocesses).
- **Casebook ↔ Aspen bridge & selection limits**: live attach semantics (Casebook only reads already-open, already-run models), fake scalar nodes vs `RES_*` leaves, container nodes returning `1`, IT-calorie (`4.1868 J`) vs thermochemical calorie (`4.184 J`), `IN_PRES` being ΔP and `RHO_LIQ` being molar density, missing `STRM_UPP` property sets (`PBUB` path differing between V11 and V12+), why native pump and heat-exchanger "selection" outputs are not design deliverables (circular Shortcut areas, missing `cp/k/μ` with misleading `unit_gaps=[]`, `1.1×H` ceiling-rounded head), and SQLite `save_snapshot` / `model_hash` / `inherit_pv` pitfalls.

All examples are fully anonymized and generalized. The guides and `SKILL.md` body are written in Chinese; reusable helper scripts live in `scripts/` with built-in cross-platform `--self-test` suites.

---

## 中文目录与内容导航

仓库围绕**Aspen 踩坑（核心）**和 **Casebook 踩坑（与 Aspen 联动的接口与选型）**两条主线展开：

| 文件 | 内容重点 |
|---|---|
| **[SKILL.md](SKILL.md)** | 给 AI Agent 挂载的技能卡：6 大节可执行红线清单（无界面改 Aspen、判收敛、相稳定性处理、Casebook 读取与选型检查）。 |
| **[references/01-aspen-model-repair-and-convergence.md](references/01-aspen-model-repair-and-convergence.md)** | **Aspen 核心踩坑**：① 压力链 `117 bar` 笔误传染、泵当阀用出现负扬程/负功率；② `CVSTAT`/`BLKSTAT` 正确判读（`UOSSTAT=1`/`PER_ERROR=1` 不一定失败，`Run-Status` 无 `ERRTXT`）；③ 相稳定性告警四步核查法；④ 8 批修模实测总结（干涸塔 `NEWTON`+`T-EST` 收敛、硬开三相失败改两相+塔外分相、隔离撕裂循环诊断、温启动与 `Reinit` 边界）；⑤ 无界面 COM 十大坑（`InitFromArchive2` 不支持 `.apwz`、`Run2()` 返回 False 导致 77 块全 None 假绿勾、隐藏保存框卡死 `Quit()`、子进程隔离 RPC 崩溃、`.bkp` latin-1 编码、三格式冷启动复核）；⑥ 组分缩写 ID 与反应化学计量核对。 |
| **[references/02-casebook-aspen-reader-pitfalls.md](references/02-casebook-aspen-reader-pitfalls.md)** | **Casebook 读 Aspen 接口坑**：只读附着机制（`GetObject` vs `GetActiveObject` 报 `MK_E_UNAVAILABLE`、管理员权限/ROT 沙箱隔离、`doc.FullName` 是 exe 路径）、COM 遍历性能与 `Elements.Count>0` 容器节点返回 `1`（`PL` 假 bar 单位）、流股 `TEMP_OUT` 开关位与 `RES_*` 真值表、`B_TEMP`/`HMX_FLOW` 口径、`SOURCE/DESTINATION` 拓扑与 `IN_STRMID`/`FEED_STAGE` 键值颠倒、`Heater` 的 `side=""`、IT 卡 `4.1868` 与 ENG 单位别名、泵 `IN_PRES` 是压升且 `RHO_LIQ` 是摩尔密度、`PBUB` 物性集挂载与 V11/V12+ 路径差异。 |
| **[references/03-casebook-selection-and-storage-limits.md](references/03-casebook-selection-and-storage-limits.md)** | **Casebook 选型与入库边界**：为什么原生泵/换热器选型不能直接交差（台账定位、`selection_head_m` 向上取整到整数米、NPSH 三态与泡点 `NPSHa≈0` 物理警报、两相门禁 vs `vap_frac=None` 按液相估算留 warning、HeatX 面积是 `Q/(U_input·LMTD·F)` 循环结果、121 条流股 cp 读到 0 条但 `unit_gaps=[]`、`mu_cp` 字段名实为粘度 cP、`F_t` 与允许压降 L2 差异）；管道模块保留边界（缺格不插值 `None`、`t<D/6`、死规则 V1）；SQLite `cases.db` 隔离与在线备份、`model_hash` 按磁盘文件哈希的顺序陷阱、`inherit_pv=True` 继承旧温度下 `p_v` 的隐患。 |

## 辅助脚本（`scripts/`）

两个脚本都遵循**纯函数核心与平台依赖解耦**：自测部分只用 Python 标准库，Windows / Linux（含 GitHub Actions CI）均可直接运行。真正连接 Aspen 或查询数据库时再使用对应入口。

### 1. Aspen 收敛只读体检：`scripts/aspen_check.py`

检查一个 `.bkp` 文件或已打开的 Aspen 模型，严格区分 `ok` / `warning`（相稳定性软告警等）/ `error` / `empty`（未运行或全 None）：

```powershell
# 离线自测（纯 Python 逻辑，跨平台可跑）
python scripts/aspen_check.py --self-test

# Windows 本机有 Aspen：无界面加载 .bkp，先 Reinit 并 Run 一次再检查（独立 DispatchEx 实例，自动退出）
python scripts/aspen_check.py --file "D:\models\plant.bkp" --run --json result.json

# 只读取已保存结果、不重新运行（默认）
python scripts/aspen_check.py --file "D:\models\plant.bkp"

# 附着桌面上已打开且已运行过的模型（只读，绝不 Quit 用户窗口）
python scripts/aspen_check.py --attach "D:\models\plant.apw"
```

退出码约定：`0` = `ok` 或 `warning`（数据可用）；`2` = `error` 或 `empty`（硬错误或没跑出结果）；`1` = 脚本自身运行异常。

### 2. Casebook 快照 / 工况库选型审计：`scripts/casebook_audit.py`

不启动 Aspen、不依赖第三方库，专门抓以下问题：
- 收敛快照是否“假绿勾”（`cvstat` 为空、流股数值填充率极低）；
- 按物料流股计算的逐模块物料平衡异常（自动排除热流股）；
- 泵的反向负压升/负功率、`vap_frac=None` 静默按液相、`vap_frac>1e-4` 两相、缺 `p_v` 导致 NPSHa 未知、泡点近似 0 NPSH 警报；
- 换热器的“循环面积”（`area_m2` 与 `Q/(U_design·LMTD·F)` 完全吻合，证明只是反抄 Aspen 给定 U 算出的面积）、`unit_gaps=[]` 但 `cp`/`λ`/`μ` 实际缺失、温差校正因子 `F_t` 过低；
- 同时支持直接读 `snapshot.json` 或只读连接 Casebook 的 `cases.db`：

```powershell
python scripts/casebook_audit.py --self-test

# 方式 A：读 Casebook 快照 JSON
python scripts/casebook_audit.py snapshot.json --hx-props hx_props.json

# 方式 B：只读模式连接 Casebook SQLite 工况库（mode=ro，不锁不写库）
python scripts/casebook_audit.py --db "path/to/Casebook/data/cases.db" --case-id 12
python scripts/casebook_audit.py --db "path/to/Casebook/data/cases.db" --latest
```

## 作为 Agent Skill 使用

将本仓库放入你的 AI 编码/办公助手的技能目录即可自动识别 `SKILL.md`（例如支持 `skills` CLI 的环境）：

```bash
npx skills add DonkeyHeng/chem-design-automation-pitfalls

# 或者手动 clone 到通用技能目录：
git clone https://github.com/DonkeyHeng/chem-design-automation-pitfalls.git ~/.agents/skills/chem-design-automation-pitfalls
```

## 开源许可

MIT License，详见 [LICENSE](LICENSE)。手册中的 Casebook 机制分析基于其 v1.11.1（2026-12-25 代码结构）公开可见的行为与接口核对整理；Aspen Plus 为 AspenTech 商业软件，本仓库与其官方无任何隶属关系。
