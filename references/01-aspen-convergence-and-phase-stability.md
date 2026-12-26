# 01｜Aspen 运行状态判读、假绿勾与自动化运行边界

> **面向开发者**：本手册服务于**用代码/AI 自动化读取或驱动 Aspen Plus 的软件开发**，不教工艺调参（怎么设回流比、`D:F`、初值曲线、相态个数属于化工工艺范畴，应由用户或工艺逻辑决定）。
> 软件在自动化场景里最需要做对的一件事是：**判断当前模型到底有没有跑出可用结果，绝不把「空表」「失败态」包装成绿勾，也绝不把正常软告警误杀成报错。**
> 以下状态码与行为均在真实模型（含 Aspen Plus 41.0 / V11 文本备份与在线 COM）上实测核对。

## 1. 软件自动化操作模型的两条安全边界

### 1.1 不要为了拿「绿勾」在后台悄悄改用户的工艺参数
用户把模型交给读数/转换软件时，默认期望模型定义不被篡改。收敛好坏由工艺输入决定；软件的责任是**如实读出 `CVSTAT`、`BLKSTAT` 和 `BLKMSG`**，而不是后台自动去改回流比、压力或塔规格凑出一个 `CVSTAT=0`。
- 如果用户显式调用你的「参数寻优 / 批量试算」功能，也必须在副本或自有实例（`DispatchEx`）上改参数，用完不保存用户原文件（见 `references/03` §5.1、§5.2）。
- 每次改 `Input` 节点后，在触发运行前先**回读 echo**（见 `references/02` §1.3），确认写入真正生效再 `Run`。

### 1.2 `Reinit()` 会清空结果——软件必须处理好「清空后重跑失败」
- `doc.Reinit()`（初始化）会把上次运行结果清掉（实测 `RES_TEMP` 立即变回 `None`）。这对清除坏初值是必要的，但对软件意味着：**从 Reinit 到下一次 Run 成功之间，数据树里是没有有效结果可读的**。
- 典型翻车场景：软件改了参数 → `Reinit()` → `Run2()` 失败返回 `False` → 77 个模块 `BLKSTAT` 与 `CVSTAT` 全是 `None`。如果软件随后还把这些空 `None` 当成新快照存进缓存或数据库覆盖上一次的好工况，就把可用数据毁掉了。
- **正确做法**：发起 `Run` 前若执行了 `Reinit()`，要把本次运行结果打上独立的运行批次/时间戳标识；重跑失败（`severity == "empty"` 或 `"error"`）时只报告失败状态，不静默顶替已确认可用历史快照。

## 2. 数据树状态码与模块状态对照（软件判据表）

读取路径：
- 全局状态码：`\Data\Results Summary\Run-Status\Output\<状态码名>`；
- 模块状态：`\Data\Blocks\<位号>\Output\BLKSTAT`；模块提示/错误原文：`\Data\Blocks\<位号>\Output\BLKMSG`。

| 字段 | 常见实测值与真实含义 | 软件判断怎么用 |
|---|---|---|
| `RSTAT` | 几乎恒为 `0` | **无区分度**，不要拿它当收敛标志 |
| `CVSTAT` | `0` 正常；非 `0`（如 `1`、`2`）为未收敛/收敛错误（优化或未调通分离模型实测出现 `CVSTAT=2`） | **硬判据之一**：`CVSTAT` 非 `None` 且 `!= 0` 判 `error`；**不要写死 `== 1`** |
| `CSSTAT`、`PPSTAT` | `0` 或 **`2`** | **`2` 是常态**：完全正常收敛的模型也常是 `2`，看到 `2` 不要误报模型错误 |
| `UOSSTAT` | `0` 或 `1` | `1` 在 `CVSTAT=0`、模块 `BLKSTAT` 全 `0` 的正常模型上也会出现，**不能单独判死** |
| `PER_ERROR` | `0`、`1` 或 `None` | **不可靠**：实测有 `PER_ERROR=1` 但 `CVSTAT=0` 且几十台模块 `BLKSTAT` 全 `0` 的模型，也有量出 `None` 的情况；**只记录展示，不参与硬判** |
| `SENSSTAT` | `0` 或 `2` | 灵敏度分析状态标记；未跑灵敏度分析时不是 0 也不代表流程错误 |
| `ITSTAT` | 正常完成常为 `4`；未收敛或不同运行类型也可为 `0` / `4` | 只记录，收敛与否交给 `CVSTAT` 和 `BLKSTAT` |
| 模块 `BLKSTAT` | `0` 正常；`1` **硬错误**；`2` **软告警** | 只有 `1` 属于模块硬错误；`2` 数据可用但应在结果上标 `warning` 并附 `BLKMSG` |

操作层面的三个实测坑：
1. **Run-Status 数据树节点下没有 `ERRTXT` 子节点**：别在 COM 树里 `FindNode(r"...\Run-Status\Output\ERRTXT")` 找全局报错文本（返回 `None`）。报错文字去模块 `BLKMSG` 读；全局文本摘要在模型同目录 `_<runid>.sum` 文件的 `DSET RUN-STATUS ERRTXT` 段（离线 `.bkp` 里的 `DSET RUN-STATUS ERRTXT` 也可解析）。
2. **Control Panel 接口在 attach 态会报错**：`doc.Engine.ControlPanel` 在附加（attach）到已开模型时抛 COM 异常。实测逐模块统计 `BLKSTAT == 2` 得到的模块名单与控制面板 “completed with warnings” 列表**完全一致**——用 `BLKSTAT` + `BLKMSG` 遍历最稳。
3. **`BLKSTAT = 2` 的液相相稳定性提示（`PROBLEM(S) ENCOUNTERED DURING PHASE STABILITY CHECK`）按软告警处理**：这类消息在部分互溶体系（如含水共沸体系）的已收敛模型上非常常见（`CVSTAT=0`、物料闭合正常）。软件正确的分级是：`severity = "warning"`、原文保留 `BLKMSG` 展示给用户；**不要把它升级为硬错误 `error`，也不要擅自改用户模型去消除提示**。它是否影响具体分离指标属于工艺判断，由使用者决定。

## 3. 两大「假绿勾」与 `Run2()` 返回值两面坑

### 3.1 为什么 `count(BLKSTAT == 1)` 会给出致命的假绿勾
1. **从没 Run 过的模型**：模型文件里流股位号、塔板数 `NSTAGE`、进料位置一应俱全，但 `Output\RES_TEMP` / `RES_MASSFLOW` 全不存在，`BLKSTAT` 与 `CVSTAT` 全是 `None`。统计 `BLKSTAT == 1` 得到 **`0` 个错误**——于是一张全空表被判成「运行成功」。
2. **`Run2()` 明确失败返回 `False` 的模型**：批量测试中大量候选 `Run2()` 几秒内返回 `False`，随后读到全部模块 `BLKSTAT = None`、`CVSTAT = None`，同样算出 **`0` 个报错块**。
3. **反过来：`Run2()` 成功时也可能返回 `None` 而不是 `True`**：实测在 **Aspen Plus 41.0 OLE 服务**上，`Reinit()` 后 `Run2()` 约 12 s 返回 **`None`**，但所有 `RES_TEMP` 全部重新算出、`CVSTAT=0`、流股填充率 100%。若写 `if not doc.Run2(): 判失败` 或 `run_return = bool(doc.Run2())`，会把一次成功求解误判为失败。

**`Run2()` 返回值正确写法**：
```python
ret = doc.Run2()
# 只有明确 False 才是启动/求解失败；None 视为「无返回值」，交给状态码与填充率判
run_return = None if ret is None else bool(ret)
```

### 3.2 推荐的四步软件判级顺序（可直接照搬）
```python
def classify_run(codes, block_statuses, stream_fill_rate, run_return=None,
                 min_fill_rate=0.5, nonnull_block_ratio=0.5):
    """返回 severity: 'ok' | 'warning' | 'error' | 'empty'（empty 也是不可用）。"""
    cv = codes.get("CVSTAT")
    nonnull_blocks = sum(1 for s in block_statuses.values() if s is not None)
    total_blocks = max(1, len(block_statuses))

    # ① Run2 明确返回 False，或状态码与模块状态几乎全 None、流股填充率为 0：未产出结果
    if run_return is False:
        if cv is None and nonnull_blocks / total_blocks < 0.5:
            return "empty"
        return "error"
    if cv is None and (nonnull_blocks / total_blocks < nonnull_block_ratio or stream_fill_rate < 0.05):
        return "empty"

    # ② 硬错误：CVSTAT 非 0（含 2）或任一模块 BLKSTAT == 1
    if (cv is not None and int(cv) != 0) or any(s == 1 for s in block_statuses.values() if s is not None):
        return "error"

    # ③ 软告警：模块 BLKSTAT == 2（CSSTAT=2/PPSTAT=2 本身不算模块告警，看 BLKSTAT）
    if any(s == 2 for s in block_statuses.values() if s is not None):
        return "warning"
    return "ok"
```
其中流股填充率 `stream_fill_rate` 建议只统计**物料流股**的 `RES_TEMP`/`RES_PRES`/`RES_MASSFLOW` 三个叶子非空比例（注意能流股 `HEAT`/`WORK` 本来就没有物料流量，见 `references/02` §4），别拿容器开关位（`TEMP_OUT` 等）凑填充率。离线库一致性要求高的软件应把 `severity="empty"` 同样视为不可用结果，并在 `converged` 字段语义上与状态分级保持一致（避免库里 `severity="empty"` 却标 `converged=True`）。

### 3.3 撕裂流（Tear Stream）误差不能当收敛开关
如果你的软件解析 `.sum` 或收敛记录做辅助判断，注意两条实测教训：
- **撕裂误差极小不代表塔内部没报错**：实测撕裂流误差为 `1e-14` 量级时，内部精馏塔仍可能 `BLKSTAT=1`（如塔干涸或组分平衡方程未收敛）——外层撕裂流数值不再变化，不代表每个设备内部方程解成功。
- **某个撕裂记录 `ERR > ERR_TOL` 也不一定代表全局未收敛**：实测有 `ERR = 1.656 > ERR_TOL = 0.0393` 但 `CVSTAT = 0` 的收敛样本；Aspen 内部按缩放残差判停，且部分 `.sum` 汇总列是缩放 `10^4` 倍后的显示值。**软件的收敛判据以 `CVSTAT` 与 `BLKSTAT` 为准**，撕裂数据只做参考展示。

## 4. 离线文件（不启动 COM）层面的状态判读补充
直接读 `.bkp` 文本时，没有 `doc.Run2()` 返回值可用，状态判读要额外注意三点（具体语法展开与键号详见 `references/03` §6）：
1. **文件头 `FLAVOR "NO"` 且无 `DSET STREAM`/`DSET BLOCK` 结果段**：是根本没运行过的纯输入备份，直接判「输入文件（未运行）」拒绝导入结果库，绝不能给一个空快照绿勾。
2. **离线状态码来源陷阱**：`RUN-STATUS` 里 `STATUS` 记录带大量 `*` 占位值，`RPTSTAT` 等段又有同名诱饵标签——必须按官方属性键（`CVSTAT=126`、`UOSSTAT=125`、`CSSTAT=128`、`RSTAT=130` 等）取值，且 6 键组只在整组都是非空整数时才采纳，用 `OLDSTAT` 等完整组优先。状态码缺失时宁可标 `warning` 并提示「无运行状态记录」，不给默认绿勾。
3. **离线判级同样以 `judge` 型规则为核心**：用解析出的状态码与 `BLKSTAT`/`BLKMSG` 走和第 3.2 节一致的判级逻辑，使同一份模型「在线 COM 读」与「离线 `.bkp` 解析」得到相同的 `severity` 结论。
