# 03｜Casebook 设备选型边界、物性缓存与 SQLite 入库坑

> 核心结论先说在前面：Casebook 的**物料/能量衡算、流股与管道水力计算、台账记录**做得扎实；但它的**泵和换热器“选型”本质上不是完整选型设计**，未经人工水力/厂家样本校核就把它的原生输出表导出来当正式成果，很容易被打回来重做（本人在一次设计竞赛交付中就因这个被当场指出“泵和换热器的选型很糟糕”，最终把原生选型文件删了，改为手算 + 只保留 Casebook 的衡算部分）。
> 下文结合 Casebook 源码（v1.11.1+，`app/design/pump.py`、`pump_selection.py`、`pump_line.py`、`app/aspen/reader_props.py`、`app/store/db/`）逐条解释为什么。

## 1. 泵选型：为什么 Casebook 原生结果不能直接交差

### 1.1 源码定位：它是“决策台账”，不是“选泵器”
`app/design/pump_selection.py` 顶部 docstring 写得非常坦诚：

> “台账只记『选了什么』，不宣称『选得对不对』。”

它的选型功能接收用户录入的 `型号/名称/台数/材质/NPSHr` 等台账字段，然后在 `compute_view` 里拿一个扬程乘系数做展示。它**不会**去数据库检索泵产品样本，也**不会**自动生成类似 `IH80-50-200` 或 `CZ40-200` 的真实型号。
如果你（或者让 AI 替你）直接读它的 JSON/Excel 导出，再自己在旁边编一列“参考系列：IH 化工泵”，交到竞赛或评审手里就很容易被看穿：参考系列文字不是选型结果，具体型号、叶轮直径、电机型号、效率曲线点全都没有。

### 1.2 扬程只是块进出口压升 × 1.1，而且 `selection_head_m` 会向上取整
`app/design/pump.py` 中的关键规则：

- 裸调用 `compute_view(design={"dz_m": 0.0, "hf_m": 0.0})` 时，外部管网几何高差 `dz` 和管路阻力损失 `hf` 全部按 0 传入，算出的“扬程”就是 Aspen 泵块的压升扬程 `HEAD_CAL`（即 Δp/(ρg)），乘个 1.1 裕量——**没有真实管路长度、管件局部阻力、高位槽标高的扬程是不成立的**。
- 源码里的取整细节（`pump.py:68-85`）：`selection_head_m(head_m, margin=1.1)` 先把扬程按 9 位小数收敛吸收浮点噪声，然后用 **`Decimal` 乘 1.1 再 `ROUND_CEILING` 向上取整为整数米**！
  - 例如压升扬程 `12.77 m`，`1.1 × 12.77 = 14.047 m`，Casebook 选型扬程列会直接显示 **`15 m`**（整数）！
  - 如果你拿 Excel 公式 `=1.1*H` 去核对 Casebook 导出的选型扬程，会发现每行都差零点几米——这不是 Casebook 算错，是它按整数米向上取整了。
  - 若给了 `lines`（管道段台账），它走的是管段逐段 `dz + hf + partial_head` 汇总口径，而不是简单的 `HEAD_CAL + dz + hf`。
- `head_m <= 0`（反向自流或压降段）时 `selection_head_m` 直接返回 `None`，`pump_line` 也会标记 `reverse=True` 并说明“反向自流（head<=0）：功率公式不适用”——别把反向泵的负压升取个绝对值硬套公式。

### 1.3 NPSH 判定三态与“泡点进料 NPSHa≈0”的物理警报
Casebook 的 `npsh_available_m(p_in_bar, p_v_bar, rho_kgm3, vap_frac)` 公式为：

```
NPSHₐ = (p_进口 − p_v) × 10⁵ / (ρ · g)     （忽略速度头，G = 9.80665）
```

源码中几条重要门禁规则（都是正确且用心的设计，但你得读懂结果）：
- 缺 `p_v`（液相饱和蒸气压，bar）时，**返回 `None`**，绝不默认 `p_v=0` 或拿进口压力顶替；
- `p_in` 或 `p_v` 非有限数、`<= 0` 绝压、或 `ρ <= 0`，也一律返回 `None`；
- 差值绝对值 `< 0.005 m` 时归零成 `0.0`，避免显示 `-0.00`；
- 选型页三态判定（`pump_selection.py`）：缺 `p_v` 或缺 `NPSHᵣ` 时状态为 **`unknown`（“缺 p_v、NPSHr，无法判定”）**；两者都有时用 `NPSHᵣ + 余量`（margin，默认按规则配置）与 `NPSHₐ` 比较得 `ok`/`bad`。

踩坑现象：
1. **全列“无法判定”**：如第 02 篇所说，Aspen 默认不导出 `STRM_UPP\PBUB`，所以默认快照里 `pv_bar` 全是 `None`，Casebook 泵页 NPSH 一整列都是 `unknown`；另外 `NPSHᵣ`（必需汽蚀余量）在 Aspen 未定义真实泵曲线时本来就是空的（未定义的泵模型 `NPSH_REQ` 通常也是空值），只能查厂家泵样本后手动填。把这样一张“全部无法判定”的表当泵选型结果交付肯定不合格。
2. **泡点进料算出 `NPSHa = 0.0 m`**：Casebook 回归测试中 7 台泵有 6 台 `NPSHa` 算出来是 `0.0 m`——因为这些泵直接从塔底/容器出口抽料，进料温度接近泡点，`PBUB ≈ p_进口`，两者相减只剩浮点噪声，被归一为 `0.0`。
   - 这不是公式坏了，而是模型在提醒你：**泡点液体直接进泵几乎没有过冷度与静压余量（按这个简化公式净裕量仅来自液位差与管路损失差），在真实装置里极易汽蚀**（除非有足够塔釜液位静压头抬升入口压力——注意 Casebook 装置 NPSHa 会结合管段 `p_in` 与修正项，而“泵进口基准值 device_m”忽略液位）。正确做法是检查塔底到泵之间的高度差、是否加过冷器/冷却器把进料降到泡点以下，而不是手填一个假的 `p_v` 把 NPSH 凑好看。

### 1.4 两相门禁、`vap_frac=None` 的“静默按液相估算”与相态阈值
- 两相判据统一为 **`vap_frac > TWO_PHASE_VAP_LIMIT`**（值为 `1e-4`，统一从 `app/values.py` 的 `TWO_PHASE_VAP_EPS` 引入；管道侧 `step_phase.py` 与之共用同一常量）。
  - 边界值 `vap_frac == 1e-4` 判为液体（早期管道侧写 `<`、泵侧写 `<=` 曾造成同一流股在泵面板和管道页判成不同相态，已修复统一）。
  - **进口两相（`vap_frac > 1e-4`）**：NPSHa 返回 `None`，`design_kw` 也被拒算（None），`missing` 原因里写 `'两相进口'`——因为两相的 `m/V` 是混合密度，单相汽蚀余量公式的前提根本不成立，换个混合密度也算不对。
  - **`vap_frac is None`（没读到汽化率，最常见于热流股或空模型快照）**：`phase_of` 按 `"liquid"` 处理，`pump_line` **不会阻断计算**，只在 `warnings` 列表里加一句 **`"缺汽化率，暂按液相估算，请复核"`**！
  - **坑点**：批量导出 JSON/Excel 时，很多人只把 `npsh`、`design_kw` 数值列拷出来，把 `warnings` 列表漏了——结果把“缺数据按液相硬估的数”当成正经计算结果写进报告。**写脚本处理 Casebook 返回值时，请同时打印/导出 `warnings`、`missing`、`flow_note`、`basis` 字段。**
- **相态边界 `vap_frac > 1.0 - EPS` 为气相**：气相流股通过泵时泵模型本身也不该这样算功率，泵选型前先用 `vap_frac` 把气相/两相进口过滤出来检查流程是否画错。

### 1.5 两套功率、两种流量口径与 `pump_eff` 口径
- **流量口径分歧**（`pump_line.py:592-603`）：
  - 泵块的 `VFLOW` 是 Aspen 泵模块内部的体积流量（其压力/温度口径在排出侧）；
  - 泵吸入口连接流股 `vol_flow_m3h` 是吸入流股体积流量。两者在部分模型里相差超过 1%。
  - Casebook 现行规则：`check_kw`（功率照会，跟 `BRAKE_POWER` 互校）用泵块 `VFLOW` 保持同源；`design_kw`（设计扬程功率，配管道阻力）用吸入流股流量保持与 `ΔZ`、`Σhf` 同口径；两者相差 `> 1%` 时产生 `flow_note` 提示“泵块 VFLOW 与进口流股体积流量不一致……请复核模型流量”。这个提示同样在 `warnings`/说明列里，别漏看。
- **功率来源字段 `power_source` / `basis` / `note`**：
  - 没传管道 `lines` 的旧式 `compute_view` 调用中，`motor_suggested_kw` 会回退成 Aspen 的 `motor_kw` 并在 `basis` 标 `'aspen'`（“Aspen压升口径”或“Aspen轴功率”）；
  - 传了完整管段且数据齐全时，`motor_suggested_kw` 来自按设计扬程算的轴功率配电机档（标准功率序列选档，注意 `pick_motor` 从电机功率表挑大于计算功率的档位）。
  - 写说明书时必须写清电机功率对应的是哪种扬程口径，不要一边表格抄 Casebook 的 Aspen 压升功率，一边正文写管路设计功率。
- **效率 `pump_eff`（`CEFF`）**：是 Aspen 泵块输入的常数效率（例如 `0.5616`，即 **56.16%**，是小数不是百分数整数），不是根据真实泵曲线在设计流量处查到的效率！用它算出的功率只能算理论估算。
- **正确的泵选型做法**：从 Casebook 拿**已核对收敛的流股流量、密度、进出口压力**（以及管道计算工具），然后按教材手算完整链条：最大设计流量 → 管路特性曲线（ΔZ + Δp静/(ρg) + Σhf）→ 设计工况点扬程 H → 在厂家样本（IH、CZ、ISG 等系列的具体型号与叶轮切割曲线）中选一台工作点落在高效区的泵 → 查设计点实际效率和 `NPSHr` 校核汽蚀 → 校核电机功率与备用裕量，再把这些真实选定的信息填回 Casebook 台账或写进说明书。

---

## 2. 换热器选型：循环面积、物性缺失与 L1/L2 结论封顶

### 2.1 循环引用自己输入的 U：面积只是 `HX_AREAC2` 读回来
实测核对一个修复后模型里的全部 4 台 `HeatX`：

| 位号 | Casebook 面积 `area_m2` | `hx_u_design_wm2k`（来自 `HX_UAVD`） | `hx_dtlm_c`（`HX_DTLM`） | `hx_f_factor`（`HX_FMTD`） | 验算 `U·A·ΔT·F` | 热负荷 `duty_kw` |
|---|---|---|---|---|---|---|
| EX0101 | 26.64 m² | 850.0 W/(m²·K) | 52.29 ℃ | 1.0 | 1183.95 kW | 1183.95 kW |
| EX0102 | 32.33 m² | 850.0 | 22.59 ℃ | 1.0 | 620.65 kW | 620.65 kW |
| EX0401 | 112.28 m² | 850.0 | 54.09 ℃ | 1.0 | 5161.77 kW | 5161.77 kW |

**看出了什么吗？**
Casebook 在换热器列表里给的 `area_m2` 就是 Aspen `HeatX` 块的 `Output\HX_AREAC2`（真实节点；`HX_AREAC` 很多版本是空的）。而当 Aspen 的换热器是**简捷模式（Shortcut）指定传热系数 U**（例如建模人随手输了个默认 `850 W/(m²·K)`）时，Aspen 自己内部的面积就是这么算出来的：

```
A = Q / (U_输入 × LMTD × F)
```

你再拿这个面积说“我们选型/计算得到换热器面积是 26.64 m²”，**本质是把你开头拍脑袋输的 U=850 又换算了一遍，没有经过任何传热系数设计计算**！而且 `HX_UAVD` 的单位是 `cal/sec-sqcm-K`（上例 `0.0203019 cal/(s·cm²·K)` = `849.999999 W/(m²·K)`，换算成 W/(m²·K) 的系数是 **41868**），换算错一个数量级 U 就完全不对。

### 2.2 输运物性 0% 命中与 `unit_gaps=[]` 的假安全感
换热器要做 L2 膜系数核算（而非直接用 Aspen 给定的 U），必须有两侧流体的**比热容 `cp`、导热系数 `λ`（代码里叫 `k`）、粘度 `μ`**。

**实测数据**：在已收敛的正式模型上调用 Casebook 的 `app/aspen/reader_props.py:read_stream_hx_props`，对全部 **121 条物料流股**扫描：
- `hx_count = 121`，**读到至少一项有效物性的流股数 `hx_ok_count = 0`（0% 命中）**，`cp_jkgk` 全部为 `None`；
- 返回的每条记录里 **`unit_gaps` 都是空列表 `[]`**，`paths` 也是 `{}`！

为什么会这样？看 `read_stream_hx_props` 源码逻辑（`reader_props.py:190-215`）：
- `unit_gaps` **只在“读到了 `cp_raw` 数值，但单位换算成质量基 J/(kg·K) 失败或数值非正”时才 append**（例如读到了 `CPMX`，单位是摩尔热容 `cal/mol-K`，而流股 MW 又读不出来，无法折算成质量比热，这时记 `unit_gaps=['cp:cal/mol-K']`）；
- 当节点在数据树里**压根不存在**时（Aspen 默认不导出物性集），`cp_raw is None`，它**什么都不记，直接返回 `unit_gaps: []`**！
- **结论：绝不能用 `not unit_gaps` 判断物性齐全！** 必须显式检查三个键 `cp_jkgk is not None and k_wmk is not None and mu_cp is not None`（仓库里 `scripts/casebook_audit.py` 已专门审计这一点）。

### 2.3 数据库物性缓存 `save_hx_props` 的字段名坑：`mu_cp` 是粘度，不是 μ·cp！
看 `app/store/db/heat.py:save_hx_props`（位置在 `app/store/db/` 包下的 `heat.py`，不是旧的单文件 `app/store/db.py`）：

```python
clean = {k: values[k] for k in ("mu_cp", "cp_jkgk", "k_wmk", "source") if k in values}
if "unit_gaps" in values:
    clean["unit_gaps"] = json.dumps(list(values["unit_gaps"] or []), ensure_ascii=False)
...
ON CONFLICT(case_id, stream) DO UPDATE SET ...
```

两个实打实的坑：
1. **键白名单只收 4 个键**：`mu_cp`、`cp_jkgk`、`k_wmk`、`source`（外加 `unit_gaps`）。如果你自作主张往 values dict 里多传 `density`（密度）、`prandtl`、`tavg` 等键，函数**静默忽略，不入库也不报错**，回头查库发现字段没存进去。
2. **`mu_cp` 名字具有误导性，它存的是粘度 `μ`，单位是厘泊 `cP`**（`cp` 后缀指厘泊 centiPoise，不是乘比热 `c_p`）！比热容在 `cp_jkgk`（J/(kg·K)），导热系数在 `k_wmk`（W/(m·K)）。把热导率或 Prandtl 数塞进 `mu_cp` 会把膜系数关联式里的粘度彻底搞错。
3. 该表以 `(case_id, stream)` 为联合主键，写入是 UPSERT——同一个 case 下同一流股重复写入会覆盖旧值（跨 case 不冲突）。空记录保护：`if not case_id or not stream or not clean: return False`（如果连 `source` 都没传，`clean` 为空字典直接返回 False 不写入）。

### 2.4 为什么手算面积和 Casebook 面积对不上（写报告前必须统一口径）
当你做说明书时，发现自己手算的换热器面积和 Casebook/ Aspen 导出的面积不一样，常见原因是以下 4 个口径不同，**不要硬把两个数并排放在同一格里，要写清各自口径**：

1. **U 的来源不同**：
   - Casebook 列表里的 `hx_u_design_wm2k` 直接来自 Aspen 输入的 `HX_UAVD`（设计/指定清洁传热系数）；
   - 手算时你自己按膜系数关联式（管侧 Dittus-Boelter / Gnielinski、壳侧 Kern / Bell-Delaware）计算 `α_i`、`α_o`，再加管壁导热热阻和**污垢热阻**算总传热系数 `K`（`1/K = 1/α_o + R_fo + b/λ_wall + R_fi + 1/α_i`）。两者自然不同。
2. **温差校正因子 `F`（`HX_FMTD` / LMTD correction factor）**：
   - 纯逆流对数平均温差 `ΔT_lm` 算面积不需要 `F`，或 `F=1`；
   - 但多管程壳管式换热器（如 1 壳程 2 管程、2 壳程 4 管程）存在温度交叉折线，**必须乘温差校正因子 `F_t`（通常要求 `F_t ≥ 0.75`，小于 0.75 要增加壳程串联数或改流道布置）**；
   - 在 Aspen 简捷 `HeatX` 或很多默认 Shortcut 模型里 `HX_FMTD` 就是 **`1.0`**（如上例 4 台全是 1.0，因为 Aspen 简捷计算按纯逆流算），而手算教材若按双管程乘了 `F_t=0.85`，算出的面积就会比 Aspen 大 18% 左右。同理，拿换热器冷热两侧进出口温度自己算 LMTD 时要注意端点温度配对（热进-冷出、热出-冷进），写反成算术平均温差会让面积偏小。
3. **`HeatX` 与 `Heater` 混排与公用工程侧处理**：
   - `HeatX` 是冷热两侧都是物料流股（通过连接 `side='hot'`/`'cold'` 区分）；
   - `Heater` 是工艺侧（`side=''`）+ 公用工程侧（蒸汽、热水、冷却水）。公用工程侧没有常规物料流股，它的汽化潜热/水进出口焓来自 Aspen 公用工程定义（`UTL_ENTH_IN/OUT` 等）；
   - Casebook 的换热器模块对公用工程侧流量的估算是 `|Q| / |Δh_utility|`（**不是读 `UTL_TRATE` 原值**），且蒸汽侧冷凝膜系数用 Nusselt 公式估算后**与参考值封顶（`cap` 限制）**——这意味着公用工程侧 U 和面积带有估算属性，不能直接当严苛设计值。
4. **L2 校核的压降与结论封顶 `cap`**：
   - Casebook L2（校核层）除了传热面积裕量，还校核壳程/管程**允许压降**与管侧流速。例如实测输出里有面积裕量看似够、但壳程压降算出 `0.62 bar` 超过允许值 `0.50 bar`（比值 `1.24×`）而被判 `fail` 的记录——纯 `Q/(U·ΔT)` 手算根本不会暴露这个压降超标问题。
   - L2 结论还有 `cap`（结论封顶）机制：凡用了假设输入（缺物性手填估算）、关联式适用范围外、或公用工程 U 未换算折算等情形，结论会被封顶（不能给最高等级的 `pass` 可信结论，标 `cap`）。**审计时务必看结论字段的封顶/备注原因，不要只看 `A_std / A_req > 1` 就觉得校核通过了。**
- **务实交付建议**：如果 Aspen 模型本身没导出 `cp/k/μ`，Casebook 原生换热器选型表也无法自洽校核，宁可像本次一样**不在正式成果里放 Casebook 泵和换热器的选型表**（保留 Casebook 的物料衡算、能量衡算工作表和管道选型表），泵与换热器在说明书里按化工原理/化工设计教材手算写清公式、参数和选型依据。

## 3. 管道选型模块：相对可靠，但留意这几个边界

相比泵和换热器，Casebook 的管道选型（Darcy-Weisbach 压降 + 标准管径壁厚表 + 设计压力/温度规范口径）逻辑很完整，可以直接当计算工具用，但注意以下边界：

- **内置标准表是精简派生数据，且缺格不补 0**：内置钢管尺寸表限 `D ≤ 630 mm`、壁厚 `S ≤ 25 mm`；许用应力表取 40–900 ℃ 共 31 档，缺数据的格子存 `None`（**不补 0 也不插值造假**）。你自己调 `app/design/pipe` 接口时遇到 `None` 不要写 `or 0` 硬算壁厚（壁厚算成 0 会低估金属层！）。大管径厚壁或特殊材料必须查现行正版 GB 标准原表。
- **相态划分**：`phase_of(vap_frac)` 用 `vap_frac <= PHASE_EPS`（`1e-4`）判液体，`> 1.0 - PHASE_EPS` 判气体，中间判两相，**`None` 判为液体**（`liquid`），默认参考流速液相 1.5 m/s、气相 15 m/s、两相 8 m/s、泵入口 0.8 m/s（都在经济流速合理范围内，但最终管径仍需校核阻力压降）。
- **微负压管道的设计压力保护**：设计压力按表压/正压规则计算时有 `max(0, ...)` 地板保护（绝压 95–101.3 kPa 的轻微真空段表压小于 0，不保护会算出负的设计压力）。
- **薄壁公式适用范围**：内压壁厚公式前提是薄壁条件 `t < D_o / 6`，超出后要换厚壁公式（Lamé 方程）；自动选管径只在外径/厚度表范围内找，超出内置表 `D≤630, S≤25` 范围时要检查是否搜索失败。
- **材质升档与校验规则的说明文字别夸大**：文档里早期提的 `V1` 校验规则在常规流程是**死规则**（它的触发需要输入行里有 `pipe_no` 字段，而正常数据流里没人产出这个键）；`V14` 未实现。材质升档提示（如 R/R1E 高压碳钢按压力升合金钢）只在**强制升档**时触发（已修过自然高压力落入更高材质等级的误报 false positive）。引用 Casebook 管道校核结论时写“通过所选管径与设计壁厚校核”即可，别写成“全部 14 项国标校核通过”。

## 4. 本地 SQLite 工况库（`cases.db`）与快照入库陷阱

### 4.1 隔离数据库与正确的在线备份方式
- Casebook 默认数据库在源码仓库下的 `data/cases.db`（读取顺序：`--db` 参数 > 环境变量 `CASEBOOK_DB` > 默认路径）。如果你的 GUI 正开着占用这个库，或者你要跑多组批量实验，**务必在环境变量里设 `CASEBOOK_DB` 指向一个独立的临时 `.db` 文件**，避免污染正式台账或产生数据库写锁冲突。
- **备份正在使用的 SQLite 库要用在线备份 API，不要直接复制文件**：

  ```python
  import sqlite3
  src = sqlite3.connect(src_db_path)
  dst = sqlite3.connect(dst_backup_path)
  with dst:
      src.backup(dst)   # 正确处理事务与 WAL/日志，保证一致性
  src.close()
  dst.close()
  ```
  如果直接 `shutil.copyfile("cases.db", "backup.db")`，在数据库有未落盘事务或热日志时可能拷出一个损坏的备份。写错库也别慌：你可以把实验快照写进独立的新 `case_id` 行，然后只删测试产生的行（或用备份恢复原库），不要 `DELETE FROM cases` 清空全表。

### 4.2 `save_snapshot` 每次插新行，但 `model_hash` 按磁盘文件实时算！
源码位置：`app/services/cases.py` 的 `CaseService.save_snapshot` 调 `app/store/db/writer.py` 的 `save_case`：
- 每次保存都在 `cases` 表 `INSERT` 一条**全新的 `case_id`**（旧 `case_id` 不会被覆盖），函数返回字典里带 `{"case_id": ..., "severity": ..., "converged": ...}`。批量跑不同版本时要用返回的 `case_id` 去导出对应行，而不是拿“最大 id”碰运气（别人同时保存就会串号，最好直接记下返回值 `info["case_id"]`）。
- **关键坑点**：`save_case` 计算 `model_hash` 的方式是：

  ```python
  model_hash = model_identity.hash_file((case.get("model") or {}).get("path"))
  ```

  它去**读取 `model.path` 指向的那个磁盘文件**做哈希！如果你用 Python COM 在内存里改了一个模型（跑的是临时 `.bkp`），读出了 `snapshot`，然后在入库前把 `snapshot["model"]["path"]` 改成了正式 `.apw` 路径——**但内存里改的参数还没保存覆盖到磁盘上那个 `.apw`**，此时 `hash_file` 算出来的是磁盘上**旧版 `.apw` 文件**的哈希！
  - 后果：你这条包含“新参数结果”的快照被打上了“旧模型文件哈希”的标签，后面按模型哈希筛选工况、做模型改动影响追踪时会全部错乱。
  - **正确做法**：先 `doc.SaveAs(最终正式路径)` 把修改保存到磁盘 → 重新打开这个正式文件跑一遍并读取快照（保证快照的输入、输出、`model.path` 三者同源）→ 再 `save_snapshot`。即使只是改路径标签，也至少要保证写入磁盘在先、读快照/算哈希在后。

### 4.3 默认 `inherit_pv=True` 会把旧工况的温度对应的 `p_v` 继承过来
`save_snapshot(..., inherit_pv=True)` 是**默认开启**的。它会调用 `app/store/db/pumps.py` 的 `inherit_pump_pv(conn, case_id)`：
- 按“同内容哈希（`model_hash`）优先 → 同文件路径（`model_path`）其次”的规则，找**同一模型**更早的历史工况中**确实填过 `pv_bar`** 的一条，把 `p_v` **按泵位号**搬到当前工况（只填空着的行，不覆盖当前已手填的值；不跨不同文件路径/不同模型的同名泵搬）。
- 设计初衷很好：手动录过一次物性蒸气压，下次改完模型重读不用重录。
- **隐患**：`p_v`（饱和蒸气压）是**进料温度的强函数**！如果这次你修改了换热网络或塔操作条件，某台泵的进口温度从 90 ℃ 变成了 115 ℃，而新的快照里又没有自动读出 `STRM_UPP\PBUB`（于是 `pv_bar` 为空），`inherit_pv=True` 就会默默把旧工况 90 ℃ 时的 `p_v` 填进来！**NPSHa = (p_in − p_v) 对 `p_v` 极敏感**，温度升高时真实 `p_v` 大涨，用旧低温 `p_v` 算出的 NPSHa 会虚高，给出虚假的“不汽蚀”安全感。
- **建议**：凡改动过温度、压力、进料组成或换热流程后入库，显式传 `inherit_pv=False`，并确保当前工况的 `p_v` 来自本次进料温度下重新计算的 `PBUB`；入库后也可以查询 `cases` 返回的继承统计信息（`inherit_pump_pv` 返回 `source_case_id / copied / skipped`）核对是否发生了跨工况继承。

### 4.4 手拼 `snapshot` 字典时注意字段结构（`utilities` 是 dict 还是 list？）
从 COM 现场读出来的原始快照字典中，`utilities`（公用工程数据）通常是 **dict**（按公用工程名称键控），流股 `streams`、设备 `blocks`、连接 `connections`、塔 `columns` 是 **list[dict]**。Casebook 内部的规范化函数（`normalize_snapshot`）和某些导出函数对输入形态有自己的预期（部分导出工具或下游处理期望列表形式），所以在自行拼装/修改 `snapshot` 后调用 Casebook API 或导出 Excel（`app/export/workbook.py` 的 `build_workbook`）前，先统一转换结构，例如：

```python
if isinstance(snap.get("utilities"), dict):
    snap["utilities"] = list(snap["utilities"].values())
```

同理，把 `blocks` 里的 `balance` 字段（dict：`dh_kw / ref_kw / balance_state / balance_note`）存进 SQLite 时，Casebook 的 `writer.py` 会自动拆平到 `blocks` 表的 `dh_kw`、`ref_kw`、`balance_state`、`balance_note` 列里（DB 表里没有 `balance` 这一列，是扁平化列）。所以从数据库读行做审计时直接读这些扁平列，从快照 JSON 读时取 `b.get("balance")`。
