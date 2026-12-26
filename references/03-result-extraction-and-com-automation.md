# 03｜从 Aspen 提取结果、单位换算与 COM 自动化避坑

> 适用场景：用 Python（`pywin32` COM 接口）或解析 `.bkp`/`.sum` 文件的方式，从 Aspen Plus 读取流股数据、设备参数和收敛状态，或者批量运行不同参数的模拟方案。
> 以下结论基于 Windows 本机 Aspen Plus（COM ProgID `Apwn.Document`，实测 OLE 服务版本 `41.0`）实测数据树验证，部分跨版本差异已注明。

## 1. 打开与附着 Aspen 模型的连接坑

### 1.1 文件后缀决定打开 API：`.apwz` 不能直接给 `InitFromArchive2`
实测把 `.apwz` 文件路径传给 `doc.InitFromArchive2(path)`，直接抛出 COM 错误：

```
com_error: (-2147352567, '发生意外。', (2041, 'Aspen Plus ... OLE 服务', '无法打开文件。', ...))
```

- **`InitFromArchive2(path)` 只接受 `.bkp` 备份归档格式**（部分版本支持 `.bkpz` 需实测确认）。`.bkp` 是最通用、跨版本最容易导入的纯输入文本归档。
- **`.apw` 和 `.apwz` 用 `doc.Open(path)`**（或 `win32com.client.GetObject(path)`）。其中 `.apwz` 是压缩格式的 Aspen 工作文件，直接当文本 `.bkp` 解析也会读出乱码，要先在 Aspen 里另存为 `.bkp`。

### 1.2 附着到用户桌面已打开的模型：`GetObject(path)` 而不是 `GetActiveObject`
如果你已经手动在 Aspen 窗口里打开了一个模型，想用 Python 去读它的结果：
- 不要写 `win32com.client.GetActiveObject("Apwn.Document")`。实测这会报 `com_error (-2147221021, '操作无法使用。')`（`MK_E_UNAVAILABLE`）——因为 Aspen 启动后在 Windows 运行对象表（ROT）中注册的是**以文件路径命名的 moniker**，而不是以 `"Apwn.Document"` 这个 ProgID 注册的活动对象。
- **正确做法**：如果知道模型完整路径，直接 `win32com.client.GetObject(r"C:\path\to\model.apw")`——它能附着到已经打开的同名文档；不知道路径时用 `pythoncom.GetRunningObjectTable()` 枚举 ROT 条目，调用 `moniker.GetDisplayName(bind_ctx, None)` 取出字符串，找以 `.apw`、`.bkp`、`.apwz` 等结尾的条目（有的显示名带 `!\\` 后缀，匹配前先去掉），与目标完整路径做大小写不敏感的比较，再 `moniker` 绑定拿到 `doc`。

### 1.3 权限不一致与沙箱环境会导致“明明开着 Aspen 却读不到”
- **管理员权限隔离**：如果你的 Aspen 是通过右键“以管理员身份运行”启动的，而 Python 脚本（或运行脚本的终端）是普通用户权限，Windows 的安全令牌隔离会让你在 ROT 里**完全看不到**这个 Aspen 进程打开的文档。反过来也一样。确保两边的运行权限等级一致。
- **会话/沙箱隔离**：在远程桌面不同 Session、Windows 服务（Session 0）或某些 AI 助手的隔离沙箱环境中运行 Python，可能看不到桌面用户会话的 ROT，或者 COM 激活无法弹出交互桌面。需要在用户真实桌面会话（本机终端 / 计划任务设为“仅在用户登录时运行”）里执行。
- **不要读错“模型路径”**：用 COM 打开模型后，读 `doc.FullName` 返回的并不是 `.apw` 模型文件路径，而是 Aspen 后台服务程序（OLE 服务 exe）的路径；读 `doc.Name` 返回的是类似 `"Aspen Plus ... OLE 服务"` 的服务器名字符串。要把模型路径存下来时，用你自己传入的打开路径（或 moniker 解析出的文件路径）。

### 1.4 分清自己创建的实例和用户的实例
- **批量无界面跑模型**：用 `win32com.client.DispatchEx("Apwn.Document")`——`DispatchEx` 强制启动一个**全新的** Aspen 进程，不附着到用户桌面正在用的窗口，互不干扰。
- **附着已打开模型**：用 `GetObject` 拿到的实例，用完**只关闭文档引用，不要调用 `doc.Quit()`**（否则会把用户桌面上正开着的 Aspen 整个关掉，未保存修改可能丢失）。代码里用一个变量 `own_instance` 记录（`DispatchEx` 时为 `True`，`GetObject` 时为 `False`），`finally` 里只在 `own_instance == True` 时执行 `Quit()`。

## 2. 遍历 COM 数据树的 API 细节与性能陷阱

> **第一个必踩的坑：`Apwn.Document`（COM 接口 `IHapp`）上没有 `FindNode`。** 实测在 Aspen Plus 41.0 OLE 服务上，`DispatchEx("Apwn.Document")` 打开模型后直接调 `doc.FindNode(r"\Data\Streams")` 会抛 `AttributeError: Apwn.Document.FindNode`（`doc.InitFromArchive2` / `doc.Open` / `doc.Run2` 都在，唯独没有 `FindNode`）。数据树的根节点要从 `doc.Tree` 取，再用 `doc.Tree.FindNode(r"\Data\Streams")`；树上任意节点也支持相对路径，如块节点 `.FindNode(r"Output\BLKSTAT")`。建议打开模型后 `tree = doc.Tree` 取一次缓存复用，不要每次读取都重新取根。
> 顺带两条同一实测里撞到的属性坑：① `doc.Visible = False` 在 `InitFromArchive2` / `Open` **之前**赋值会抛 COM 2002（“未初始化应用程序或自上次初始化以来未关闭”），打开前能设的只有 `doc.SuppressDialogs = True`；② `doc.Saved = True` 在这个 build 上是只读属性，赋值抛 `AttributeError: Property 'Apwn.Document.Saved' can not be set`，必须包在 `try/except` 里（见 §5.1）。

### 2.1 每次 `FindNode` 都是跨进程调用，大批量读取很慢
实测跨进程 COM 调用 `doc.Tree.FindNode(path)` 单次耗时约 **6 ms**：
- 在一套 121 条物料流股、77 个模块的模型上，**不读组分组成**只读温度、压力、流量、热负荷等标量，完整读一遍大约 **9 s**；
- 如果把每条流股的液相和气相组成（比如 18 个组分 × 液/气 2 相 × 121 条流股 ≈ 4300～6000 次节点查询）全部抓一遍，耗时直接升到 **40 s 左右**。

**建议**：
- 自动化调参迭代过程中只做**轻量状态巡检**（只读 `CVSTAT`、77 个模块的 `BLKSTAT`/`BLKMSG` 和几个关键流股温度压力），几十毫秒到 1～2 秒就能返回，不要把全量组成塞进每个优化步里；
- 最后导出一次完整报告时再读全量组成，读完缓存在本地 JSON 里供后处理脚本反复使用。

### 2.2 节点的 `Value`、子节点和 `UnitString` 行为不统一
- **`UnitString` 有时是方法、有时是属性**：在某些节点上写 `node.UnitString` 返回的是字符串，在另一些节点上它返回的是 COM 方法对象，必须写成 `node.UnitString()` 才有值。兼容写法：

  ```python
  u = node.UnitString
  unit_str = str(u() if callable(u) else u)
  ```
- **`FindNode` 找不到节点时返回 `None`，不抛异常**：所以每次 `FindNode` 后先判 `if node is None: return None`，直接 `.Value` 会报 `AttributeError: 'NoneType' object has no attribute 'Value'`。对多步链式路径（如 `STRM_UPP\PBUB\MIXED\TOTAL`）不要一步写死 `FindNode` 后直接取 `.Value` 而不包 `try/except`，中间某层不存在时行为可能不如预期（实测没挂物性集的 `.bkp` 里 `STRM_UPP\PBUB\MIXED\TOTAL` / `LIQUID` 两条路径都直接返回 `None`，不会报错）。
- **对叶子节点读 `.Elements` 会抛 COM 2010**：`node.Elements` 只能对列表/目录节点用；对叶子（比如 `Output\RES_TEMP`、`Output\BLKSTAT`）访问 `.Elements` 抛 `com_error ... (2010, '...正试图对叶节点执行特定于列表节点的操作。')`。写“判断是不是容器”的通用读取器时，`Elements` 和 `.Count` 必须整个包在 `try/except` 里（下面的 `read_scalar` 就是这么写的）。
- **遍历子节点时 `.Name` 可能抛 `AttributeError`**：实测在 `\Data\Results Summary\Stream-Sum` 下用 `Elements.Item(i)` 枚举子元素时，个别特殊元素的 `.Name` 属性直接抛 `AttributeError`。遍历写法：

  ```python
  names = []
  try:
      els = node.Elements
      for i in range(int(els.Count)):
          try:
              names.append(str(els.Item(i).Name))
          except Exception:
              continue
  except Exception:
      pass
  ```
- **读可读类型名用 `AttributeValue(6)`（整数参数 6）**：
  - 模块节点 `doc.Tree.FindNode(r"\Data\Blocks\<位号>")` 上调用 `.AttributeValue(6)` 返回模块可读类型名，如 `'Pump'`、`'Heater'`、`'HeatX'`、`'RadFrac'`、`'RStoic'`、`'RPlug'`、`'Valve'`、`'Decanter'`、`'Flash2'`、`'Mixer'`、`'Compr'` 等（实测一套 77 模块的模型里按类型统计到 Compr 1、Decanter 3、Flash2 8、HeatX 4、Heater 19、Mixer 15、Pump 6、RPlug 2、RStoic 3、RadFrac 15、Valve 1，类型名大小写即如上所示）；
  - 流股节点 `doc.Tree.FindNode(r"\Data\Streams\<流股名>")` 上先判断 `node.HasAttribute(6)` 再调 `.AttributeValue(6)`，返回流股类型：`'MATERIAL'`（物料流股）、`'HEAT'`（热流股）、`'WORK'`（功流股）。实测纯物料流程里 `Streams` 下全部子节点都是 `'MATERIAL'`（包括加热器的公用工程侧不一定出现在 `Streams` 下），所以判断热流股时要同时允许字段缺失、不要假设一定存在 `HEAT` 类型流股；
  - **参数必须传整数 `6`**：传字符串 `'6'` 或 `'Type'` 会抛 `ValueError`；
  - **吸收塔在 RadFrac 平台上建模时 `AttributeValue(6)` 也返回 `'RadFrac'`**（例如内部块型为 `ABSBR1` 的吸收塔）——做模块分类统计时如果想把精馏塔和吸收塔分开，可辅助看是否有冷凝器热负荷 `COND_DUTY` 或按模块用途人工归类；
  - 自己写类型判断分支时统一转小写比较（`str(btype).lower()`），避免 `'pump'`、`'PUMP'`、`'Pump'` 大小写差异漏掉分支。
- **`UnitString` 的单位和 `.Value` 的数值不一定配套出现在你以为的节点上**：见下一节容器节点返回 `1` 的坑。

## 3. 数据树里最容易读错的字段与“假数值”

### 3.1 流股 `Output` 下：`TEMP_OUT`、`MASSFLOW` 是开关位，真值都在 `RES_` 前缀下
Aspen 数据树为兼容旧报表习惯，在很多物理量名下面放的是**输出开关参数（0 或 1）**，而不是数值本身：

| 看起来像物理量的节点 | 直接取 `.Value` 得到什么 | 真正应该读取的叶子节点（相对流股 `Output`） | 常见单位 |
|---|---|---|---|
| `TEMP_OUT` | `1`（开关位） | `RES_TEMP` | `C`（摄氏度） |
| `PRES_OUT` | `1`（开关位） | `RES_PRES` | `bar` |
| `MASSFLOW` | `1` 或目录 | `RES_MASSFLOW`（质量流量）、`RES_MOLEFLOW`（摩尔流量） | `kg/hr`、`kmol/hr` |
| `VFRAC` 类开关 | 开关位 | `RES_VFRAC`（汽化率） | 无量纲 `0~1` |
| 体积流量 | — | `RES_VOLFLOW` | **常为 `l/min`**（乘 0.06 得 m³/h） |
| `MOLEFRAC` / `MASSFRAC` 目录 | 目录容器值（如 `MIXED=1` 标志） | `X\<组分ID>`（液相摩尔分率）、`Y\<组分ID>`（气相摩尔分率）、`MASSFLOW3\<组分ID>`（各组分质量流率，常 `kg/hr`） | — |

注意：**`MASSFLOW3` 名字虽然带 MASSFLOW，却是一个按组分列出的目录**（子节点名字才是组分 ID），不要把它当成一股流的总质量流量！总质量流量永远是 `RES_MASSFLOW`。

### 3.2 容器/目录节点的 `.Value` 恒为 `1`（有些甚至自带物理单位！）
这是数据树自动化读取中最阴险的坑之一。Aspen 的目录型节点（下面挂着子节点，如各组分、各相态或板号）有些自身也响应 `.Value` 属性，返回的是占位标志 **`1`**，而不是报错：

- **`Output\PL`（分压目录）**：`PL` 节点的 `UnitString` 竟然是 **`bar`**，但它的 `.Value` 却是 **`1`**！如果你只判断“有节点、有 bar 单位、Value 是数字”，就会把 `1 bar` 当成真实压力写进报告！`PL` 的真实用途是读取它下面的各组分分压或液相分压数据，泡点总压力要去 `STRM_UPP\PBUB\MIXED\TOTAL`（或 V11 的 `...\LIQUID`）读。
- **`Output\HMX`（混合焓目录）**：直接读 `HMX` 返回 `1`（`1` 什么单位都不是，只是个开关标志）。真正的焓数据在下面三层叶子：
  - `HMX\MIXED`：摩尔比焓（单位常是 `J/kmol`）；
  - `HMX_MASS\MIXED`：质量比焓（单位常是 `J/kg`，除以 1000 换成 `kJ/kg`）；
  - `HMX_FLOW\MIXED`：**焓流率（如 `MW`、`cal/sec`）——它已经乘好了流量**，可以直接按方向对模块的进口流股和出口流股求和（净吸热 = `ΣH_出 − ΣH_入`），千万不能再乘一次流量，否则能量差会放大几千倍。
- **通用防坑方法**：凡是准备读一个“标量数值”的节点，先检查它有没有子节点 `Elements.Count > 0`。如果有，它就是容器或数组，不允许直接读它的 `.Value`（除非按明确索引如 `\1` 进一步定位到真正的子叶子节点）：

  ```python
  def read_scalar(doc, path):
      try:
          node = doc.Tree.FindNode(path)   # 数据树根在 doc.Tree 上，IHapp 没有 FindNode
          if node is None:
              return None
          try:
              els = node.Elements           # 叶子节点上访问 Elements 会抛 COM 2010，这里一并吞掉
              if els is not None and int(els.Count) > 0:
                  return None  # 目录/数组容器，不直接取 Value
          except Exception:
              pass
          return node.Value
      except Exception:
          return None
  ```

### 3.3 设备温度、热负荷与数组子项的键值颠倒
- **设备温度不要笼统读 `B_TEMP`**：
  - 在 `RPlug`（管式反应器）块上读 `B_TEMP` 得到的是 `1`（不是床层温度）；
  - 反应器或换热器的进出口温度，直接读**连接它的物料流股的 `RES_TEMP`**（干净、无歧义）；
  - 精馏塔顶板和塔底板的温度可以读数组 `Output\B_TEMP\1`（第 1 板温度）和 `Output\B_TEMP\<NSTAGE>`（末板温度），或者塔顶/塔釜汽液流股的 `RES_TEMP`。
- **塔的冷凝与再沸负荷**：
  - 不要对 `DUTY` 目录直接取值（它是逐级热负荷数组）；
  - 冷凝器热负荷读 `Output\COND_DUTY`（注意数值通常为**负值**，代表塔向外排热；写报告用功率大小时取 `abs`）；
  - 再沸器热负荷读 `Output\REB_DUTY`（通常为正值）；
  - 多台再沸器/中沸器或侧线加热时，塔能量闭合要用带符号负荷加总（`REB_DUTY + COND_DUTY + ...`）结合塔进出物流焓流率变化核对。
- **数组子项的 `Name` 和 `Value` 语义在不同节点上是反的**（遍历 `Elements` 时极易搞混）：
  - 塔的 `Input\IN_STRMID`（进料流股指定）子项：`el.Name` 是**端口号字符串**（如 `'1'`、`'3'`），`el.Value` 才是**流股名称**（如 `'0203'`）；
  - 塔的 `Input\FEED_STAGE`（进料板位置指定）子项：恰好反过来，`el.Name` 是**流股名称**，`el.Value` 是**进料板号整数**！
  解析数组子项时先打印前 2 个元素的 `(Name, Value)` 看看哪个是数字板号、哪个是流股名字，别想当然。
- **找设备的进出口流股，别只找 `IN_STRMID`**：
  - **`IN_STRMID` 节点只在塔类模块（如 RadFrac）上有**，你去 `Pump`（泵）、`Heater`（加热器）、`HeatX`（换热器）或 `Compressor` 下找 `IN_STRMID`，只会得到 `None`（结果误以为这台设备没连管道！）。
  - **通用查找所有模块物流连接的方法**：遍历流股节点读取：
    - `\Data\Streams\<流股>\Output\SOURCE`：这条流股从哪个设备出来（值为空或 `None` 表示这是一条外部进料边界流股）；
    - `\Data\Streams\<流股>\Output\DESTINATION`：这条流股流进哪个设备（值为空或 `None` 表示这是一条出装置的产品边界流股）。
    如果 `SOURCE` 指向某设备，就在该设备上记一条 `direction="out"` 的连接；如果 `DESTINATION` 指向某设备，就在该设备上记一条 `direction="in"` 的连接。
  - 对于 `HeatX` 冷热侧区分，还可以直接读 `Output\COLDIN`、`Output\COLDOUT`、`Output\HOTIN`、`Output\HOTOUT` 这几个字符串节点，直接返回对应流股名称。
  - 注意 `Heater` 上工艺物料的连接方向：有些通用遍历脚本用节点名后缀匹配 `'IN'`/`'OUT'` 去猜连接，容易把热流股（`Q1` 等）或者控制端口混进去；用流股侧 `SOURCE`/`DESTINATION` 加 `stream_type` 过滤最准确。

## 4. 单位换算：看起来差一点点，积少成多全是错

### 4.1 必须按每个节点的 `UnitString` 转换，不能假设全模型统一单位
同一个模型里：
- 泵的 `BRAKE_POWER` 单位可能是 `kW`；
- 加热器的 `QCALC` 或换热器的 `HX_DUTY` 单位却可能是 **`cal/sec`**（本例模型实测就是 `cal/sec`）；
- 换一个单位集保存的模型后，同一负荷字段又可能变成 `MW` 或 `Gcal/hr`（树里写作 `gcal/hr`）。
所以每次读取数值都应把 `(Value, UnitString)` 一起拿出来换算，绝不写死 `duty = float(node.Value)` 就当它是 kW。

### 4.2 Aspen 的卡路里是 IT 卡（4.1868 J），用 4.184 会让全厂热负荷整体偏低
Aspen 默认公制单位集（MET / METCBAR）采用的是**国际蒸汽表卡（International Table Calorie）**：
- `1 cal = 4.1868 J`，`1 cal/sec = 4.1868 W = 0.0041868 kW`；
- `1 Gcal/hr`（单位串常写 `gcal/hr`）= `4.1868 MJ / 3.6 s`... 换算到小时：`4.1868e6 J / 3600 s = 1163.0 W`? 这里仔细算一遍，别记错数！
  **精确计算**：`1 Gcal = 10⁹ cal = 10⁹ × 4.1868 J = 4.1868 × 10⁹ J`。
  除以 `3600 s/hr`：`4.1868 × 10⁹ ÷ 3600 = 1,163,000 W = 1163.0 kW`。（上面中间写 W 只是心算草稿：1 kW = 1000 J/s，所以 `4.1868e9 / 3600 / 1000 = 1163.0 kW`，结论正确。）
- **常见错误后果**：很多人背的是物理/化学教材热化学卡 `4.184 J/cal`，按 `1 cal/sec = 4.184 W` 去折算。4.1868 与 4.184 相差 **0.067%**。当模型里有几十台加热器、冷凝器和再沸器时，你手算或脚本算出来的热负荷会和 Aspen 报告里的数值**全部同方向偏低 0.067%**，一眼看去像有某种系统性误差，其实只是卡换算常数错了。统一换算表建议：

  | 单位字符串（忽略大小写与空格） | 换算成 kW 的系数 |
  |---|---|
  | `kW` | `1.0` |
  | `MW` | `1000.0` |
  | `W` / `J/sec` | `0.001` |
  | `cal/sec` | `0.0041868` |
  | `kcal/sec` | `4.1868` |
  | `kcal/hr` | `0.001163`（即 `4.1868 / 3600`） |
  | `gcal/hr`（Gcal/h） | `1163.0` |
  | `btu/hr` | `0.00029307107`（BTU 另有 IT/热化学小差异，一般按 `0.000293071`） |

  遇到不认识的单位字符串时返回 `None`（宁可标记缺失也不要默认乘 1.0 当成 kW）。

### 4.3 换热系数 U、面积 A、温度差 ΔT 的字段和单位串
- **面积字段**：`HeatX` 的总换热面积读 `Output\HX_AREAC2`（常见单位 `sqm` 即 m²）。很多模型里 `HX_AREAC` 是空的（None），只读 `HX_AREAC2`。`sqm` 和 `m2` 都是平方米单位字符串写法。
- **设计/输入传热系数 U**：读 `Output\HX_UAVD`（Aspen 用户输入的 U），实际计算出的 UA 值在 `Output\HX_UA`（常见单位 `cal/sec-K`，乘 `4.1868` 就是 `W/K`）。
  - `HX_UAVD` 的单位字符串常常是 **`cal/sec-sqcm-K`**（平方厘米 `sqcm`，不是平方米！）：换算成 W/(m²·K) 的系数是 `4.1868 W/(cal/s) × 10,000 cm²/m² = 41,868`！
    - 例如 `0.0203019 cal/(s·cm²·K)` × `41,868` = **`850.0 W/(m²·K)`**；
    - 另一个常见单位串是 `kcal/hr-sqm-K`（或 `kcal/hr-m2-K`），换算成 W/(m²·K) 乘 **`1.163`**（IT 卡：`4.1868 kJ/kcal ÷ 3.6 kJ/(W·h)` = `1.163`）。
  - 如果你的换算字典里只写了 `m2` 没写 `sqm`，或者漏了 `sqcm` 的 1 万倍面积换算，`U` 要么读成 `None` 让后续面积计算直接报错，要么把 `cm²` 当 `m²` 把 U 缩小 1 万倍——而 U 一旦小 1 万倍，你算出来的需求换热面积就会大 1 万倍！
- **温差字段**：`HX_DTLM` 是对数平均温差（单位 `C` 或 `K` 在温差下系数都是 `1.0`，不需要减 273.15），温差校正因子 `HX_FMTD` 无量纲。
- **换热器负荷与面积自洽核对**：可以用 `Q_验算 = U × A × LMTD × F` 与 `HX_DUTY`（统一成 kW）比较。如果二者完全吻合（相对差 <1%），只能说明简捷计算在形式上自洽，不能证明 U 选得合理（见第 02 篇循环面积说明）。

### 4.4 其他高频单位坑
- **温度**：流股 `RES_TEMP` 在公制单位集下通常是 `C`（摄氏度），但如果你用 `T-EST` 数组或动力学参数设置时单位变成了 `K`（开尔文），务必检查 `UnitString` 是否带 `K`（温标 `K` 转摄氏度要减 `273.15`，差 `273.15` 度！）。
- **体积与摩尔流量**：`l/min`（升/分）→ m³/h 乘 `0.06`；`l/hr` → m³/h 乘 `0.001`；`cum/hr` 或 `m3/hr` 本身就是 m³/h（`cum` 也是 Aspen 表示立方米 `cubic meter` 的常见字符串！不要看到 `cu` 开头就当成英制立方英尺——立方英尺是 `cuft`，立方米是 `cum`）。
- **质量流量单位 `ton/hr` 是美制短吨**：在 ENG 英制单位集下，Aspen 的质量流量单位 `ton/hr` 指的是美制短吨（short ton = 2000 lb = **907.18474 kg/h**），而不是公制吨（`tonne/hr` = **1000 kg/h**）。把 `ton/hr` 当公吨会少算约 9.3% 的流量！英制磅每小时是 `lb/hr`（× `0.45359237` 得 kg/h）。
- **压力单位字符串**：`bar`（1）、`kPa`（0.01 bar）、`MPa`（10 bar）、`atm`（1.01325 bar）、`psi` 或 `psia`（0.0689476 bar，注意区分表压 psig 与绝压 psia：Aspen 流股结果 `RES_PRES` 是绝压，`psia` 直接换算绝压，`psi`/`psig` 出现在压差或表压上下文时需结合上下文判断）。

## 5. 无界面（Headless）COM 与 `.bkp` 批处理的工程大坑

### 5.1 `Run2()` 返回值与退出时隐藏模态框导致进程永久挂死
- **`doc.Run2()` 的返回值在不同 build 上不一样，绝不能写成 `if not doc.Run2(): 判失败`**：
  - 实测 **Aspen Plus 41.0 OLE 服务**（V12 代）上，带 `/run` 成功重跑后 `doc.Run2()` 返回的是 **`None`**（无返回值），不是 `True`！`doc.Reinit()` 之后流股结果确实被清空（`RES_TEMP` 变 `None`），`Run2()` 约 12 s 后返回 `None`，结果全部重新算出、`CVSTAT=0`。如果你写 `if not doc.Run2(): raise` 或 `bool(doc.Run2())`，就会把一次成功求解误报成“Run2 返回 False”。
  - 也有场景实测 `Run2()` 确实明确返回 `False`（模型输入参数矛盾，比如某模块出口压力设成负绝压、三相参数段残留冲突、物性包初始化失败），它会很快返回 `False` 而没进入主迭代求解，结果是 77 个模块 `BLKSTAT` 与 `CVSTAT` 全为 `None`。
  - **正确写法**：`ret = doc.Run2(); run_return = None if ret is None else bool(ret)`，只有**明确 `False`** 才当“Run2 失败”；`None` 当“无返回值”，交给 `CVSTAT / BLKSTAT / 流股结果填充率` 去判（见 `scripts/aspen_check.py` 的 `evaluate_run`）。

  ```python
  doc.Reinit()
  ret = doc.Run2()                       # 41.x 成功时返回 None；不要 bool() 后当失败
  run_return = None if ret is None else bool(ret)
  ```
- **`Quit()` 时弹出不可见“保存修改”框导致进程挂死**：你改过一次参数或跑了一次模拟后，Aspen 文档的内部修改标记（`Saved`）会变成 `False`。如果你开着 `SuppressDialogs=True` 或 `Visible=False` 直接 `doc.Quit()`，某些版本的 Aspen 仍会弹出一个不可见的模态确认框问“是否保存更改？”，后台 Python 进程就会**永远卡死在 `Quit()` 这一行**。退出前标准写法：

  ```python
  try:
      doc.SuppressDialogs = True   # 打开模型前、退出前都可设
  except Exception:
      pass
  try:
      doc.Saved = True             # 仅用于临时副本；部分 build 上 Saved 只读，赋值抛 AttributeError，必须吞掉
  except Exception:
      pass
  try:
      doc.Quit()                   # 实测 Quit 后 AspenPlus.exe 还要几秒才从进程表消失，别当成卡死急着强杀
  except Exception:
      pass
  ```
  （在 Python 多线程调用 COM 的场景下，每个线程开头需各自调用 `pythoncom.CoInitialize()`；工程上推荐用多进程隔离代替多线程操作 COM，省心得多。）

### 5.2 批量参数测试必须用“子进程隔离 + 超时兜底 + 精确清理”
当你批量测试几十个不同的塔回流比/压力/板数方案时，某些极端参数组合会导致 Aspen 求解器后台进程崩溃或死循环：
- **实测崩溃现象**：COM 调用突然抛出 `(-2147023170, '远程过程调用失败。', None, None)`（`0x800706BE` RPC 调用失败），表示承载 Aspen 求解的进程已经异常退出，当前 `doc` COM 代理对象彻底失效，后续对该对象做任何调用都会报错。
- **正确的批量架构**：
  1. **父调度进程**只负责生成参数方案 JSON、拉起子进程、计时和收集结果 JSON；
  2. **每一个候选方案单独启动一个 `python run_one_case.py spec.json` 子进程**（硬超时如 `300 s`，超时直接 `kill` 子进程），子进程内部自己 `DispatchEx('Apwn.Document')` 新建独立实例跑完保存退出；
  3. **只清理本次新产生的后台 Aspen 进程**：父进程在启动每个候选前记录当前系统 `AspenPlus` 进程的 PID 集合；候选子进程超时或被强杀后，对比现在还在运行的 `AspenPlus` 进程，只针对“**本次新出现、且不在启动前 PID 集合里、并且 `MainWindowTitle` 为空字符串（无用户窗口标题）**”的进程 PID 调用结束。千万不要直接 `taskkill /IM AspenPlus.exe /F` 一刀切——那会把用户桌面上正开着做模拟的 Aspen 窗口也强杀，导致用户数据丢失！
  4. 实测这样隔离后，即使某个候选出现 RPC 崩溃，紧接着下一个候选新建子进程也能正常跑完并成功收敛。

### 5.3 用 Python 直接编辑 `.bkp` 文本的坑：编码、分隔符、参数命名
`.bkp` 是 Fortran 风格的文本输入文件，适合批量生成候选模型，但编辑时必须遵守它的语法习惯：
1. **文件编码用 `latin-1`，不要用默认 UTF-8**：`.bkp` 内部是单字节 ANSI/latin-1 编码，里面可能有特殊字符字节。用 `encoding="utf-8"` 去读再写回，轻则 `UnicodeDecodeError`，重则把非 ASCII 字节转成两字节 UTF-8 序列导致 Aspen 解析器读取错位。统一 `read_text(encoding="latin-1")` 和 `write_text(encoding="latin-1")`，保证一个字节对应一个字符。
2. **块分隔与单位类型码**：每个模块参数段以 `\ \ `（反斜杠加两个反斜杠，中间空格）分隔不同子节，块尾结束符为 `\ \ ` 再加终止行格式；参数后的 `<20>`、`<22>` 这类尖括号数字是 **Aspen 输入参数的单位类型代码**（例如 `<20>` 对应压力类单位、`22>` 对应温度类单位）。如果你正则替换一个参数行时把 `<20>` 单位码删掉或写错，Aspen 会按错误默认量纲解释这个数值（又可能差 1000 倍！）。替换数值时保留原行尾的单位码和索引格式。
3. **温度初值 `T-EST` 段格式**：初值段在 `.bkp` 里通常写作形如：
   ```
   T-EST TEMP-STAGE = 1 TEMP-EST = 85.0 <22> <4> / TEMP-STAGE = 2 TEMP-EST = 88.2 <22> <4> ...
   ```
   板号项之间用 `/` 分隔，各属性组之间用 `\` 分隔。插入位置要放在该块参数段的合法位置（例如紧随 `FRACT1` 等常规参数段之后、`KLL-VECS` 之类的求解器向量段之前，别插到块结束符之外）。写完后先用一个小模型 `InitFromArchive2` 试导入，确认 Aspen 能正常装载再批量生成。
4. **`.bkp` 文本参数名 vs COM 数据树节点名不一样**：
   - `.bkp` 文件里写：`BASIS-RR`、`DP-COL`、`NO-PHASE`、`CONV-METH`（连字符 `-`）；
   - Python COM 数据树 `\Data\Blocks\<塔>\Input\` 下节点名是：`BASIS_RR`、`DP_COL`、`NO_PHASE`（下划线 `_`），而 `D:F` 两边都是冒号。
   如果你在 `.bkp` 文本里改了一遍，又在 COM `Input` 里覆盖一遍，以 COM 覆盖为准。无论用哪种方式改参数，**在 `Run2()` 之前把改过的节点值重新读回来打印一次（Input echo）**，确认值和路径都对得上再跑——不要默认 `node.Value = x` 一定生效了。
5. **优先直接写 COM `Input` 叶子节点的 `Value`**：如果只是改几个连续可调参数（压力、回流比、D:F、进料板号），不需要文本拼接 `.bkp`，直接 `doc.Tree.FindNode(r"\Data\Blocks\T0205\Input\BASIS_RR").Value = 6.0` 更干净，由 Aspen 内部负责参数合法性关联。只有批量改块类型、重建复杂初值段或批量派生文件时才用文本改 `.bkp`。

### 5.4 保存正式文件后，关掉重开做一次“冷启动复现”
模型在你当前的 Python 会话里跑通了，不代表你存盘发给别人后别人打开也能跑通（中间可能有旧的运行状态缓存、未写入的临时物性文件或未保存的设定）。
**标准交付验证闭环**：
1. 在内存中跑通并收敛后，把正式模型按需要保存为三种格式：用 `doc.SaveAs(r"...\final.bkp")`、`SaveAs(r"...\final.apw")`、`SaveAs(r"...\final.apwz")`（SaveAs 会按给定扩展名选择对应格式）。
2. 执行 `try: doc.Saved = True except: pass` 和 `doc.Quit()` 彻底关闭这个自动化 Aspen 进程（等几秒让 `AspenPlus.exe` 退出）。
3. **另起一个全新的 `DispatchEx('Apwn.Document')`**，分别打开刚保存的三个文件，执行 `doc.Reinit()` 然后 `doc.Run2()` 完整冷启动重跑一遍（记住 `Run2()` 成功可能返回 `None`，用 `CVSTAT`、流股 `RES_*` 是否重新填满来判断是否真的跑过）。
4. 核对三次重跑的 `CVSTAT` 是否都为 `0`、关键塔 `BLKSTAT` 是否与交付前一致、关键产品流量和组成是否一致。三份文件都能独立复现收敛，这套 Aspen 模型才算真正修完并交付可靠。

## 6. 外部脚本间传递 Aspen 数据的通用防错习惯

当你把 Aspen 读出的数据导出成 JSON 或表格，再交给另一个 Python 脚本做后处理（衡算、选型、画图）时，常见错误包括：
- **物性来源与温度不匹配**：外部补录或缓存的饱和蒸气压 `p_v`、比热、密度没有标注对应的**流股温度**，如果后续修改了模型温度参数，后处理脚本还读缓存里的旧 `p_v` 就会算错 NPSHa。缓存物性最好连同温度/压力一起存，并在温度变化超过阈值（如 2 ℃）时强制重新计算或清空缓存。
- **列表与字典结构混用**：`streams`（流股列表）、`blocks`（设备列表）、`connections`（连接列表）用列表存储，公用工程或组分表若用字典按名称键控存储，后处理遍历时统一先规范化成 list of dict（如字典形式 `list(d.values())`），避免 `for item in utilities` 只遍历出了键名字符串然后报 `'str' object has no attribute 'get'`。
- **单位随快照丢失**：导出 JSON 时只导出了换算后的浮点数字，没注明是 kW 还是 cal/sec、是 bar 还是 MPa。建议快照里关键物理量直接统一成明确的国际/公制工程单位（温度 ℃、压力 bar（绝压）、质量流量 kg/h、体积流量 m³/h、功率/热负荷 kW、面积 m²、比热 J/(kg·K)、导热 W/(m·K)、粘度明确标单位 Pa·s 或 cP），并在字段名里直接带单位后缀（如 `mass_flow_kgh`、`pressure_bar`），杜绝下游脚本二次换算出错。
