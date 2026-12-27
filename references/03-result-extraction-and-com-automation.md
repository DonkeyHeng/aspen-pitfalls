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

### 1.5 ROT moniker 后缀别漏 `.apt`：未另存的模板新建模型会被漏枚举或错当源模型
- **现象（2026-12-27 在 Aspen Plus V15 实测）**：用户在 Aspen 里用默认模板新建一个模拟（窗口标题类似 `Simulation 1`，尚未「另存为」），此时枚举运行对象表（ROT）里的 moniker 显示名**以 `.apt` 结尾**（形如 `...\GUI\Templates\BlankSimulation.apt`），而不是 `.apw` / `.bkp`。如果软件只筛选 `.apw`、`.bkp`、`.apwz`、`.bkpz` 四种后缀，就会**漏掉当前打开的模型**，在界面上误报「没有找到打开着的 Aspen 模型」；依赖当前会话补读物性的模块也会跟着降级成「物性不可用」。
- **后缀白名单应包含五种**：`.apw`、`.bkp`、`.apwz`、`.bkpz`、**`.apt`**（注意去后缀大小写比较，显示名可能带 `!\` 尾缀，先清理再判断）。
- **枚举得到 `.apt` ≠ 能拿它补读历史工况**：未另存的 `.apt` 在 ROT 里的路径指向**模板文件**（如 `BlankSimulation.apt`），并不是用户模型的 `.bkp/.apw` 路径。软件若用「当前打开模型路径 == 历史工况记录的来源 `model_path`」做一致性门禁，这类未另存模型**永远匹配不上任何已存工况**——这是保护机制在起作用，不是新 bug。
- **正确分层处理**：
  1. 「检测用户是否打开了 Aspen 模型」用含 `.apt` 的完整后缀枚举；
  2. 「向某条已存工况补读数据/物性」仍坚持 **同模型路径 + 同 Run ID（Run-Status 的 `RUNID`）双重匹配**，未另存或空白未 Run 的 `.apt` 模板明确提示用户「先打开对应模型文件或另存后重试」，绝不拿空白模板的数据去回填旧工况；
  3. 附着成功后用项目自身 `attach()` 返回的会话即可，无需为附着 `.apt` 重新 `Open` 或 `DispatchEx` 另起进程。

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

### 2.3 多线程调用 COM 的 STA 线程亲和与跨进程互斥（桌面服务 / 多客户端并发读 Aspen）
把在线读取封装成后台 HTTP 服务、MCP Server 或多个工作线程共用时会踩两个底层 Windows 坑：

1. **COM 对象有套间（Apartment）线程亲和性，不能跨线程直接用**：
   - 某线程 `CoInitializeEx(None, pythoncom.COINIT_APARTMENTTHREADED)` 后创建的 `doc`、`FindNode` 返回的节点，默认绑定在这一条线程上；换一个工作线程去拿 `node.Value` 会报 `com_error`（典型 `0x8001010E`：应用程序调用一个已为另一线程整理的接口 / RPC_E_WRONG_THREAD）。
   - **稳妥架构**：起一个**固定的单条 STA worker 线程**（`queue.Queue` 投递闭包/函数调用，`concurrent.futures.Future` 或 `asyncio.wrap_future` 把结果拿回 `asyncio` 协程），线程内开头 `CoInitializeEx(COINIT_APARTMENTTHREADED)`、退出前 `CoUninitialize()` 严格配对；**所有 `doc`/节点对象永不传出这条线程**，跨线程只传纯 Python 句柄 token（内部用字典映射回真实 session 对象）和纯 dict 快照。
   - `pythoncom` / `win32event` 必须**函数内惰性 import**，保证无 pywin32 的环境（如 Linux CI 或只跑离线解析的机器）导入模块时不炸。
2. **Windows 命名互斥锁（Mutex）有线程所有权**：
   - 多个进程（桌面后端、CLI、MCP Server）同时读同一个 Aspen 实例会互相干扰，可用进程级互斥锁约定串行，例如 `win32event.CreateMutex(None, False, r"Local\MyApp.AspenLiveRead")` + `WaitForSingleObject(handle, timeout_ms)`。超时必须抛明确业务错误（如 Aspen 忙 / 不可用），**超时时也要 `CloseHandle`**；返回 `WAIT_ABANDONED`（上次持锁进程崩溃）按已获锁处理但要谨慎检查状态。
   - **取锁、执行 COM 业务、`ReleaseMutex` 必须在同一条线程内完成**：如果在 worker 线程 A 里拿锁、回到 async 协程里 await 后由线程池另一条线程释放，会直接失败或行为异常。最简单的做法是在 worker 线程内部包一层 `call_exclusive` 同步执行「取锁 → 调用 → 释放」。
   - 注意覆盖范围：互斥锁只有在**所有读取入口都接入同一把锁名**时才真正生效；只接了 MCP 入口而桌面 HTTP/CLI 没接，跨入口同时读仍要错开使用。
   - 只读接口若带「读取并保存」参数（如 `save=True` 会写本地工况数据库、`save=False` 只返回快照），务必把 `save=False` 做成**纯内存只读链路**——实测有服务层的 `read_and_save()` 在底层 `read()` 里就顺手写库，误把它当只读接口调用会造成未授权写库。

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
- **面积与输入 U 字段含义**：`HX_AREAC2` 是模型计算输出的面积字段，`HX_UAVD` 是用户输入的传热系数设定值。软件在界面或导出数据里应把「模型设定值」与「计算结果值」分清楚标注，不要混成同一类字段；不同模拟模式（简捷 Shortcut vs 严格 Rating）输出的面积字段来源不同，展示时建议附带模型模式说明。

### 4.4 其他高频单位坑
- **温度**：流股 `RES_TEMP` 在公制单位集下通常是 `C`（摄氏度），但如果你用 `T-EST` 数组或动力学参数设置时单位变成了 `K`（开尔文），务必检查 `UnitString` 是否带 `K`（温标 `K` 转摄氏度要减 `273.15`，差 `273.15` 度！）。
- **体积与摩尔流量**：`l/min`（升/分）→ m³/h 乘 `0.06`；`l/hr` → m³/h 乘 `0.001`；`cum/hr` 或 `m3/hr` 本身就是 m³/h（`cum` 也是 Aspen 表示立方米 `cubic meter` 的常见字符串！不要看到 `cu` 开头就当成英制立方英尺——立方英尺是 `cuft`，立方米是 `cum`）。
- **质量流量单位 `ton/hr` 是美制短吨**：在 ENG 英制单位集下，Aspen 的质量流量单位 `ton/hr` 指的是美制短吨（short ton = 2000 lb = **907.18474 kg/h**），而不是公制吨（`tonne/hr` = **1000 kg/h**）。把 `ton/hr` 当公吨会少算约 9.3% 的流量！英制磅每小时是 `lb/hr`（× `0.45359237` 得 kg/h）。
- **压力单位字符串**：`bar`（1）、`kPa`（0.01 bar）、`MPa`（10 bar）、`atm`（1.01325 bar）、`psi` 或 `psia`（0.0689476 bar，注意区分表压 psig 与绝压 psia：Aspen 流股结果 `RES_PRES` 是绝压，`psia` 直接换算绝压，`psi`/`psig` 出现在压差或表压上下文时需结合上下文判断）。

### 4.5 公用工程（`\Data\Utilities`）节点：类型码截断、镜像温度对、源表压力缺失与假字段 `UTL_DUTY`
软件把换热器负荷关联到公用工程、或读取公用工程温度/焓时，`\Data\Utilities\<名称>` 下有**两类不同用途的节点**（输入源定义 vs 运行结果），混用会读出空值或假值。以下均于 2026-12-27 在本机 Aspen Plus V15 的 22 项源公用工程（`U-1`~`U-22`）上实测核对。

1. **公用工程不是物料流股，别去 `STRM_UPP` 找它的物性**：
   - 模型里配置的公用工程在 `\Data\Utilities\<位号>` 下，**没有对应的物料流股 `stream` 名**，因此也没有 `Output\STRM_UPP` 物性集节点。把它当普通流股去读 `PBUB/MUMX/CPMX/KMX` 只会全 `None`。
   - 运行结果标量在 **`Output`** 下：进出口温度 `Output\UTL_IN_TEMP` / `UTL_OUT_TEMP`、进出口单位质量焓 `Output\UTL_ENTH_IN` / `Output\UTL_ENTH_OUT`（实测默认单位 `cal/gm`，即 `kcal/kg`，换算 `kJ/kg` 乘 **`4.1868`**）、质量流率 `Output\UTL_TRATE`。物性缺失时，非等温公用工程可用 `Δh/ΔT` 反推 `cp`、等温冷凝蒸汽用进出口焓差取潜热，但必须在元数据里标记「非三项实测」。
   - **假字段坑：`Output\UTL_DUTY` 读回来是常量 `1`（单位 `cal/sec`）**——和流股开关位 `TEMP_OUT` 一样是标志位，不能当负荷值用！公用工程负荷要读它所挂换热器模块的 `QCALC` 或按流股/焓差核算，绝不直接取 `UTL_DUTY`。

2. **`UTILITY_TYPE` 落点因版本/输入态而异，且有字符串截断与粗分类**：
   - 候选路径依次回退：`Output\UTILITY_TYPE` → `Input\UTILITY_TYPE` → `Input\UTL_TYPE`（代码中实测三条都要备）。
   - **10 字符截断**：Aspen 该字段把 `REFRIGERATION` 截成了 **`REFRIGERATIO`**（前 10 个字符）。写 `== "REFRIGERATION"` 严格相等会漏掉全部制冷剂源项，必须做别名归一（`REFRIGERATIO` ↔ `REFRIGERATION` ↔ `REFRIGERANT`）。
   - **类型码是粗粒度而非具体介质**：实测 `U-13` 空气的 `UTILITY_TYPE` 是 **`GENERAL`**（不是 `AIR`），热油、明火加热器也都是 `GENERAL`；细分介质需结合名称/`fluid` 归类，不能只靠 `GENERAL` 区分油和空气。

3. **内置源公用工程源表（Source Utilities，`U-1`~`U-22`）的设定值在 `Input` 下，压力大多没有数值**：
   - 源表设定进出口温度读 `Input\TIN`、`Input\TOUT`（本机实测单位 `C`，未运行模型也有输入值）；而输出压力节点（如 `Output` 下的进出口压力字段）在**未运行**的模型上返回 `None`。
   - **压力缺失是常态，绝不补 0 或默认 1 atm**：实测 22 项源定义里只有 3 项在 `DESCRIPTION` 说明文字中给了标称压力——`U-2` 中压蒸汽 `127 psia`（≈ `8.7563 bar`）、`U-3` 高压蒸汽 `572 psia`（≈ `39.438 bar`）、`U-12` 冷却水 `1.0 atm`（= `1.01325 bar`）；其余 19 项（含 `U-1` 低压蒸汽）源定义里**没有压力数值**。读压力必须按节点 `UnitString`（可能是 `psia`、`atm`、`bar` 或 `MPa`）换算，源表无压力就返回 `None` 并标记来源为「未标压力」，让用户按实际管网绝压手填。

4. **按温度匹配源公用工程会撞「镜像温差对」：必须同时校验类型码与温变方向**：
   - 实测源表里有成对的镜像温度设定：`U-1` 低压蒸汽（冷凝放热）`125 → 124 ℃` 与 `U-14` 低压蒸汽生成 `124 → 125 ℃` 只差 1 ℃ 且方向相反；制冷剂蒸发（如 `U-8` `-24 → -25 ℃`）与制冷剂冷凝（`U-17` `-25 → -24 ℃`）同样互为镜像。
   - 如果软件用「进出口温度 ±1 ℃ 容差」去匹配源表而不看温变方向，就会把蒸汽冷凝错配成蒸汽发生、把蒸发错配成冷凝。**正确匹配三要素缺一不可**：① 归一化后的 `UTILITY_TYPE` 类型码一致；② 温变方向一致（`(T_out - T_in)` 正负号相同，区分放热冷却与吸热升温）；③ 温度偏差在容差内（如 ±1 ℃）取距离最小者。
   - 另外不要按公用工程位号名（`MS`/`LS`/`U-1`）硬匹配源表——用户模型里的位号名可以自定义（如 `MS` 表示 247 ℃ 自定义蒸汽），位号名对得上不代表是同一源项；只按**类型码 + 温变方向 + 实际生效温度**匹配。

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

### 5.5 不得不用桌面自动化（鼠标键盘/剪贴板）替用户在 GUI 里配物性集时的坑
有时模型物性集没配，用户希望你直接在他桌面上帮他建好物性集并跑一遍。能用 COM 尽量用 COM，若必须模拟界面操作，下面这些坑每一个都会让脚本“看起来在跑、实际啥也没改对”：

1. **中文输入法拦截英文输入**：系统当前挂着微软拼音等中文输入法时，`keybd_event` / `SendInput` 发送 `PBUB` 这类英文字母会被拼音输入法截成拼音组合（候选框弹出，单元格里啥也没有）。**改用剪贴板 `SetClipboardData(CF_UNICODETEXT, text)` + `Ctrl+V` 粘贴**可完全绕开输入法。
2. **单元格没进编辑态就粘贴 → 触发表格批量粘贴与模态框轰炸**：
   - WPF 表格里单击 `*` 占位行常常只是“选中行”，未打开单元格编辑器；此时 `Ctrl+A` 是**全选整张表**，`Ctrl+V` 变成**多单元格批量粘贴**！Aspen 会弹出「多个属性」说明框（一个物性集含多个属性时反复弹），或者因为覆盖已有行弹出「Aspen Plus：**此 ID 或 ID 组合已经指定过了**」模态警告框。
   - 一旦模态框弹出，后续脚本所有 `click` 和键盘输入全被它吞掉，脚本报“已点击”其实一步都没执行（还会叠出一串相同标题的模态框！）。
   - **正确纪律**：每次写单元格后**截图或扫描像素核对行数与行文字色**，不要只发动作不看结果；辅助循环里主动用 `EnumWindows` 查找标题为 `多个属性` 或模态 `#32770` 的窗口，激活后 `Enter` 关闭再继续（对“多个属性”提示框可在第一次出现时勾上「不再显示此消息」）。物性代号粘进输入框后，**纯文本失焦不一定会被模型接受**（实测有时只在下拉列表里点选高亮项才真正提交出行）——养成打开下拉列表点击匹配项或点表格外验证下一行 `*` 出现的习惯。
3. **行定位别只按固定像素坐标猜，也别只扫灰色边框线**：编辑器展开/收起时行高会在 32px～41px 间变化，功能区切到「主页」或「模拟」页签时「运行」「重置」按钮的 x 坐标也完全不同（实测按物性页坐标点“重置”点到了别的按钮，弹出一个「重新初始化」对话框没关，后续点“运行”全被它挡住）。像素定位行位置时，黄色选中行的边框不是灰色会导致扫描漏行；更稳的是扫第一列物性代号文本的蓝色像素带质心，并先用截图确认没有残留对话框（如「重新初始化」框要先激活回车关掉）。
4. **最危险的一条：绝不要强杀正在与 Aspen 做 GUI/剪贴板交互的辅助脚本进程**：
   - 实测在一次跨进程脚本超时后用任务管理器方式强杀脚本，正在同步等待它响应的 Aspen 主线程从此**永久卡死**：窗口标题变 `ASPEN... (未响应)`、CPU 5 秒增量为 `0`、模拟引擎子进程 `apmain.exe` CPU 增量也是 `0`，`PostMessage` 发 `Esc` / `WM_CANCELMODE` 甚至 `CloseMainWindow()` 全部无效（主线程根本不消费消息队列）。
   - **预防**：所有外部 Python 辅助脚本设内部总超时后**自然退出**，别从外部 `kill`；读取窗口标题用带超时的 `SendMessageTimeoutW(hwnd, WM_GETTEXT, ..., SMTO_ABORTIFHUNG, 800ms, ...)`（注意 64 位下 `lParam` 声明为 `ctypes.c_void_p`），不要用会无限阻塞的 `win32gui.GetWindowText(hwnd)`。被卡死的 Aspen 只能结束该进程重开——**动手前务必备份原 `.bkp` 并核对 SHA-256 与源文件一致**，操作全程不点保存，重开后损失为零。
   - 新打开的模型在 ROT 里注册成功**不等于 GUI 引擎已就绪**：实测 ROT 已能列出模型，但左下角状态栏还在「正在加载模拟引擎...」（约 50～60 s 才加载完）。等待条件应同时满足窗口标题出现 `<模型名>.bkp - Aspen Plus V15` 且不含「未响应」。

---

## 6. 离线解析已运行 `.bkp` 结果段（不启动 Aspen 直接读结果）

当机器上没有可用 Aspen 会话、不想为读结果启动十几秒到一分钟的 OLE 引擎，或者要批量预览多个历史模型时，可以直接解析**已运行并保存的 `.bkp` 文本备份**。但 `.bkp` 的**结果段（`DSET`/`IDSET`/`LSET`）格式和输入段完全不同**，下面全是拿真实已运行模型与在线只读 COM 快照逐字段对拍出来的结论（离线结果已做到流股标量/组成/焓、设备主结果、塔板温压/流量/负荷剖面、连接拓扑、收敛判定与 COM 100% 一致，且通过入库重算校验）。

### 6.1 三道文件入口硬闸：不是叫 `.bkp` 就有结果
1. **`.apw` 是 OLE2 二进制工程文件，不是文本备份**：文件头 magic 字节是 `D0 CF 11 E0 A1 B1 1A E1`。用户常把 `.apw` 和 `.bkp` 混在一起选进来，报错要明确告诉用户「请在 Aspen Plus 中另存为备份文件 `(*.bkp)`」，并**只显示文件名、不要回显整条个人绝对路径**（接口错误消息会原样展示给用户或 AI Agent）。
2. **文件头 `MM ... FLAVOR "NO"` 是未运行的纯输入备份**：实测一批未运行的 `.bkp`（文件还有几百 KB 到 1.8 MB）文件头写着 `FLAVOR "NO"`，全文 **0 条 `DSET`**（里面只有 `startlibrary`、输入参数和物性数据，没有结果段）。必须设硬闸：**同时存在 `DSET STREAM` 和 `DSET BLOCK` 结果段才允许继续解析**，缺任一返回 422 并提示先运行模型另存 `.bkp`。绝不能拿输入段的流股位号凑出“空流股列表”再给一个收敛绿勾。
3. **文本编码用 `latin-1` 读保字节**：解析时可用 `utf-8 (errors="replace")` 或 `latin-1` 读数值区（纯 ASCII 数值不受影响），但如果要把原始字符串写回，遵守 §5.3 的 `latin-1` 规则。

### 6.2 结果数值后的 `<U>` 不是“全局单位编号”，而是量纲内部的变体序号！
这是结果段解析最反直觉、也是最容易“全错”的一点。注意区分 **`.bkp` 输入段参数后的 `<20>`/`<22>`（量纲代码，见 §5.3）** 和 **`DSET` 结果数值后的 `<U>`（变体序号）**：

- 在 `DSET` 结果数值里，同一个标签 `<3>` 会**同时**出现在温度、压力和流量后面。实测一条流股 6 元摘要 `25.0 <4>  41.01325 <5>  1407.9 <3>` 里 `<4>` 是 ℃、`<5>` 是 bar、`<3>` 是 kg/hr；而另一条流股温度后也出现 `<3>`，此时它是 **K**（`373.15 <3>` = 373.15 K），压力后 `<3>` 是 **`atm`**！所以**不存在 `<N>` → 单位字符串的全局扁平字典**（类似 `{3: "bar"}` 的写法必然错一大半）。
- 真实规则是三元组 `(量纲号 D, 变体号 U)`：
  - **量纲号 `D`** 写在前面的 `IDSET` 字段定义里（如温度 `<22>`、压力 `<20>`、质量流量 `<10>`、体积流量 `<12>`、摩尔流量 `<11>`）；
  - **变体序号 `U`** 是数值后面尖括号里的数字（1-based），**没写 `<U>` 时用输入段 `UNITSET BASESET = ... (...)` 向量里第 `D` 个位置的默认变体号兜底**（`UNITSET` 里值 `3` 是 Aspen 大多数维度 `MET` 基准的默认变体，非 3 的位置正好对应压力 bar、温度 C 等自定义项）。
- **官方单位对照表在 COM 树根部就有，不用自己瞎编**：打开任意一个 Aspen COM 实例，读取根树下的 **`Unit Table`** 节点（路径直接 `tree.FindNode("Unit Table")`）：
  - `Unit Table` 的每个子节点代表一个量纲，**它的 `.Value` 就是量纲号 `D`**（如 `22` 为 `TEMPERATURE`、`20` 为 `PRESSURE`、`10` 为 `MASS-FLOW`）；
  - 它的 `Elements` 子节点按 **1-based 第 `U` 个**的 `.Name` 就是变体 `U` 的单位字符串（例如温度第 4 项 `C`、第 3 项 `K`；压力第 5 项 `bar`、第 3 项 `atm`；质量流量第 3 项 `kg/hr`）；
  - 这份表是 **Aspen 软件内置常量（155 个量纲），不含任何具体模型的数据**，完全可以从 COM 导出一次存成纯 Python 常量文件（如 `UNIT_VARIANTS_BY_DIM: dict[int, tuple[str, ...]]`），离线解析时纯查表得到单位字符串，再交给和 COM 相同的 `convert(quantity, value, unit_label)` 函数换算。实测用这套 `(D, U)` 查表 + 同一套换算函数，离线结果与 COM `UnitString` 换算后**相对误差为 0**。
- **单位表标签写法与手写换算表键名要加同义别名**：`Unit Table` 返回的标准标签有 `Watt`、`kg/sec`、`kmol/sec`、`cum/sec`、`gm/sec`、`N/sqm`（即 Pa）等，若你的换算表键是 `w`、`kg/s`、`pa`，需加一层小写别名映射（以及纯算术无歧义的 `MMkcal/hr`→`1163.0 kW`、`mol/min`→`0.06 kmol/h`）。**但 `MMscmh` 这类标准状态体积流量单位依赖基准温度压力设定，不是纯换算系数——标准温压不明时绝不硬猜系数，留 `None` 并记入单位缺口 `unit_gaps`。**
- **溢出/无效数值标记是 `*`、`**`、`***`**：Fortran 打印宽度装不下大数时会输出一串星号。星号必须解析为 `None` 并记 `overflow_value` 缺口，**绝不能转成 `0.0`**（压差、热负荷为 0 和溢出完全是两回事）。

### 6.3 记录结构：`DSET` 子记录要按位号聚合，字段靠 `LSET`/`IDSET` 递归展开
- **一条流股在 `.bkp` 里占多行 `DSET`**：形如
  `DSET STREAM MATERIAL <位号> <子记录名> @L_xxx ( ... )`
  常见子记录有 `STR_MAIN`、`RES_STR`、`STRM_XY`、`STR_PHAS`、`STRM_UPP`（共 7 类）。若把每个 `DSET` 头当成一条流股，**121 条流股会被拆成 726 条“流股”**且大部分字段为空！必须按 **`tokens[3]`（流股位号）聚合**；设备按 `DSET BLOCK <类型> <位号> <子记录名>` 中的 **`tokens[3]`（设备位号）**聚合（`tokens[2]` 是块类型如 `PUMP`、`HEATX`、`RADFRAC`）。
- **`IDSET` 字段布局语法**：形如 `IDSET ID_1303 (PROPERTIES) (7001 *2 <22> 7002 *2 <20> 8103 *2 <10> 7003 *2)`：
  - 第一个括号是类别（`PROPERTIES`、`COMPONENTS`、`TRAY_NO` 等），**第二个括号里才是字段列表**；
  - 每个字段三项一组：属性键（数字 ID 或字符串代号）+ `*类型码` + 可选 `<量纲D>`。类型码 `*2` 实数、`*1` 整数、`*6` 字符串、`*5` 特定文本；不带 `<D>` 表示无量纲（如泵效率 `CEFF`）。
- **`LSET` 引用展开是一门小语言，不能只做扁平字符串替换**（下面记法已用全文件几千条 `DSET` 的 `展开字段数 == 数值数` 严格校验）：
  1. `%名字` 引用一个 `IDSET` 或另一个 `LSET`（允许**嵌套括号分组**和空格并列拼接）；
  2. **`A & B` 是“模板重复（叉积）”**：把序列 `A` 按 `B` 的元素个数整体重复 `len(B)` 次，且 **`&` 的优先级高于空格并列拼接**！
     - 例 1：`%ID_NCCNS`（18 个组分名）`& %ID_1316`（5 个组成键 X,X1,X2,Y,MASSFLOW）= 把 18 个组分模板**重复 5 次得到 90 槽位**（所以组成正好是 5 个 18 组分切片！），后面再拼接 `%ID_1315`（1 个哨兵键 `757`）= **91 个槽位**，与 `STRM_XY` 实际 91 个数值精确相等；
     - 例 2：`%ID_495`（1 个温度属性 `31`）`& %ID_494`（45 板模板）= 把温度属性**重复 45 次得到 45 槽位**（板温向量）；
  3. **`( #N )` 纯计数模板**：如 `IDSET ID_494 (TRAY_NO) ( #45)` 表示 45 个序号槽位占位（占位元素 `key=None`，只为提供长度模板）；
  4. 标签名 `@L_xxx` / `ID_xxx` **每个文件导出编号都不同**，必须随读文件流式记录当前最新的 `IDSET`/`LSET` 定义表实时展开；展开结果长度与数值 token 数不一致（如遇到文本计数行多组括号、`CONV-SUM` 历史记录）时**整组跳过该记录，绝不截断或错位硬对齐**。同时给递归深度（如 20）和展开总槽位数（如 20 万）加上限，防畸形文件撑爆内存。
  5. **分词要保护引号内空格**：日期/错误文本形如 `"JANUARY 1, 2026   1:00:00 P.M."` 内部有大量空格，用 `.split()` 会把一个字符串拆成 6 个 token 导致后面字段全部错位。用正则 `r'"[^"]*"|<[^<>]*>|[^\s()]+'` 分词后，再把数值 token 与其后紧邻的 `<U>` 配成 `(value_token, U_or_None)` 对。

### 6.4 核心物理量、塔剖面、连接与设备字段在结果向量里的位置（实测对照表）
找到 `IDSET` 里每项的官方含义，最权威的编号来源是 Aspen 安装目录自带的属性字典文件 **`Engine/Xeq/rcpropnu.dat`**（纯文本，每行 `编号  官方英文名`，如 `7001 TEMP`、`41142 HMX_MASS`、`1 QCALC`、`1052 QNET`；同名键出现多行时结合量纲 `dim` 判断物理意义）。

| 数据类别 | 来源子记录（`DSET` 第 5 个 token） | 取值规则（先 `LSET`/`IDSET` 展开对齐，再按 key 或定偏移取） | 常见坑 |
|---|---|---|---|
| 流股 6 标量 | `RES_STR`（固定 6 元） | 按 key：`7001` 温度、`7002` 压力、`8103` 质量流量、`204` 体积流量、`8101` 摩尔流量、`7003` 汽化率（`7003` 无量纲不带 `<U>`，原值直取） | 气相纯流股 `vap_frac=1` 也是正常值，别当缺失 |
| 流股焓与源汇位号 | `STR_MAIN`（混合 90+ 槽） | 按 key：`41142` = `HMX_MASS`（质量焓，`enthalpy` 量纲换算 kJ/kg）、`2002` = `HMX`（摩尔焓，`enthalpy_molar` 换算 kJ/kmol）、`41143` = `HMX_FLOW`（能量流，`energy_flow` 换算 kW）；`123`/`124` = `SOURCE`/`DESTINATION` 源设备/目标设备位号 | COM 树上 `HMX` 目录 `.Value` 是 `1`，但 `STR_MAIN` 向量里 key `2002` 对应的数值是**真实摩尔焓**！若 `41143` 缺失但质量焓与质量流量有值，按 `m(kj/kg)*m(kg/h)/3600` 回退能量流 |
| 流股组成 | `STRM_XY` | 组分数为 `N` 时长度常为 `5N` 或 `5N+1`（末尾多哨兵）：`[0:N]` 为 `x_liq`（键 36）、`[3N:4N]` 为 `y_vap`（键 39）、`[4N:5N]` 为各组分质量流量（键 8103，注意单位换算 `mass_flow`） | 中间 `X1`/`X2` 分片是第二/第三液相分率，别把它当成 Y；液相分率之和应≈1（可当自检） |
| 流股泡点/粘度（供泵 `p_v`、`μ`） | `STRM_UPP` | 常见 26 槽布局：`0..3` 为汽相 `(PBUB,MUMX,CPMX,KMX)`，`22..25` 为液相同序四元组 → 液相 `PBUB`（pos 22，压力单位换算 bar）作泵 `pv_bar`、液相 `MUMX`（pos 23，粘度换算 cP）作 `mu_cp`（取不到液相粘度再退汽相 pos 1） | 未配置物性集时整条流股可能没有 `STRM_UPP` 或值不足 26 项，按缺失留 `None` 不报错 |
| 设备热负荷 | `RES_Q` / `HTX_RES` / `MCMP_RES` | 优先级与 COM 一致：`QCALC`（key `1`，dim `13`）→ `QNET`（key `1052`，dim `13`）→ `HX_DUTY`（key `944`，dim `13`）；负荷单位常为 `cal/sec` 乘 `0.0041868` 得 kW，注意冷凝负荷本身为负原样保留 | 块热负荷键 `1` 只有在 `dim=13`（热流量纲）时才是热负荷！键号必须和 `dim` 一起判 |
| 设备功率 | `RES_W` / `MCMP_RES` | 优先级：`BRAKE_POWER`（key `16`，dim `19`）→ `ELEC_POWER`（key `17`）→ `MCompr` 专用 `MCMP_RES` 里 `WNET`（key `22`，dim `19`，多级压缩总净功率 = 各级 `BRAKE_POWER` 之和）；标记来源 `BRAKE_POWER`/`ELEC_POWER` | 多级压缩机 `MCompr` 的逐级 `BRAKE_POWER` 数组在 `MCMP_PRF`（一 stage 一项），别把第一级功率当总功率，用 `MCMP_RES` 的 `WNET` |
| 换热器面积 | `HTX_RES` | `HX_AREAC`（key `945`）→ `HX_AREAP`（key `946`），`area` 换算 m² | `HX_AREAC` 常是 `*` 空，自动落 `946` |
| 泵扬程/流量/效率/压升 | `RES_W` | `HEAD_CAL`（key `30119`，dim `33` `length` → m）、`VFLOW`（key `19`，dim `12` `volume_flow` → m³/h）、`CEFF`（key `21`，dim 为 `None` 无量纲小数直接取）、`IN_PRES`（key `183`，dim `75`，**压升 ΔP** 压力换算 bar 存 `dp_bar`） | `CEFF` 因为 `dim=None`，若规则写死 `dim==某值` 会漏掉效率！ |
| 设备状态与消息 | `BLKSTAT` / `BLKMSG` | `BLKSTAT` 首值 0/1/2 直接映射 `status`（0 正常、1 错误、2 告警）；`BLKMSG` 提取引号内字符串拼成 `message`（告警原因来源） | 若 `BLKMSG` 为空字符串忽略，别覆盖成非 None 假文本 |
| 塔板逐板剖面 | `RAD_PRO2`（优先）或 `RAD_PR2S` | 每塔有十几条 `RAD_PRO2`，每条 `LSET` 展开后全部元素同为一个 key：取 `31` 板温（`temperature` 换算 ℃）、`32` 板压（`pressure` 换算 bar）、`63` 液流量、64 气流量（与 COM 一致**按原值 float 保存**，单位常 kmol/hr）、`62` 单级热负荷（`power` 换算 kW）。同 key 优先 `RAD_PRO2`，`RAD_PR2S` 补缺 | 1）按 `len` 对齐过滤时若 LSET 没展开 `&`，所有剖面数组都会被静默丢掉；2）同文件同时有 `RAD_PRO2` 与 `RAD_PR2S` 同名数组时优先前者并防重复追加；3）塔顶温/底温分别取第 1 项与最后 1 项，恰好补齐塔 `top_temp_c`/`bottom_temp_c` |
| 设备进出口连接 | `BLKIN` / `BLKOUT` | `BLKIN` → `direction="in"`，`BLKOUT` → `direction="out"`；值列表形如 `(2 0105 CW-0101 "uuid-..." * * )`——**第一个 `2` 是流股个数**，后面混有 UUID 和 `*`，只保留**存在于已解析流股名集合中的字符串**并去重 | 若不过滤非流股 token，会把端口号或 UUID 当成连接流股名产生幽灵边 |

### 6.5 换热器冷热侧 `side` 必须单独读 `HTX_STRM`，否则冷热侧数据静默混在一起
- `BLKIN`/`BLKOUT` **只有流股名，没有冷热侧标签**，解析出的连接 `side` 全是 `None`。凡是要按冷侧/热侧分组展示流股、或按冷侧流股做后续核对的软件，在 `side` 全空时都会失效（表现为「缺分侧信息无法处理」或把冷热两侧混成一组）。更隐蔽的是：**这种快照自身内部是一致的（自洽校验能过），但与在线 COM 读出的分侧数据口径不一致**，离线结果悄悄缺了一块功能。
- 正确来源：读同一设备的 **`HTX_STRM`** 子记录，键与方向侧对应（已逐台与 COM 的 `COLDIN/HOTIN` 节点核对一致）：
  - 键 `162` = `HOTIN` → `direction="in", side="hot"`；键 `163` = `HOTOUT` → `direction="out", side="hot"`；
  - 键 `167` = `COLDIN` → `direction="in", side="cold"`；键 `168` = `COLDOUT` → `direction="out", side="cold"`。
- **顺序坑**：在文件里 `HTX_STRM` 通常排在 `BLKIN`/`BLKOUT` **后面**。如果在读到 `BLKIN` 时就当场生成连接行，此时 `HTX_STRM` 还没读到，会漏标 `side`。**先全部收集完再统一按 `(block, direction, stream)` 回填 `side`**（实测回填后换热器分侧连接与 COM 逐条一致，全部模块焓平衡状态与在线 COM 完全一致）。

### 6.6 离线运行状态码提取：`@标签` 会撞名，必须按属性键并防空值覆盖
`RUN-STATUS` 的 `DSET` 记录也有好几个陷阱：
- **`RPTSTAT` 诱饵**：`DSET RUN-STATUS RPTSTAT ...` 和 `RSTAT` 的 `@LSET` 里可能出现同名标签，只按字符串 `'RSTAT'` 标签匹配会把别的计数（如 `1`）写进 `RSTAT`。**按官方属性键匹配**：`UOSSTAT=125`、`CVSTAT=126`、`SENSSTAT=127`、`CSSTAT=128`、`RSTAT=130`、`PPSTAT=272`、`ITSTAT=115`。
- **星号 `*` 状态组覆盖完整状态组**：`DSET RUN-STATUS STATUS` 也是 `(125..130)` 这 6 个键，但值里含大量 `*` 占位符（如 `(10 * * * * *)`）。如果边读边无条件覆盖，就会把前面读到的完整状态码冲掉。规则：**只当这一组 6 个值全部能解析成非空数字时才整组采纳**（实测完整非空组在 `OLDSTAT` 记录里，如 `(0 0 2 2 0 0)`），残缺星号组直接忽略。
- **`IT` 记录**：`ITSTAT`（键 `115`）前面排了两个带空格和逗号的引号字符串（日期时间与输入文件名），用带引号保护的分词正则按 key 索引取第 3 项才不会错位；`PPSTAT`（键 `272`）常在独立的 `PPSTAT` 子记录里单独取值。
- **`PER_ERROR`（键 `747`）不必硬抠**：它在文件里同时被用作错误文本行的属性键，值可能是整段文本；而且 `PER_ERROR` 和 `RSTAT` 在收敛判定函数里本来就**只记录、不参与 `judge` 判定**。只取上述 7 个判据状态码 + 设备 `BLKSTAT`/`BLKMSG` 即可得到与 COM 完全一致的 `severity`/`converged` 和告警原因列表。离线没读到 `RUN-STATUS` 状态码时宁可降级 `warning` 或检查 `value_coverage`，绝不给“空 codes 默认全绿”。

### 6.7 离线快照入库与字段口径的三条工程教训
1. **“读取函数跑通了”不等于“入库能成功”——必须端到端测到持久化层**：
   - 典型实例：上游读取器把公用工程数据组织成 `{公用工程名: 记录}` 的**字典（dict）**，而快照规范化层却误把 `utilities` 字段列进“必须是数组（list）”的类型校验白名单——结果在线读取花二十多秒把数据全部读出来了，却在最后一步写库时报「`utilities` 必须是数组」前功尽弃。
   - 教训：所有来源适配器（在线 COM、离线 `.bkp`、CSV 模板）输出的**快照字段容器类型必须与下游存储 schema 完全一致**（如 `streams`/`blocks`/`connections`/`columns` 统一为 list，`utilities`/`convergence` 统一为 dict）。验收测试不要停在 `read()` 断言，要走 **读取 → 规范化 → 事务写入临时库 → 独立从库里重读快照并按判级规则重算比对** 的全链路。
2. **`HEAT`/`WORK` 能流股在离线快照里别当残缺物料流股处理**：
   - 能流股没有 `RES_STR` 物料摘要，不要为它记「流股摘要缺失」这类数据异常缺口；
   - 它的能量值在 `STR_MAIN` 的 **`QCALC`（key 1，dim 13）** 里，按功率单位换算成 kW 写入能量流字段；`TBEGIN`/`TEND` 是边界温度，**不要当成能流股的 `temperature_c`**；
   - 下游按流股统计物料流量或读取流股物性字段时一律按 `stream_type != "MATERIAL"` 排除能流股。
3. **多级压缩机功率字段别拿单级当总值**：多级压缩机 `MCompr` 的各级轴功率分散在性能表子记录（`MCMP_PRF`）里，若你的解析器只抓第一条 `BRAKE_POWER` 会把「第一级功率」当成整台压缩机功率。总功率应取 `MCMP_RES` 中的净功率字段 `WNET`（已验证等于各级功率之和），并在字段说明里标注功率来源（`power_source`）。

---

## 7. 外部脚本间传递 Aspen 数据的通用防错习惯

当你把 Aspen 读出的数据导出成 JSON 或表格，再交给另一个 Python 脚本做汇总、展示或归档时，常见错误包括：
- **缓存物性与流股状态点温度/压力脱钩**：`PBUB`、比热、密度这类按状态点求值的物性会随流股温度压力变化。导出或缓存物性时最好把对应流股的温度/压力（或求值点温度/压力）一并存进快照；如果重新读取前模型被改动或温度已变，旧缓存物性应重新计算或作废，不要拿旧温度下的 `PBUB` 去填新温度下的字段。
- **列表与字典结构混用**：`streams`（流股列表）、`blocks`（设备列表）、`connections`（连接列表）用列表存储，公用工程或组分表若用字典按名称键控存储，后处理遍历时统一先规范化成 list of dict（如字典形式 `list(d.values())`），避免 `for item in utilities` 只遍历出了键名字符串然后报 `'str' object has no attribute 'get'`。
- **单位随快照丢失**：导出 JSON 时只导出了换算后的浮点数字，没注明是 kW 还是 cal/sec、是 bar 还是 MPa。建议快照里关键物理量直接统一成明确的国际/公制工程单位（温度 ℃、压力 bar（绝压）、质量流量 kg/h、体积流量 m³/h、功率/热负荷 kW、面积 m²、比热 J/(kg·K)、导热 W/(m·K)、粘度明确标单位 Pa·s 或 cP），并在字段名里直接带单位后缀（如 `mass_flow_kgh`、`pressure_bar`），杜绝下游脚本二次换算出错。
- **`.bkp` 的 `RUN-STATUS VERS` 藏着本机用户名和电脑主机名**：解析 `.bkp` 结果段时，`DSET RUN-STATUS VERS` 向量末尾几项是 Windows 登录用户名和机器名。若要把解析结果入库、发给别人或做成公开示例，**`USER`/`run_user` 强制替换为 `"user"`、不要写入主机名（如 `NODENAME`）字段**；同时清理 `model_path` 和来源元数据 `source_json.origin` 里的完整个人目录（只留文件名，两个字段都要清，实测只清 `model_path` 会漏掉 `source_json.origin`）、按需清空模型文件内容哈希。做样本或测试夹具只用虚构数值或本人明确授权公开的模型；**别人的模型只做口头经验总结，不落盘、不入库**。
- **用 MCP / stdio 把 Aspen 只读能力暴露给 AI Agent 时的接口与测试坑**：
  - 所有日志必须写到 `stderr`（`logging.basicConfig(stream=sys.stderr)`），`stdout` 只能输出协议帧；在 Windows windowed 打包 exe 中 `sys.stdin`/`sys.stdout` 可能为 `None` 或无 `.buffer`，入口要用 `io.FileIO(0/1, closefd=False)` 重建标准流。
  - **测试 stdio 子进程别一次写完所有请求就立刻关闭 stdin**：实测一次性写入 `initialize` + `tools/list` 后立即关管道，服务端处理完 `initialize` 读到 EOF 直接退出，会概率性丢掉 `tools/list` 响应。按真实宿主顺序交互：`initialize` → 读到响应 → 发 `notifications/initialized` 和 `tools/list` → 收到响应后再关闭 stdin。
  - 涉及写库、导出文件、提交离线导入或改配置的 MCP 工具要加用户确认（审批通过后立即执行一次）；预授权白名单里的通配符要单独挡死高危写配置动作，且 `preview` 后文件内容变化的提交（TOCTOU 换文件）要按哈希拒绝。

---

## 8. 相态残差、体积流量口径与按需补读缓存的契约坑（2026-12-27 实测补充）

> 本节只讨论**软件从 Aspen 读数与写缓存时的口径正确性**，不涉及设备选型公式本身。

### 8.1 泡点附近 `VFRAC` 的非零微小残差：相态标签与体积流量口径别混用
- **实测现象**：某离心泵进口流股实测温度 `70.0 ℃`、压力 `1.095 bar`、泡点压力 `PBUB = 1.09500001 bar`——液体正处于泡点饱和边缘。Aspen 返回的 `VFRAC`（摩尔气相分率）**不是干净的 `0`，而是 `0.0009818`（约 0.098%）**。这是泡点附近相平衡求解在容差内残留的微量气相（常见于上游换热器出口温度恰好设定为泡点温度的整数工况）。
- **坑一：用极小阈值一刀切 `VFRAC > 1e-4` 判「两相」后，下游字段没跟着对齐**：
  - 软件把该进口标为「两相」（阈值 `1e-4` = 万分之一）从而触发相态保护本身是合理的，但**下游逻辑若继续拿这条流股的总体积流量（含气相体积）去顶替液体流量，就会出 2 倍以上的量级错位**。
  - 实测同一时刻：进口流股的体积流量 `vol_flow_m3h` 是 **`645.79 m³/h`**（气液两相总体积流量），而泵块 `Output` 里的液体体积流量 `VFLOW` 只有 **`281.41 m³/h`**——**两者相差约 2.3 倍**！用 `mass_flow / vol_flow` 算出的混合密度只有 `402 kg/m³`，而液体真实密度约 `923 kg/m³`（气体分子占体积大，很小的摩尔/质量分率就能撑起很大的体积占比）。
  - **给软件的正确做法**：
    - 流股体积流量（`vol_flow_m3h` / `RES_VOLFLOW`）和泵块体积流量（`VFLOW`）在字段层分开命名、分开存储，下游引用时显式指定来源，不要写「优先取流股体积流量，没有再取泵块」的隐式回退；
    - 在软件内做**交叉一致性检查**：当同一泵的流股体积流量与 `VFLOW` 偏差超过约 `1%` 时产生告警（两相体积放大、单位或基准不一致的典型信号），并把 `vap_frac` 原始数值一并透出给用户（提示「进口汽化率 0.098% > 阈值 0.01%，处于泡点附近」，而不是只写一句「两相不计算」让用户无从排查）；
    - 若业务上需要按液相口径处理，应在 Aspen 模型层让用户确认进口过冷度（重跑后 `VFRAC` 归 `0`）或由用户确认数据源，不要软件侧偷偷忽略非零 `VFRAC`。

### 8.2 按需补读流股物性的四道接口契约（防错挂模型、防全 NULL 脏缓存）
与「随全量读取一次性抓所有物性」不同，很多软件为控制 COM 调用耗时采用**按需补读**（用户打开某台设备面板时才去当前 Aspen 会话读该设备侧流股的 `cp/λ/μ` 并写缓存）。实测这套模式有四个必须守住的契约：

1. **双门禁再读数：同模型路径 + 同 `RUNID`，缺一不可**：
   - 当前 Aspen 打开的模型路径必须与历史工况快照记录的 `model_path` 一致，且 `Run-Status` 里的 `RUNID` 必须与快照记录的 `run_id` 一致（重跑过的模型或改存成 `.bkp` 后的新进程，`RUNID` 会变）。少校验一项就可能把另一版模型的物性记到旧快照上，且数值看起来「很正常」不会报错。
   - 附着 COM 前注意在**执行该调用的工作线程**里初始化 COM（`pythoncom.CoInitialize()`），否则 HTTP 服务新开的 worker 线程枚举 ROT 可能拿不到对象、误报「Aspen 没开」。
2. **区分「物性不可用」与「物性部分缺失」，不要把降级原因直接等同于「模型没配物性组」**：
   - 按需补读失败（Aspen 没开、打开的是别的模型或未另存的 `.apt` 模板、`RUNID` 不匹配）时，返回给前端的应是 `source="unavailable"` 加**具体原因说明**；只有确实连上了同一模型同一运行但节点值为 `None` 时，才归为「模型未输出该物性节点，需补物性组 `CPMX/KMX/MUMX`」。两者混用会让用户明明配好了物性组却被引导去重复配置。
   - 流股物性缓存按 `(case_id, stream)` 键控存储时，**只有从 Aspen 实测读到的值才写缓存**；派生反推值（如按热负荷反推的 `cp`）在返回层计算并标 `derived`，不要写进物性缓存表——否则下次读取会把派生值误当成实测值缓存命中。
3. **缓存命中判据别用含糊的「任意一项非空即有效」，写库前拒写全 `NULL` 空行**：
   - 实测踩坑：本地物性缓存表里曾出现 **121 条 `cp`、`λ`、`μ` 三列全为 `NULL` 且 `source` 为 `NULL` 的脏记录**（恰与流股总数相等，来自一次未做非空过滤的批量写入）。虽然后续读取把它们当成「未缓存」处理，但污染了表统计与导出，只能专门清理。
   - **契约**：写入物性缓存前判断 `cp / λ / μ` 至少一项非 `None` 才落库；若模型本就只输出其中一部分物性（例如有 `μ` 无 `KMX`），要在缓存行记录各字段的 `source` 与 `unit_gaps`（单位未识别标记），否则会出现「单位认不出导致换算成 `None`」和「模型根本没输出」分不清的问题。
   - 若命中逻辑采用「任一项非空即不再补读」，就要接受缺项不再自动补齐；若业务要求三项齐全才算完整，应改为**三项均非 `None` 才算完整命中**（或在补读成功后对仍缺失项记录「已确认模型未输出」的负缓存标记，避免每次打开面板都对同一组不存在的节点反复发起几百次 COM 查询）。
4. **快照来源模型未跑或重跑后，旧快照的泵/流股读数不会因当前 Aspen 有值而自动补齐**：
   - 实测同一用户模型在补配物性报告选项（加 `PBUB/MUMX`）并重跑前保存的旧快照里，泵的粘度与泡点压力字段全为 `NULL`；补配重跑后新读取的工况 6/6 全齐，但**旧快照里仍是 `NULL`**。界面若按 `case_id` 读取旧快照显示「模型未输出粘度」，提示文案应明确写成「该次已存读数未包含（读取时模型未输出该物性）」，而不是笼统让用户去改当前 Aspen 设置——当前 Aspen 设置其实已经改好了，用户需要的动作是**重读工况生成新快照或删除旧快照**。

