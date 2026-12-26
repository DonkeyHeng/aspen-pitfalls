# 04｜python-docx 封面、页眉、OMML 公式与目录

> 适用：用 `python-docx` 生成竞赛/设计说明书，或把一份参考 Word 的封面套用到多份报告上。核心忠告：**`doc.save()` 成功绝不等于排版正确**，必须用 Word COM 导出 PDF 后渲染页面图片目检，并做坐标级检查。

## 1. 跨文档复制封面：不能只 `deepcopy` XML

封面里的 Logo 和横幅大图通常是 DrawingML（`w:drawing`），引用的是包内关系 ID（如 `r:embed="rId5"`）。直接把 XML 深拷贝进另一个 docx：

- `rId5` 在目标包里可能指向**另一张图片**（张冠李戴），或者根本不存在（Word 打开时报“文档损坏/无法显示图片”）。
- 有人会试图把源包的 `ImagePart` 对象直接 `relate_to` 到目标包。危险点：源图片部件名可能是 `/word/media/image1.png`，而目标包里已经有一张 `/word/media/image1.png`！保存时包内按 `partname` 写 zip 条目，**后写的会把目标原有的图覆盖掉**，结果封面图和正文插图全部串图。

### 正确做法：按图片字节重新走一遍图片工厂
`python-docx` 的 `DocumentPart.get_or_add_image(image_file)` 会按图片二进制内容做哈希命名（`/word/media/image<hash>.png`），**天然避免与目标已有图片重名**，相同图片还能自动复用：

```python
import io

# 遍历复制后的封面元素中所有 r:embed / r:link / r:id（示例以 embed 为主）
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
for old_rid in {el.get(f'{{{R_NS}}}embed') for el in new_elems if el.get(f'{{{R_NS}}}embed')}:
    rel = src_part.rels[old_rid]
    if rel.is_external:
        new_rid = dst_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
    else:
        new_rid, _image = dst_part.get_or_add_image(io.BytesIO(rel.target_part.blob))
    # 在封面所有用到 old_rid 的属性上替换为 new_rid
```

同时别忘了**绘图对象 ID 唯一性**：
- 每个 `wp:docPr` 的 `id` 属性在整个文档中应当唯一。跨文档复制时必须取目标文档现有 `max(docPr id)` 往后顺延编号，不能保留源文档的 `id="3"`、`id="4"`。
- 浮动锚点 `wp:anchor` 上的 `wp14:anchorId` 和 `wp14:editId` 最好重新生成随机 8 位十六进制数，避免多份文档拼接后锚点重复。

## 2. 封面标题集体偏右的根因：Normal 样式首行缩进物化

### 现象与诊断
把封面段落复制到目标报告后，肉眼看到“北京……”、“公司名”、“大标题”**全部向右歪、不在一条中心线上**，而大标题看起来比小字更偏。在 PDF 里量每行文本的 bbox 中心 `x_center = (x0+x1)/2`，发现大标题中心比页面中线右偏约 `36 pt`（约 1.27 cm）。

检查目标文档 XML 会发现两段关键事实：
1. 目标报告的正文 `Normal` 样式设置了首行缩进两字符：
   ```xml
   <w:ind w:firstLineChars="200" w:firstLine="480"/>
   ```
2. 复制过来的封面段落虽然设了 `<w:jc w:val="center"/>`，但没有显式写 `<w:ind>`。当 Word 打开并保存文档时，会把继承来的 `firstLineChars="200"` **按每一行自己的字号换算成固定缇值**写进段落 `pPr`：
   - 正文小字（12 pt）首行缩进约 `480` twips；
   - 36 pt 的大标题，2 字符 = `72 pt` = `1440` twips，被写成了 `<w:ind w:firstLine="1446"/>`！

居中排版时，首行缩进把左边界往里推了 `firstLine`，文本就在“左边界 + firstLine 到右边界”这个变窄的区间里居中——**中心线向右移动了 `firstLine / 2`**（1446/2 = 723 twips ≈ 0.5～1.27 cm 量级右偏）。

### 修复：显式清零全部缩进属性（含 `firstLineChars`）
只写 `paragraph_format.first_line_indent = Inches(0)` 有时只改了 `firstLine` 而留了 `firstLineChars` 或继承属性，直接在 XML 层写全：

```xml
<w:ind w:left="0" w:right="0" w:leftChars="0" w:rightChars="0"
       w:firstLine="0" w:firstLineChars="0"/>
```

注意 WordprocessingML 的 `<w:pPr>` 子元素有 schema 顺序要求：`w:ind` 应在 `w:spacing` 之后、`w:jc` 之前插入（直接乱 `append` 到 `pPr` 末尾可能被 Word 忽略或报修复）。

另外把封面居中段**行尾多余的空格**（例如模板里 `项目名␣` 末尾带的空格）删掉——居中对齐计算行宽时末尾空格也会参与，让文字看起来偏左一点。改完后导出 PDF 量每行 `(x0+x1)/2`，确认与页面中心 `page_width/2` 的偏差回到字体正常字面留白范围（通常几 pt 内）再收工。

### 右对齐的队员/署名行也会被影响吗？
右对齐段落遇到 `firstLine` 首行缩进时，特定换行/多行段落同样会改变首行起始位置，统一清零 `w:ind` 最干净。如果只想让文字位置精确，给封面段落加上 `jc`（`center` 或 `right`）配合零缩进即可。

## 3. 封面后多出空白页：三种成因与“看页眉页脚定位法”

### 快速定位空白页属于哪一节
当封面后多出一页空白页（PDF 提取文本为空 `len==0` 且 `imgs==0`）时，先看这一页**有没有页眉横线和页脚页码**：
- 空白页**没有任何页眉页脚**，而封面本身是无页眉的独立封面节（section 0）→ **空白页属于封面节**，说明封面节的内容（或分节符段落本身）溢出了第 1 页，分节符落到了第 2 页顶部，于是分节符后面的目录节从第 3 页开始！
- 空白页**有正文/目录节的页眉页脚**（或只有页脚页码如 `·2`）→ 是目录/正文节内部多了一个显式分页符空段。

### 成因 A：封面末尾 `<w:sectPr>` 分节符段落自己溢到了第 2 页
封面最后两行队员信息正好压在页面底部可用边界附近，后面再跟：
1. 一个被清空文字但仍保留 1.5 倍行距的空段落（约 0.64 cm 高）；
2. 一个默认带正文行距（比如 360 twips）的 `<w:sectPr>` 分节符段落；
两项加起来超过剩余页面高度，就把分节符挤到了第 2 页。

**修复**：
- 直接删掉封面多余的尾部空段（不要只把文字设成 `''` 留着占位）；
- 把携带 `<w:sectPr>` 的分节符段落做成**1 磅高的紧凑段落**（新建干净段落，只保留 `sectPr`）：
  ```xml
  <w:pPr>
    <w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>
    <w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>
    <w:sectPr>...</w:sectPr>  <!-- 原有 sectPr 深拷贝放在最后 -->
  </w:pPr>
  ```
  注意 `pPr` 子元素顺序：`w:spacing` 在前，`w:rPr` 居中，`w:sectPr` 在后（在 `CT_PPr` 序列里 `rPr` 排在 `sectPr` 前面！顺序错了 Word 可能报无法读取内容）。

### 成因 B：封面末尾放“空段落 + `<w:br w:type="page"/>`”硬分页
如果这个空段落连同里面的分页符本身排到了第 2 页（因为第 1 页满了），那么分页符会在第 2 页执行“跳到下一页”，把正文推到第 3 页——结果第 2 页只剩一个页脚页码 `·2`，完全空白！

**黄金法则：优先用段落属性 `<w:pageBreakBefore/>`（段前分页），不要靠独立空段插分页符。** Word 对段前分页的处理是：如果该段已经位于一页的最顶端，就不再额外插分页。设置位置在 `pPr` 前部（紧跟 `pStyle`/`keepNext`/`keepLines` 之后）。

### 成因 C：浮动大图 `wrapTight` 不撑开正文，长标题折行把底部署名挤下去
原模板封面横幅常设为浮动图片（`wp:anchor` + `behindDoc="1"` + `wrapTight`），锚定在标题段落上按固定偏移往下贴图：
- 标题行数如果由 1 行变成 2 行，下面的署名行会被挤下移一整行高度；
- 署名两行就可能掉出页面。

**预防**：长标题按字数自动缩字号保证单行放下，例如中文标题：
- ≤ 8 字：36 pt（`w:sz="72"`）；
- 9～11 字：32 pt（`w:sz="64"`）；
- ≥ 12 字：28 pt（`w:sz="56"`），同时更新 `w:sz` 与 `w:szCs`。

## 4. 页眉左右分置失效：`clear_all()` 清不掉样式继承的制表位

目标版式要求：页眉左侧项目名、右侧说明书名，中间用 Tab 隔开。

踩坑现象：代码里写了：
```python
pf.tab_stops.clear_all()
pf.tab_stops.add_tab_stop(Cm(16), WD_TAB_ALIGNMENT.RIGHT)
p.add_run(left_text + '\t' + right_text)
```
导出的 PDF 里右侧说明书名却挤在左半边（大概 7～8 cm 处）！

**原因**：`python-docx` 默认模板（或你自定义的模板）`Header` 样式自带了 `<w:tabs>`：在 `7.62 cm`（或页面中线附近）有**居中制表位**、更远处有右制表位。`paragraph_format.tab_stops.clear_all()` 只清理**段落自身 `pPr`** 下的 `<w:tabs>`，不会清除从 `Header` 样式继承来的 `<w:tabs>`。于是第一个 `\t` 优先命中了 7.62 cm 的居中制表位！

**修复**：连样式的 `<w:tabs>` 节点一起删掉（或在页面节级别确认页眉宽度后设置）：

```python
p = section.header.paragraphs[0]
# 找到该段使用的 Header 样式元素，删除其 pPr/tabs
pPr_style = p.style.element.find(qn('w:pPr'))
if pPr_style is not None:
    tabs = pPr_style.find(qn('w:tabs'))
    if tabs is not None:
        pPr_style.remove(tabs)
# 再设置段落右对齐制表位 = 正文版心宽度（A4 21cm - 左右各 2.5cm = 16cm）
p.paragraph_format.tab_stops.add_tab_stop(Cm(16), WD_TAB_ALIGNMENT.RIGHT)
```

## 5. OMML 公式：纯字符串拼接最容易翻车的四条规则

如果你不用公式编辑器逐个点，而是用文本模板生成 OMML（Office Math Markup Language，XML 命名空间 `m`），常见翻车如下：

### 规则 1：`\mathrm{...}` 内只放纯文本/Unicode，不解析 LaTeX 宏和下标
`\mathrm{}` 的分组转换逻辑通常只是把括号内的内容当作正体字符文本处理：
- 写 `\mathrm{m}^{3}` 或 `\mathrm{m_2}` 时，花括号/下划线可能漏成字面字符，或转换器根本不解析；
- 写 `\mathrm{W/(m^2\cdot K)}` 时，`\cdot` 不会被解析成乘号 `·`（因为 `\mathrm` 块内不做宏展开）。

**正确写法**：
- 单位直接写成 Unicode 形式放进 `\mathrm{}`：`\mathrm{m³}`、`\mathrm{m/s}`、`\mathrm{W/(m²·K)}`（`²`、`³`、`·` 都是普通 Unicode 字符）；
- 化学式把下标放到 `\mathrm{}` **外面**：
  ```
  \mathrm{C}_{6}\mathrm{H}_{10}+\mathrm{CH}_{3}\mathrm{COOH}\rightarrow \mathrm{C}_{8}\mathrm{H}_{14}\mathrm{O}_{2}
  ```

### 规则 2：复合底数的指数必须用花括号包住底数
如果你的转换器把 `{...}^{...}` 映射为 `<m:sSup>`（上标结构），而输入写的是：
```
{\left(\frac{\sigma}{0.020}\right)}^{0.2}   ✅ 底数整体被花括号包住
\left(\frac{\sigma}{0.020}\right)^{0.2}    ⚠️ 取决于转换器支持度，容易漏字符
)...^{0.2}                                ❌ 曾实测直接漏出字面 "^" 在 m:t 里
```
养成习惯：**凡是多字符/括号结构作为底数，一律写 `{(...)}^{...}` 显式花括号分组**。

### 规则 3：交付前跑“OMML 残留字符离线检查”
不要靠肉眼逐个公式找有没有漏掉的 LaTeX 符号。解压 docx，解析 `word/document.xml`，找所有 `<m:t>` 节点文本：
- 不得包含反斜杠 `\`（说明宏没转换成功）；
- 不得包含 `^` 或 `_`（说明上下标语法没被转成结构，漏成了字面量）。

仓库自带 `scripts/check_docx_quality.py` 已封装此检查（同时检查 zip 内所有 XML 良构和可选禁用词）。

### 规则 4：禁用词过滤别用粗暴子串匹配英文短词
曾给报告设自动质检“不得出现 `AI` 字样（指人工智能）”，结果子串匹配 `'AI' in text` 把工程缩写 **`MAIN`（主参数/主塔）、`FAIL`（失败状态码）、`DETAIL`** 全判为违规！同样 `'代码'` 会把正常描述“模块状态代码 2”误拦（可改写为“状态标识 2”）。

**正确做法**：
- 中文词按子串匹配没问题（注意语义歧义，如“代码”在纯工程报告里改成“状态标识/参数标识”即可）；
- 英文缩写一律用**前后非字母数字边界正则**，且区分大小写：
  ```python
  pattern = re.compile(r'(?<![A-Za-z0-9_])' + re.escape(word) + r'(?![A-Za-z0-9_])')
  ```
  这样 `AI` 不会匹配 `MAIN`，但会匹配单独的 `AI`。
- 另外做禁用词检查时，要**先按段落拼接所有 `w:t`** 再匹配：一个词可能被 Word 拆成多个 run（如 `代` 和 `码` 分在两个 `<w:r>` 里），逐 run 匹配会漏检。

## 6. 目录、页码与表格版式建议

- **分节与页码**：封面节（无页眉页脚或自定义封面页脚）→ 目录节（无页脚页码）→ 正文节（页脚居中从 1 开始编号：在正文节 `<w:sectPr>` 内加 `<w:pgNumType w:start="1"/>`，并设置 `footer.is_linked_to_previous = False`）。
- **目录更新两轮**：当目录从 1 页膨胀到 2 页时，正文起始页虽然按“正文节页码从 1”不变，但目录内条目行位置会重排。先用 Word COM 调用 `doc.Repaginate()`，再遍历 `doc.TablesOfContents` 执行两次 `.Update()`，第二次更新后页码稳定。
- **三线表**：表题放在表上方（如 `表2-1 ...`），图题放在图下方（`图2-1 ...`）；只留顶线、表头下细线、底线（去竖线和内部网格线），表头浅灰底纹。列宽之和严格等于版心宽度（16 cm），防止 Word 自动挤压导致表头折行难看（长单位表头如“质量流量/(kg·h⁻¹)”允许两行居中，但数值列表头尽量一行）。
- **标题连续排版**：说明书正文的二三级标题不要设“段前分页”，让章节连续流动，避免每小节都留白半页凑页数。
