---
name: cn-lab-report
description: |
  用户说“按标准来做报告”时，就是要求按本技能执行。按学校模板写中文实验/上机报告（Word）：
  只填模板空白处不动原格式、正文去掉 AI 味、公式必须是公式编辑器对象、代码块要排版好看、
  运行结果用表格而不是贴终端输出、只放核心代码。适用于 .doc/.docx 实验报告、课程设计、
  上机作业等需要提交的中文文档。
license: MIT
metadata:
  version: "2.0.0"
---

# 中文实验报告：六条硬性要求

> **触发语**：用户说“按标准来做报告”，指的就是这份技能。

> **适用范围**：不绑定特定工具，Antigravity、Claude Code、Codex、Cursor、DSH 等支持 `SKILL.md` 的 agent 都能直接用。
> 只能对话、不能读写文件的模型，请看同目录的 `prompt.md`（可直接粘进对话框）。

写课程实验报告时反复踩过的六条硬性要求。接手这类任务时按下面流程执行，做完跑自动体检并逐条对照自检。

## 标准执行流程

1. **先探模板**：先跑 `python assets/docx_helpers.py inspect 模板.docx`，看清版心/单元格真实宽度、默认样式、自动编号（`w:numPr`）和空白占位段落，别凭感觉猜。
2. **自己跑出真实数据**：缺代码就先写一份，写好就跑，用真实输出填表和填图；只有确实跑不了（缺依赖、无执行环境）才回头问用户要运行结果。绝不编造指标或输出。
3. **按六条要求填模板**：用 `assets/docx_helpers.py` 填入正文、OMML 公式、三线表、核心代码和图注，用 `safe_save()` 落盘。
4. **自动体检 + 渲染复查**：跑 `python assets/docx_helpers.py check 报告.docx` 查 XML 完整性与六条红线，有 Word/WPS 时再导出看一遍版面。

## 1. 只填模板空白处，不动模板

报告通常是学院给的表格式模板（标题、表头、教师评语、一二级标题都排好了），要写的是空着的那几节。

- 旧版 `.doc` 先转成 `.docx` 再动手：Word/WPS 里“另存为”，或命令行 `soffice --headless --convert-to docx 报告.doc`。python-docx 读不了旧版 `.doc`。
- 标题是**自动编号**（`w:numPr`），正文里只写“设计思想：”，不要在文字里加“三、”——会变成“三、三、”。
- 原有段落的字体、字号、行距、表格结构一律不动；只往空白段落里填内容。
- 姓名、学号、课程名称这类个人信息**留空**给用户自己填，不要猜。
- 改文字要改 run 级别的文本，直接调 `replace_paragraph_text(p, text)`，不要整段赋值 `p.text = ...`——那会把整段的字体格式清掉。
- 模板里的空段落是占位用的，填完用 `insert_after()` 替换删掉，不要留空行。
- 不同模板版心和单元格宽度不同，先用 `measure_width(doc, anchor)` 测出真实宽度（twips），再传给 `eq_para()` 和 `max_code_units()`，不要盲目写死 8304 / 84。

## 2. 正文去掉 AI 味

完整清单见 `humanizer` 这类去味技能；没有的话按下面几条自查：

- 连接词八股：“首先/其次/最后”“综上所述”“值得注意的是”“不难看出”“由此可见”。直接按因果或时间推进。
- 空洞大词：“具有重要意义”“效果良好”“显著提升”。换成具体数字：错 4 个、准确率 91.11%、平均周转时间从 18.4ms 降到 11.2ms、查询耗时由 420ms 降至 19ms。
- 排比三连、破折号插入语、加粗小标题列表。报告是连续段落，不是 PPT 提纲。
- 假升华结尾：“通过本次实验，我深刻认识到……”→ 写真实收获，或直接写局限。
- **允许写不确定**：“我估计是三阶多项式把边界弯得过头了，这一点没有再验证”。人写报告会有这种句子。
- 结论里写真实短板（样本少、只做了一次划分、未测高并发锁竞争、参数没搜全），比硬凑优点可信。

## 3. 公式必须是公式编辑器对象

Word 里双击能改的那种，不是 `w·x+b=0` 这样的纯文字。

- 公式是 OMML（Office Math Markup Language），直接嵌在段落 XML 里。`assets/docx_helpers.py` 提供两套写法：
  - **速写**：`latex_to_omml(r"\frac{1}{n}\sum_{i=1}^n (y_i - \hat{y}_i)^2")`（零外部依赖，覆盖分式、根式、求和/连乘/积分、重音、矩阵、分段函数与希腊字母）；
  - **精拼**：遇到特殊排版用底层原语 `mr/frac/sup/sub/subsup/sqrt/hat/bar/vec/nsum/nprod/nint/delim/limlow/matrix/cases/omath`。
- 别指望外部转换工具：机器上通常既没有 pandoc，也没有 Office 的 `MML2OMML.XSL`，纯 Python 生成最稳。
- 元素顺序不能错：`m:r` 内是 `m:rPr → w:rPr → m:t`；字号写在 `w:rPr` 的 `w:sz`（半磅，24 = 12pt）。
- 正体函数名（min/exp/sign）加 `upright=True`（`m:sty val="p"`），向量/矩阵加粗用 `bold=True`（`m:sty val="b"`/`"bi"`），否则 Cambria Math 不会正体或加粗。
- **公式段行距必须 `auto`**；`exact` 会把分式和求和的上下半截裁掉。
- 编号用制表位（居中 + 右对齐）：“（4）”要对到右边界，不要用空格凑。
- 行内公式别用分式结构（会撑高整行），写 `2/‖w‖`、`½‖w‖²` 这种斜杠形式。
- 正文讨论时用“式（3）”回指，编号和顺序要对得上。

**验证的坑**：如果只有 LibreOffice，它会把每条 OMML 渲染成带细框的对象、还会裁掉分式下半截。这是 LO 的导入问题，Word 里没有。不要据此改 XML，也不要拿 LO 导出的 PDF 当最终交付给用户看。

## 4. 代码块要排版好看

大段黑字平铺是“丑”的根源。做法：

- 等宽字体（Consolas / Courier New）8pt，行距 10.5pt。
- 段落级边框 + 底纹：浅色底（`F7F9FB`）+ 细边框（`C9D6E2`）。连续段落用同一套边框，Word 会自动并成一个整框，跨页也能续上。
- **不要用表格包代码**，跨页会很难看。
- 语法着色：`code_block(src, lang=...)` 按词法分词再上色，支持 `python`（含 3.12+ f-string）、`c`/`cpp`、`java`、`js`/`ts`、`sql`、`matlab`、`bash`、`text`；字符串里的 `#` / `//` / `/*` 不会被误染成注释。
- 自动把 `\r\n` 统一成 `\n`、Tab 展开为 4 空格，按东亚宽度准确测宽。
- 宽度自查：默认 14.36cm 版心里 8pt 等宽约放 **84 个半角当量**（汉字算 2），表格模板里按 `max_code_units(measure_width(doc, anchor))` 实测；超宽会一次性列出全部超宽行。
- 同一批代码块的边框/底纹参数必须完全一致，否则并框失效，会变成每行一个框。

## 5. 运行结果用表格，不要直接粘贴

终端打印那几十行原样贴进 Word 是最劝退的。

- 按主题拆表：数据概况、划分与参数、分类结果、混淆矩阵、对比实验、测试用例、耗时对比、误差分析……每张表只管一件事，5~8 行以内。
- 表头加粗、数字居中（或右对齐）、首列左对齐；小数位数统一（4 位就都 4 位）；单位写进表头或表题。
- 无竖线的三线表最稳妥（顶线、表头线、底线），`three_line_table()` 已经按这个做好，支持直接传数字、`aligns` 逐列对齐，超过 12 行自动允许跨页并重复表头。
- **表题在表格上方**，图注在图片下方——中文规范，别搞反。
- 表题要跟表格绑定（`keep_next=True`），插图要跟图注绑定（`image_para` 默认 `keep_next=True`），表格行设 `cantSplit`，避免标题和内容被分页拆开。
- 配图清晰度建议 200~300 dpi，插图宽度不超过实测版心/单元格宽。
- 表格里的数字必须来自真实运行，不要手写估算。

## 6. 只放核心代码

整份程序 200 行贴上去没人看，只留主链路。

- 保留：文件头、import/头文件、常量、核心数据结构与算法、预处理/训练/评估或调度主流程、`main()` 入口。
- 删掉：绘图函数、纯工具函数、CLI 样板、重复的打印与样板代码。
- `main()` 里被删掉的调用**留成注释**并加一句说明（“下面四个函数只负责画图，篇幅较长，这里略去，成品见图 2 至图 5”），否则代码看着像跑不起来。
- 引导句写“**核心代码**见下”，不要写“完整代码见下”；并说明哪部分省略了、省在哪。
- 交付时把实际行数告诉用户（“205 行压到 105 行”）。

## 交付前自检

- [ ] 跑 `python assets/docx_helpers.py check 报告.docx`，确认 0 Error，并逐条核查 Warning
- [ ] 渲染整篇看一遍：公式是对象不是文字、代码没有折行、表格和图没有被分页拆开
- [ ] 六条逐条对照，特别是第 5 条——有没有哪段终端输出还留着
- [ ] 文档能正常打开（zip 无重复部件、XML 全可解析、表格式模板单元格末尾有 `<w:p>`）
- [ ] 文件被 WPS/Word 占用时用 `safe_save()` 先探测再覆盖或另存，别直接报错

## 现成的轮子

`assets/docx_helpers.py`（纯 Python，只依赖 `python-docx` + `lxml`）：

| 函数 / 命令 | 用途 |
|---|---|
| `python assets/docx_helpers.py inspect 模板.docx` | 一键查看版心、单元格宽、自动编号与空白占位段 |
| `python assets/docx_helpers.py check 报告.docx` | 自动检查 XML 完整性与六条硬性要求 |
| `latex_to_omml(expr)` | 常用 LaTeX 公式直转原生 OMML |
| `mr/frac/sup/sub/subsup/sqrt/hat/bar/vec/nsum/nprod/nint/delim/limlow/matrix/cases/omath` | 底层原语精拼 OMML 公式 |
| `eq_para(parts, number, text_w)` | 带居中/右对齐编号的独立公式段 |
| `body_with_math(parts)` | 正文夹行内公式 |
| `code_block(src, max_units, lang)` | 多语言语法着色代码块，一次性报告全部超宽行 |
| `three_line_table(doc, data, widths, aligns)` | 三线表（兼容数值、多列对齐、长表自动续表头） |
| `caption/spacer/image_para/insert_after` | 表题/图注、间隔、插图、带单元格尾段保护的定位插入 |
| `measure_width/max_code_units/replace_paragraph_text/safe_save` | 动态测宽、run 级保格式改字、防占用安全落盘 |

## 实现时容易踩的坑

- **表格式模板 `<w:tc>` 末尾不能是 `<w:tbl>`**：单元格里插完三线表后若删掉了原占位段，单元格以嵌套表格结尾，Word 打开会直接报“文件损坏”。`insert_after()` 已自动兜底补尾段。
- **中文 Word 的 Normal 样式 `styleId` 常是 `"a"` 不是 `"Normal"`**：段落不强写 `w:pStyle="Normal"` 时会自动继承模板默认正文样式，兼容性更好。
- **Python 3.12+ 的 f-string token 变化**：PEP 701 后 f-string 不再是单一 `tokenize.STRING`，高亮器必须同时识别 `FSTRING_START/MIDDLE/END`（`assets/code_highlight.py` 已处理）。
- **joblib 并行在中文用户名下会炸**：`GridSearchCV(n_jobs=-1)` 的临时目录路径含中文，报 `UnicodeEncodeError`。改 `n_jobs=1`。
- **表格单元格的 `tcPr` 子元素有顺序**：`tcBorders` 要排在 `shd`/`tcMar`/`vAlign` 前面（`three_line_table()` 已按 schema 顺序插入）。
- **`w:trPr` 必须是 `w:tr` 的第一个子元素**，`cantSplit` 要排在 `tblHeader` 前面。
- **代码里的空行**：段落只给 `w:rPr` 不给 `w:t`，否则空行会变成一行空格，逐行比对时就对不上了。
