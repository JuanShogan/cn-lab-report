# cn-lab-report

一份用于写**中文实验/上机报告**（Word）的技能。不绑定特定 AI 工具——Antigravity、Claude Code、Codex、Cursor、DSH 能直接当 skill 用，纯对话模型可以粘提示词。

触发语：**按标准来做报告**

## 它管什么

写课程实验报告时反复踩过的六条要求：

1. **只填模板空白处** —— 不动原有格式、不重复加“三、”这类自动编号，个人信息留空
2. **正文去 AI 味** —— 不写“首先/其次/综上所述”“具有重要意义”，数字要落到具体
3. **公式必须是公式编辑器对象** —— Word 里双击能改，不是 `w·x+b=0` 这种纯文字
4. **代码块要排版** —— 等宽字体、底色边框、多语言语法着色，不糊一大段黑字
5. **运行结果用表格** —— 不直接粘贴终端输出，按主题拆成三线表
6. **只放核心代码** —— 保留主链路，删掉绘图/样板层，省略的调用留注释说明

## 目录结构

| 文件 | 用途 |
|---|---|
| `SKILL.md` | 技能主体：执行流程 + 六条硬性要求 + 踩坑清单 |
| `prompt.md` | 通用提示词，可直接粘进任何对话框（ChatGPT / Claude / Gemini / DeepSeek / Kimi…） |
| `AGENTS.md` | 仓库级 agent 入口速览 |
| `assets/docx_helpers.py` | 统一入口：OMML 公式、三线表、代码块、测宽、安全落盘与 `inspect`/`check` CLI |
| `assets/latex_omml.py` | 零依赖 LaTeX → OMML 转换器与底层 OMML 原语 |
| `assets/code_highlight.py` | 多语言词法着色器（Python 3.12+ / C / C++ / Java / JS / TS / SQL / MATLAB / Bash） |
| `assets/docx_check.py` | 模板结构探测（`inspect`）与六条规则自动体检（`check`） |
| `examples/demo_report.py` | 端到端示例：生成表格式模板 → 填入公式/代码/三线表 → 自动体检 |
| `tests/test_docx_helpers.py` | 单元测试与端到端回归测试 |

## 安装

### Antigravity

放到全局技能目录或项目 `.agents/skills/` 下，会自动被发现：

```
~/.gemini/config/skills/cn-lab-report/
```

或项目内：

```
<你的项目>/.agents/skills/cn-lab-report/
```

### Claude Code

```
~/.claude/skills/cn-lab-report/
```

放 `SKILL.md` 和 `assets/`。

### Codex

```
~/.codex/skills/cn-lab-report/
```

### DSH

```
~/.dsh/skills/cn-lab-report/
```

Windows 下是 `C:\Users\<你>\.dsh\skills\cn-lab-report\`。

### Cursor / 其他能读仓库的 agent

克隆本仓库，把 `AGENTS.md` 或 `SKILL.md` 加进项目规则；也可以在对话里直接说“按 SKILL.md 的六条要求写”。

### 只能对话、不能读写文件

打开 `prompt.md`，把分隔线以下的整段粘进对话框或系统提示词，然后附上报告模板（有代码就一起给）。

## 依赖

`assets/` 工具集只需要：

- Python 3.10+
- `python-docx` 1.2+
- `lxml`（python-docx 自带依赖）

不需要 pandoc、不需要 Office、不需要 `MML2OMML.XSL`。

## 快速上手

探查学院模板的真实宽度、自动编号与空白占位段：

```bash
python assets/docx_helpers.py inspect 模板.docx
```

报告生成后跑一次自动体检（检查 XML 完整性、单元格尾段、公式行距、AI 味词、终端输出残留、代码超宽等）：

```bash
python assets/docx_helpers.py check 报告.docx
```

跑端到端示例脚本和测试：

```bash
python examples/demo_report.py
pytest -v
```

## 为什么它不是一句话就能做

这几件事用 `python-docx` 都不好办，坑在于：

- python-docx 不支持公式，机器上又常既没 pandoc 也没 `MML2OMML.XSL`——`latex_to_omml()` 和 OMML 原语纯 Python 直接拼出 Word 原生公式
- 公式段用 `exact` 行距会把分式裁掉，必须 `auto`；Cambria Math 必须用 `m:sty` 才认正体与加粗
- 表格式模板里在 `<w:tc>` 末尾插三线表后删掉占位段，会导致单元格不以 `<w:p>` 结尾、Word 直接报文件损坏——`insert_after()` 会自动兜底
- Python 3.12+ 的 f-string token 拆成了 `FSTRING_START/MIDDLE/END`，老版 `tokenize.STRING` 会让 f-string 全丢色
- 代码块要连续段落用同一套 `pBdr` 才能并成一个整框，且不同模板版心和单元格宽度不同，不能写死 84 字符
- 表格与表题、图片与图注不用 `keepNext` 就会被分页拆开；中文 Word 的 Normal 样式 `styleId` 常是 `"a"` 不是 `"Normal"`

`assets/docx_helpers.py` 把这些都封装并测通了。

## 用法示例

### 能读写文件、能跑代码的环境（DSH / Claude Code / Cursor / Codex…）

```
（附上实验报告模板，有现成代码就一起给）
按标准来做报告。
```

助手会自己读模板、自己跑实验、把真实数据填进去，**不用你提前准备运行结果**。没有代码时它会先写一份再跑。

### 只能对话、不能执行代码的环境

```
（粘贴 prompt.md 内容）
（附上模板，有代码就一起给）
```

这种环境下模型跑不了程序，需要你给运行结果；但不用一次给全，它会先问清楚缺哪些数据。

## 许可

MIT
