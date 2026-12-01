# cn-lab-report

一份用于写**中文实验/上机报告**（Word）的技能。不绑定特定 AI 工具——DSH、Claude Code、Cursor 能直接当 skill 用，纯对话模型可以粘提示词。

触发语：**按标准来做报告**

## 它管什么

写课程实验报告时反复踩过的六条要求：

1. **只填模板空白处** —— 不动原有格式、不重复加“三、”这类自动编号，个人信息留空
2. **正文去 AI 味** —— 不写“首先/其次/综上所述”“具有重要意义”，数字要落到具体
3. **公式必须是公式编辑器对象** —— Word 里双击能改，不是 `w·x+b=0` 这种纯文字
4. **代码块要排版** —— 等宽字体、底色边框、语法着色，不糊一大段黑字
5. **运行结果用表格** —— 不直接粘贴终端输出，按主题拆成三线表
6. **只放核心代码** —— 保留主链路，删掉绘图层，省略的调用留注释说明

## 文件

| 文件 | 用途 |
|---|---|
| `SKILL.md` | 技能主体，六条要求 + 实现细节（DSH / Claude Code 读这个） |
| `prompt.md` | 通用提示词，可直接粘进任何对话框（ChatGPT / Claude / Gemini / Kimi…） |
| `assets/docx_helpers.py` | OMML 公式拼装、三线表、带语法着色的代码块 |

## 安装

### DSH

把整个目录放到技能目录，会自动被发现（不用重启）：

```
~/.dsh/skills/cn-lab-report/
```

Windows 下是 `C:\Users\<你>\.dsh\skills\cn-lab-report\`。

### Claude Code

```
~/.claude/skills/cn-lab-report/
```

同样放 `SKILL.md` 和 `assets/`。

### Cursor / Codex / 其他能读仓库的 agent

克隆本仓库，把 `AGENTS.md` 或 `SKILL.md` 加进项目规则；也可以在对话里直接说“按 SKILL.md 的六条要求写”。

### 只能对话、不能读写文件

打开 `prompt.md`，把分隔线以下的整段粘进对话框或系统提示词，然后附上报告模板。

## 依赖

`assets/docx_helpers.py` 需要：

- Python 3.10+
- `python-docx` 1.2+
- `lxml`（python-docx 自带依赖）

不需要 pandoc、不需要 Office。

## 为什么它不是一句话就能做

这几件事用 `python-docx` 都不好办，坑在于：

- python-docx 不支持公式，得手写 OMML；机器上一般既没 pandoc 也没 `MML2OMML.XSL`
- 公式段用 `exact` 行距会把分式裁掉，必须 `auto`
- 代码块要连续段落用同一套 `pBdr` 才能并成一个整框
- 表格与表题、图片与图注不用 keep-with-next 就会被分页拆开
- 8pt 等宽字体在 14.36cm 版心里只能放约 84 个半角当量

`docx_helpers.py` 把这些都封装好了，已实测通过。

## 用法示例

能读写文件的环境：

```
（附上实验报告模板）
按标准来做报告。
```

纯对话环境：

```
（粘贴 prompt.md 内容）
（附上模板和运行结果）
```

## 许可

MIT
