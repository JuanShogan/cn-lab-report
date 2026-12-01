# cn-lab-report

一份给 AI 助手用的技能（skill），用来按学校模板写中文实验/上机报告（Word）。

触发语：**按标准来做报告**

## 它管什么

写课程实验报告时反复踩过的六条要求，固化成一个可复用的技能：

1. **只填模板空白处** —— 不动原有格式、不重复加“三、二、一”这类自动编号，个人信息留空
2. **正文去 AI 味** —— 不写“首先/其次/综上所述”“具有重要意义”，数字要落到具体
3. **公式必须是公式编辑器对象** —— Word 里双击能改，不是 `w·x+b=0` 这种纯文字
4. **代码块要排版** —— 等宽字体、底色边框、语法着色，不糊一大段黑字
5. **运行结果用表格** —— 不直接粘贴终端输出，按主题拆成三线表
6. **只放核心代码** —— 保留主链路，删掉绘图层，省略的调用留注释说明

## 为什么需要它

这几件事用 `python-docx` 都不好做，踩过的坑包括：

- python-docx 不支持公式，得手写 OMML；本机一般没有 pandoc，也没有 Office 的 `MML2OMML.XSL`
- 公式段用 `exact` 行距会把分式裁掉，必须用 `auto`
- 代码块边框要连续段落同款 `pBdr` 才能并成一个整框
- 表格和表题、图片和图注不用 `keepNext` 就会被分页拆开
- 8pt Consolas 在 14.36cm 版心里只能放约 84 个半角当量

`assets/docx_helpers.py` 把这些都封装好了，已实测通过。

## 安装

把整个目录放到 DSH 的技能目录：

```
~/.dsh/skills/cn-lab-report/
├── SKILL.md
└── assets/docx_helpers.py
```

Windows 下即 `C:\Users\<你>\.dsh\skills\cn-lab-report\`。放好后技能会自动被发现，不用重启。

## 依赖

`assets/docx_helpers.py` 依赖：

- Python 3.10+
- `python-docx` 1.2+
- `lxml`（python-docx 自带依赖）

不需要 pandoc、不需要 Office。

## 文件说明

| 文件 | 用途 |
|---|---|
| `SKILL.md` | 六条要求 + 自检清单 + 实现注意事项 |
| `assets/docx_helpers.py` | OMML 公式拼装、三线表、带语法着色的代码块、图注 |

## 用法示例

```
（附上实验报告模板）
按标准来做报告。
```

## 许可

MIT
