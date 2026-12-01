# cn-lab-report

本仓库是一份**中文实验/上机报告**写作技能。用户说“按标准来做报告”即指本技能。

## 给 agent 的入口

- **详细规则**：读 `SKILL.md`（执行流程 + 六条硬性要求 + 避坑清单）
- **纯对话提示词**：`prompt.md`
- **docx 工具与 CLI**：`assets/docx_helpers.py`（OMML 公式 / `latex_to_omml`、三线表、多语言代码块、模板测宽与安全落盘）

## 两条常用命令

```bash
python assets/docx_helpers.py inspect 模板.docx   # 动手前先看版心、单元格宽度与空白占位段
python assets/docx_helpers.py check 报告.docx     # 交付前自动体检 XML 完整性与六条红线
```

## 六条要求速览

1. 只填模板空白处，不动原有格式，个人信息留空
2. 正文去掉 AI 味，数字落到具体
3. 公式必须是公式编辑器对象（OMML），不能是纯文字
4. 代码块要等宽字体 + 底色边框 + 多语言语法着色，不超宽折行
5. 运行结果用三线表呈现，不直接粘贴终端输出
6. 只放核心代码，省略部分留注释说明

动手前先读 `SKILL.md` 并跑 `inspect`，交付前跑 `check` 并对照末尾自检清单。
