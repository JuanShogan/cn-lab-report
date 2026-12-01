# -*- coding: utf-8 -*-
"""端到端示例：生成模拟学院表格式模板 -> 按六条要求填入内容 -> 自动体检。

运行：
    python examples/demo_report.py
    python examples/demo_report.py --output out/demo_report.docx --strict
"""

import argparse
import sys
import tempfile
from pathlib import Path

from docx import Document
from docx.shared import Cm, Pt

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "assets"))

import docx_helpers as dh  # noqa: E402


def build_mock_template(path):
    """构造一份典型的学院表格式实验报告空白模板。"""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.8)
    sec.right_margin = Cm(2.8)

    title = doc.add_paragraph()
    run = title.add_run("课程实验报告")
    run.font.size = Pt(16)
    run.font.bold = True

    # 顶部个人信息栏（按第 1 条保留空白给用户自填）
    info_tbl = doc.add_table(rows=1, cols=4)
    labels = ["姓名：", "", "学号：", ""]
    for idx, text in enumerate(labels):
        info_tbl.cell(0, idx).paragraphs[0].text = text

    doc.add_paragraph("")

    # 正文表格式大框（每节一个合并单列单元格，内含标题段 + 空白占位段）
    body_tbl = doc.add_table(rows=4, cols=1)
    sections = [
        "一、设计思想",
        "二、核心代码",
        "三、运行结果与分析",
        "四、结论与体会",
    ]
    for r, heading in enumerate(sections):
        cell = body_tbl.cell(r, 0)
        cell.width = Cm(15.0)
        p0 = cell.paragraphs[0]
        r0 = p0.add_run(heading)
        r0.font.bold = True
        r0.font.size = Pt(12)
        cell.add_paragraph("")  # 空白占位段落

    doc.save(str(path))
    return path


def fill_report(template_path, output_path):
    doc = Document(str(template_path))
    body_tbl = doc.tables[1]

    # 1. 设计思想（含行内公式 + LaTeX 速写公式 + 原语手拼公式）
    cell0 = body_tbl.cell(0, 0)
    anchor0 = cell0.paragraphs[-1]._p
    tw = dh.measure_width(doc, anchor0)

    p1 = dh.body_with_math([
        "本实验在 150 条鸢尾花样本上实现软间隔支持向量机，通过最小化正则项 ",
        dh.latex_to_omml(r"½\|\mathbf{w}\|^2"),
        " 与松弛变量之和求解分类超平面，决策函数见式（1），目标函数见式（2）。",
    ])
    eq1 = dh.eq_para(
        dh.latex_to_omml(r"f(\mathbf{x}) = \sign(\mathbf{w}^\top \mathbf{x} + b)"),
        number=1,
        text_w=tw,
    )
    eq2 = dh.eq_para(
        dh.latex_to_omml(
            r"\min_{\mathbf{w}, b} \frac{1}{2}\|\mathbf{w}\|^2 + C \sum_{i=1}^n \xi_i"
        ),
        number=2,
        text_w=tw,
    )
    eq3 = dh.eq_para(
        dh.latex_to_omml(r"\text{RMSE} = \sqrt{\frac{1}{n}\sum_{i=1}^n (y_i - \hat{y}_i)^2}"),
        number=3,
        text_w=tw,
    )
    dh.insert_after(anchor0, [p1, eq1, eq2, eq3])

    # 2. 核心代码（只留主链路 + 省略绘图说明，自动按单元格测宽）
    cell1 = body_tbl.cell(1, 0)
    anchor1 = cell1.paragraphs[-1]._p
    code_units = dh.max_code_units(dh.measure_width(doc, anchor1))
    core_src = '''# 训练与评估主链路（完整脚本 186 行，此处保留核心 18 行）
from sklearn.svm import SVC
from sklearn.metrics import accuracy_score

def train_and_eval(X_tr, y_tr, X_te, y_te, c_val=1.0):
    clf = SVC(kernel="rbf", C=c_val, gamma="scale")
    clf.fit(X_tr, y_tr)
    pred = clf.predict(X_te)
    acc = accuracy_score(y_te, pred)
    print(f"C={c_val:.1f} -> acc={acc:.4f}")  # Python 3.12 f-string 着色测试
    return clf, acc

def main():
    X_tr, X_te, y_tr, y_te = load_split(test_size=0.3, seed=42)
    clf, acc = train_and_eval(X_tr, y_tr, X_te, y_te, c_val=1.0)
    # 下面两个绘图函数共 82 行，只负责出图，这里略去，成品见图 1 至图 2
    # plot_decision_boundary(clf, X_te, y_te)
    # plot_confusion_matrix(clf, X_te, y_te)'''
    dh.insert_after(
        anchor1,
        [
            dh.body_para("核心代码见下（从 186 行精简至 18 行，已省略决策边界与混淆矩阵绘图函数）："),
            *dh.code_block(core_src, max_units=code_units, lang="python"),
        ],
    )

    # 3. 运行结果（拆成三线表；测试单元格末尾直接放嵌套表时 insert_after 的尾段防损坏保护）
    cell2 = body_tbl.cell(2, 0)
    anchor2 = cell2.paragraphs[-1]._p
    tbl_data = [
        ["核函数", "测试样本数", "错分数", "准确率", "支持向量数"],
        ["Linear", 45, 5, "88.89%", 38],
        ["Poly (d=3)", 45, 6, "86.67%", 47],
        ["RBF (C=1.0)", 45, 4, "91.11%", 42],
    ]
    tbl_el = dh.three_line_table(
        doc,
        tbl_data,
        widths=[3.2, 2.5, 2.0, 2.5, 2.8],
        aligns=["left", "center", "center", "right", "center"],
    )
    dh.insert_after(
        anchor2,
        [
            dh.body_para("表 1 汇总三种核函数在同一组 45 条测试样本上的实测结果。"),
            dh.caption("表 1 不同核函数测试集分类表现对比", keep_next=True),
            tbl_el,
        ],
    )

    # 4. 结论与体会（去 AI 味、落数字、写真实局限）
    cell3 = body_tbl.cell(3, 0)
    anchor3 = cell3.paragraphs[-1]._p
    dh.insert_after(
        anchor3,
        [
            dh.body_para(
                "RBF 核在 45 条测试样本里错 4 个，准确率 91.11%，比线性核少错 1 个。"
                "三阶多项式核多错了 2 个样本，我估计是高次项把类间边界弯得过头了，这一点还没有做网格验证。"
                "本次实验测试集样本量偏小且只做了一次 7:3 划分，后续改用五折交叉验证会更稳。"
            )
        ],
    )

    return dh.safe_save(doc, output_path, fallback=False)


def main():
    parser = argparse.ArgumentParser(description="生成并自动体检示例实验报告")
    parser.add_argument("--output", default=None, help="输出 docx 路径（默认写到临时目录）")
    parser.add_argument("--strict", action="store_true", help="有警告时返回非零退出码")
    args = parser.parse_args()

    with tempfile.TemporaryDirectory() as tmp:
        tpl = build_mock_template(Path(tmp) / "template.docx")
        info = dh.inspect_template(tpl)
        print("=== 模板探测 ===")
        print(dh._dc.format_inspect_report(info))

        out_path = Path(args.output) if args.output else Path(tmp) / "demo_report.docx"
        saved = fill_report(tpl, out_path)
        print(f"\n=== 已生成报告: {saved} ===")

        res = dh.validate_docx(saved)
        print(dh._dc.format_check_report(res))
        if not res["ok"]:
            return 1
        if args.strict and res["warnings"]:
            return 2
        return 0


if __name__ == "__main__":
    sys.exit(main())
