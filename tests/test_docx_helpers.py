# -*- coding: utf-8 -*-
"""cn-lab-report 工具集单元测试与端到端回归测试。"""

import subprocess
import sys
import warnings
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "assets"))

import docx_helpers as dh  # noqa: E402


# ---------------------------------------------------------------- OMML & LaTeX

def test_omml_primitives_and_escaping():
    # delim 传入 < > 尖括号不能报 XML 解析错误
    el = dh.eq_para(
        dh.omath(
            dh.delim(dh.mr("x, y"), beg="<", end=">"),
            dh.mr(" = ", upright=True),
            dh.sqrt(dh.frac(dh.mr("1", upright=True), dh.mr("n"))),
        ),
        number=1,
    )
    assert el.tag == qn("w:p")
    # eq_para 行距必须是 auto，且不带硬编码 w:end="-51"
    xml = el.xml
    assert 'w:lineRule="auto"' in xml
    assert 'w:end="-51"' not in xml
    assert 'm:begChr m:val="&lt;"' in xml
    assert 'm:endChr m:val="&gt;"' in xml
    assert 'm:degHide m:val="1"' in xml


def test_mr_bold_and_upright_sets_m_sty():
    plain_bold = dh.mr("w", upright=True, bold=True)
    italic_bold = dh.mr("w", upright=False, bold=True)
    upright_only = dh.mr("min", upright=True, bold=False)

    assert '<m:sty m:val="b"/>' in plain_bold
    assert "<w:b/>" in plain_bold
    assert '<m:sty m:val="bi"/>' in italic_bold
    assert '<m:sty m:val="p"/>' in upright_only


def test_nary_hides_empty_limits():
    full = dh.nsum(dh.mr("i=1"), dh.mr("n"), dh.sub(dh.mr("x"), dh.mr("i")))
    sub_only = dh.nsum(dh.mr("i"), "", dh.sub(dh.mr("x"), dh.mr("i")))
    integral = dh.nint("", "", dh.mr("f(x)dx"))

    assert '<m:subHide m:val="0"/><m:supHide m:val="0"/>' in full
    assert '<m:subHide m:val="0"/><m:supHide m:val="1"/>' in sub_only
    assert '<m:subHide m:val="1"/><m:supHide m:val="1"/>' in integral
    assert '<m:limLoc m:val="subSup"/>' in integral


def test_eq_para_accepts_plain_strings_and_text_tuples():
    p = dh.eq_para(
        [
            dh.omath(dh.mr("y"), dh.mr(" = ", upright=True), dh.mr("ax+b")),
            "，其中 ",
            ("text", "a > 0"),
        ],
        number=0,
    )
    txt = "".join(t.text or "" for t in p.iter(qn("w:t")))
    assert "，其中 " in txt
    assert "a > 0" in txt
    assert "（0）" in txt


def test_latex_to_omml_common_expressions():
    cases_exprs = [
        r"\frac{1}{n}\sum_{i=1}^n (y_i - \hat{y}_i)^2",
        r"\sqrt[3]{x^2 + \alpha \cdot \beta}",
        r"\min_{\mathbf{w}, b} \frac{1}{2}\|\mathbf{w}\|^2 + C \sum_{i=1}^n \xi_i",
        r"\arg\min_{\theta} \mathcal{L}(\theta) = \mathbf{w}^\top \mathbf{x} + b",
        r"f(x) = \begin{cases} x, & \text{if } x > 0 \\ 0, & \text{if } x \le 0 \end{cases}",
        r"A = \begin{pmatrix} a_{11} & a_{12} \\ a_{21} & a_{22} \end{pmatrix}",
        r"$$\int_0^\infty e^{-x^2}\,dx = \frac{\sqrt{\pi}}{2}$$",
    ]
    for expr in cases_exprs:
        m = dh.latex_to_omml(expr)
        assert isinstance(m, dh.MATH)
        p = dh.eq_para(m, number=1)
        assert p.find(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath") is not None

    # 验证 \text{...} 内部空格被完整保留
    m_txt = dh.latex_to_omml(r"\text{if } x > 0")
    assert ">if <" in m_txt


def test_latex_to_omml_unknown_command_raises():
    with pytest.raises(ValueError, match="暂不支持"):
        dh.latex_to_omml(r"\nonexistentmacro{x}")


# ---------------------------------------------------------------- 代码高亮与宽度

def test_python_312_fstring_and_crlf_and_tab_highlight():
    src = 'def f(x):\r\n\t# 注释里的 "字符串"\r\n\ts = f"val={x:.2f} # 非注释"\r\n\treturn s'
    spans, lines = dh.highlight(src, lang="python")
    # CRLF 已归一化且 Tab 已展开为空格
    assert all("\r" not in ln and "\t" not in ln for ln in lines)
    assert lines[1].startswith("    #")
    # 第 2 行是整行注释
    segs2 = dh.split_line(lines[1], spans.get(2))
    assert any(k == "cm" and '"字符串"' in t for t, k in segs2)
    # 第 3 行 f-string 必须着色为 st，且其中的 # 不能被误染成 cm
    segs3 = dh.split_line(lines[2], spans.get(3))
    assert any(k == "st" for t, k in segs3)
    assert not any(k == "cm" for _, k in segs3)


def test_multilang_highlight_c_java_sql_matlab_bash():
    c_src = '#include <stdio.h>\nint main() {\n    const char *s = "// not comment"; // real\n    return 0;\n}'
    spans, lines = dh.highlight(c_src, lang="c")
    assert any(k == "pp" for _, k in dh.split_line(lines[0], spans.get(1)))
    segs3 = dh.split_line(lines[2], spans.get(3))
    assert any(k == "st" and "// not comment" in t for t, k in segs3)
    assert any(k == "cm" and "// real" in t for t, k in segs3)

    sql_src = "SELECT COUNT(*) FROM users WHERE name = '-- literal'; -- comment"
    spans, lines = dh.highlight(sql_src, lang="sql")
    segs = dh.split_line(lines[0], spans.get(1))
    assert any(k == "kw" and t == "SELECT" for t, k in segs)
    assert any(k == "bi" and t == "COUNT" for t, k in segs)
    assert any(k == "st" and "-- literal" in t for t, k in segs)
    assert any(k == "cm" and "-- comment" in t for t, k in segs)

    java_src = '@Override\npublic String run() { return "/* ok */"; }'
    spans, lines = dh.highlight(java_src, lang="java")
    assert any(k == "pp" for _, k in dh.split_line(lines[0], spans.get(1)))
    assert any(k == "kw" and t == "public" for t, k in dh.split_line(lines[1], spans.get(2)))

    matlab_src = "function y = demo(x)\n% 注释\ny = mean(x');\nend"
    spans, lines = dh.highlight(matlab_src, lang="matlab")
    assert any(k == "cm" for _, k in dh.split_line(lines[1], spans.get(2)))
    assert any(k == "bi" and t == "mean" for t, k in dh.split_line(lines[2], spans.get(3)))

    bash_src = 'echo "$HOME # keep" # real comment'
    spans, lines = dh.highlight(bash_src, lang="bash")
    segs = dh.split_line(lines[0], spans.get(1))
    assert any(k == "st" and "# keep" in t for t, k in segs)
    assert any(k == "cm" and "# real comment" in t for t, k in segs)


def test_code_block_reports_all_overflow_lines_and_modes():
    src = "a = 1\n" + ("x" * 90) + "\nb = 2\n" + ("中" * 45)
    with pytest.raises(ValueError) as exc:
        dh.code_block(src, max_units=84)
    msg = str(exc.value)
    assert "第 2 行" in msg
    assert "第 4 行" in msg

    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        els = dh.code_block(src, max_units=84, on_overflow="warn")
        assert len(els) == 4
        assert len(caught) == 1

    els_ignore = dh.code_block(src, max_units=84, on_overflow="ignore")
    assert len(els_ignore) == 4


def test_code_block_empty_line_has_no_wt():
    els = dh.code_block("x = 1\n\ny = 2")
    assert len(els) == 3
    # 空行只含 w:rPr 不含 w:t
    assert els[1].find(f".//{qn('w:t')}") is None


# ---------------------------------------------------------------- 三线表与表格单元格保护

def test_three_line_table_numbers_aligns_and_schema_order():
    doc = Document()
    tbl = dh.three_line_table(
        doc,
        [
            ["模型", "样本数", "准确率"],
            ["SVM", 45, 0.9111],
            ["KNN", None, 0.8667],
        ],
        widths=[4.0, 3.0, 3.0],
        aligns=["left", "center", "right"],
    )
    # trPr 必须是 tr 第一个子元素，且 header 有 tblHeader + cantSplit
    trs = tbl.findall(qn("w:tr"))
    assert len(trs) == 3
    for idx, tr in enumerate(trs):
        tr_pr = tr.find(qn("w:trPr"))
        assert tr.index(tr_pr) == 0
        assert tr_pr.find(qn("w:cantSplit")) is not None
        if idx == 0:
            assert tr_pr.find(qn("w:tblHeader")) is not None

    # 表头单元格 tcPr 内 tcBorders 必须在 vAlign 前面
    head_tc_pr = trs[0].findall(qn("w:tc"))[0].find(qn("w:tcPr"))
    tags = [ch.tag.split("}")[-1] for ch in head_tc_pr]
    assert tags.index("tcBorders") < tags.index("vAlign")

    # 校验异常参数
    with pytest.raises(ValueError):
        dh.three_line_table(doc, [], widths=[3.0])
    with pytest.raises(ValueError):
        dh.three_line_table(doc, [["a", "b"]], widths=[3.0])


def test_insert_after_in_table_cell_prevents_word_corruption(tmp_path):
    doc = Document()
    outer = doc.add_table(rows=1, cols=1)
    cell = outer.cell(0, 0)
    cell.width = Cm(14.5)
    anchor = cell.paragraphs[0]._p

    nested = dh.three_line_table(doc, [["列1", "列2"], ["A", 1]], widths=[5.0, 5.0])
    # 即使调用方忘了在嵌套表后面加 spacer()，insert_after 也必须自动补尾段 w:p
    dh.insert_after(anchor, [dh.caption("表 1 测试表", keep_next=True), nested])

    blocks = [ch for ch in cell._tc if ch.tag in (qn("w:p"), qn("w:tbl"))]
    assert blocks[-1].tag == qn("w:p")

    out = dh.safe_save(doc, tmp_path / "nested_ok.docx")
    res = dh.validate_docx(out)
    assert res["ok"], res["errors"]


def test_measure_width_and_replace_paragraph_text():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(3.0)
    body_w = dh.measure_width(doc)
    assert abs(body_w - int(round(Cm(15.0).twips))) <= 2

    tbl = doc.add_table(rows=1, cols=1)
    tbl.cell(0, 0).width = Cm(12.0)
    cell_w = dh.measure_width(doc, tbl.cell(0, 0).paragraphs[0]._p)
    assert 6000 < cell_w < 6800  # 12cm ≈ 6803 twips minus margins

    p = doc.add_paragraph()
    r1 = p.add_run("原")
    r1.bold = True
    r2 = p.add_run("文字")
    dh.replace_paragraph_text(p, "新标题")
    assert p.text == "新标题"
    assert p.runs[0].bold is True


def test_safe_save_fallback_when_locked(tmp_path, monkeypatch):
    doc = Document()
    doc.add_paragraph("ok")
    target = tmp_path / "report.docx"
    target.write_bytes(b"placeholder")

    real_open = open

    def fake_open(file, mode="r", *args, **kwargs):
        if Path(file) == target and "r+b" in mode:
            raise PermissionError("locked by WPS")
        return real_open(file, mode, *args, **kwargs)

    monkeypatch.setattr("builtins.open", fake_open)
    with pytest.raises(PermissionError, match="Word 或 WPS 占用"):
        dh.safe_save(doc, target, fallback=False)

    saved = dh.safe_save(doc, target, fallback=True)
    assert saved.name == "report_new.docx"
    assert saved.exists()


# ---------------------------------------------------------------- 体检与 CLI

def test_validate_docx_catches_rule_violations(tmp_path):
    doc = Document()
    # 违规 1：重复编号
    doc.add_paragraph("三、三、设计思想")
    # 违规 2：AI 味套话与空洞大词
    doc.add_paragraph("综上所述，本方法效果良好，具有重要意义。")
    # 违规 3：含分式的公式段用 exact 行距
    bad_eq = parse_xml(
        f'<w:p {nsdecls("w")}><w:pPr>'
        '<w:spacing w:line="480" w:lineRule="exact"/>'
        f"</w:pPr>{dh.omath(dh.frac(dh.mr('1'), dh.mr('2')))}</w:p>"
    )
    doc.element.body.append(bad_eq)
    # 违规 3b：纯文字假公式
    doc.add_paragraph("w·x + b = 0")
    # 违规 5：原始终端输出
    doc.add_paragraph("Epoch 1/10 - loss: 0.4213 - acc: 0.8500")
    # 违规 6：完整代码见下
    doc.add_paragraph("完整代码见下：")
    # 违规 5b：表题没设 keepNext，且后跟表格
    doc.add_paragraph("表 1 测试结果")
    dh.three_line_table(doc, [["A", "B"], [1, 2]], widths=[4.0, 4.0])

    bad_path = tmp_path / "bad.docx"
    doc.save(str(bad_path))

    res = dh.validate_docx(bad_path)
    assert res["ok"] is False
    err_rules = {e["rule"] for e in res["errors"]}
    warn_rules = {w["rule"] for w in res["warnings"]}
    assert "R1" in err_rules
    assert "R3" in err_rules
    assert {"R2", "R3", "R5", "R6"}.issubset(warn_rules)


def test_demo_report_and_cli_end_to_end(tmp_path):
    out_docx = tmp_path / "demo.docx"
    demo_cmd = [
        sys.executable,
        str(ROOT / "examples" / "demo_report.py"),
        "--output",
        str(out_docx),
        "--strict",
    ]
    proc = subprocess.run(demo_cmd, capture_output=True, text=True, encoding="utf-8")
    assert proc.returncode == 0, proc.stdout + proc.stderr
    assert out_docx.exists()

    # 测试 CLI inspect & check
    ins = subprocess.run(
        [sys.executable, str(ROOT / "assets" / "docx_helpers.py"), "inspect", str(out_docx)],
        capture_output=True, text=True, encoding="utf-8",
    )
    assert ins.returncode == 0, ins.stderr
    assert "正文可用宽" in ins.stdout
    assert "四、结论与体会" in ins.stdout

    chk = subprocess.run(
        [sys.executable, str(ROOT / "assets" / "docx_helpers.py"), "check", str(out_docx), "--strict"],
        capture_output=True, text=True, encoding="utf-8",
    )
    assert chk.returncode == 0, chk.stdout + chk.stderr
    assert "PASS" in chk.stdout


def test_import_modes_package_and_file_location():
    import importlib.util

    # 1. 包导入方式
    from assets import docx_helpers as pkg_dh
    assert hasattr(pkg_dh, "latex_to_omml") and hasattr(pkg_dh, "validate_docx")

    # 2. 脱离 sys.path 按文件路径直接加载
    code = (
        "import importlib.util, sys; "
        "from pathlib import Path; "
        f"p = Path({str(ROOT / 'assets' / 'docx_helpers.py')!r}); "
        "sys.path = [x for x in sys.path if 'assets' not in x]; "
        "spec = importlib.util.spec_from_file_location('standalone_dh', p); "
        "mod = importlib.util.module_from_spec(spec); "
        "spec.loader.exec_module(mod); "
        "assert hasattr(mod, 'code_block') and hasattr(mod, 'inspect_template')"
    )
    proc = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True)
    assert proc.returncode == 0, proc.stderr
