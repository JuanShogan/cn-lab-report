# -*- coding: utf-8 -*-
"""中文实验报告 docx 工具集

配合 cn-lab-report skill 使用。核心能力：
  1. OMML 公式构造 —— 原语拼装 + 零依赖 latex_to_omml() 速写
  2. 三线表 —— 顶线 / 表头线 / 底线，无竖线，支持多列对齐与自动防拆页
  3. 带边框着色的代码块 —— Python(含 3.12 f-string) / C / C++ / Java / JS / TS / SQL / MATLAB / Bash
  4. 模板适配工具 —— 动态测宽 measure_width() / run 级安全改字 / 安全落盘 / <w:tc> 尾段防损坏
  5. 命令行体检 —— `python assets/docx_helpers.py inspect|check <file.docx>`

依赖：python-docx(1.2+) / lxml。不需要 pandoc，也不需要 Office 的 MML2OMML.XSL。
"""

import argparse
import importlib.util
import json
import sys
import warnings
from pathlib import Path
from xml.sax.saxutils import escape

from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt


def _load_sibling(module_name):
    """兼容包导入、sys.path 直接导入以及按文件路径执行/加载。"""
    if __package__:
        try:
            return __import__(f"{__package__}.{module_name}", fromlist=[module_name])
        except ImportError:
            pass
    try:
        return __import__(module_name)
    except ImportError:
        mod_path = Path(__file__).resolve().parent / f"{module_name}.py"
        spec = importlib.util.spec_from_file_location(f"_cn_lab_{module_name}", mod_path)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        return mod


_ch = _load_sibling("code_highlight")
_lo = _load_sibling("latex_omml")
_dc = _load_sibling("docx_check")

# 向后兼容 re-export
COLORS = _ch.COLORS
highlight = _ch.highlight
split_line = _ch.split_line
display_width = _ch.display_width
normalize_code = _ch.normalize_code

BODY_SZ = _lo.BODY_SZ
NS_MATH = _lo.NS_MATH
MATH = _lo.MATH
mr = _lo.mr
frac = _lo.frac
sup = _lo.sup
sub = _lo.sub
subsup = _lo.subsup
sqrt = _lo.sqrt
accent = _lo.accent
hat = _lo.hat
bar = _lo.bar
vec = _lo.vec
nary = _lo.nary
nsum = _lo.nsum
nprod = _lo.nprod
nint = _lo.nint
delim = _lo.delim
limlow = _lo.limlow
limupp = _lo.limupp
matrix = _lo.matrix
cases = _lo.cases
omath = _lo.omath
latex_to_omml = _lo.latex_to_omml

inspect_template = _dc.inspect_template
validate_docx = _dc.validate_docx
max_code_units = _dc.calc_max_code_units

# 版心默认宽度(twips)。A4 + 左右各 1.25in 边距 ≈ 8304；优先用 measure_width(doc, anchor) 实测
TEXT_W = 8304
CODE_FILL = "F7F9FB"
CODE_EDGE = "C9D6E2"

_TCPR_ORDER = (
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders",
    "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
)


def _attr(val):
    return escape(str(val), {'"': "&quot;", "'": "&apos;"})


# ---------------------------------------------------------------- 通用段落

def _pstyle(style):
    return f'<w:pStyle w:val="{_attr(style)}"/>' if style else ""


def _rpr(ascii_, cn, sz, bold=False, color=None):
    a = _attr(ascii_)
    c_font = _attr(cn)
    b = "<w:b/><w:bCs/>" if bold else ""
    c = f'<w:color w:val="{_attr(color)}"/>' if color else ""
    return (
        f'<w:rPr><w:rFonts w:ascii="{a}" w:hAnsi="{a}" w:eastAsia="{c_font}" '
        f'w:cs="{a}"/>{b}{c}<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
    )


def _run(text, rpr):
    return f'<w:r>{rpr}<w:t xml:space="preserve">{escape(str(text))}</w:t></w:r>'


def _p(ppr, body):
    return parse_xml(f"<w:p {nsdecls('w')}><w:pPr>{ppr}</w:pPr>{body}</w:p>")


def _spacing(line, rule="exact", before=0, after=0):
    return (
        f'<w:spacing w:before="{before}" w:after="{after}" '
        f'w:line="{line}" w:lineRule="{_attr(rule)}"/>'
    )


def body_para(text, sz=BODY_SZ, indent=480, cn="宋体", ascii_font=None,
              line=480, style=None):
    """正文段: 默认首行缩进 2 字符, 固定行距 24 磅, 继承模板默认正文样式。"""
    af = ascii_font or cn
    ppr = (
        _pstyle(style)
        + _spacing(line)
        + f'<w:ind w:left="0" w:right="0" w:firstLine="{indent}"/>'
    )
    return _p(ppr, _run(text, _rpr(af, cn, sz)))


def caption(text, sz=21, before=30, after=70, keep_next=False,
            cn="宋体", ascii_font=None, style=None):
    """图注或表题（表题在表上方，keep_next 传 True）。"""
    af = ascii_font or cn
    k = "<w:keepNext/>" if keep_next else ""
    ppr = (
        _pstyle(style)
        + k
        + _spacing(480, before=before, after=after)
        + '<w:ind w:left="0" w:right="0" w:firstLine="0"/>'
        + '<w:jc w:val="center"/>'
    )
    return _p(ppr, _run(text, _rpr(af, cn, sz)))


def spacer(half_pt=120, style=None):
    """表后或单元格末尾空一小段，免得和下文贴死或触发单元格缺尾段损坏。"""
    return _p(
        _pstyle(style)
        + _spacing(half_pt, "exact")
        + '<w:ind w:left="0" w:right="0" w:firstLine="0"/>',
        "",
    )


# ---------------------------------------------------------------- OMML 段落

def _as_list(parts):
    return [parts] if isinstance(parts, str) else list(parts)


def eq_para(parts, number=None, text_w=TEXT_W, sz=BODY_SZ, cn="宋体",
            ascii_font=None, style=None):
    """独立公式段。

    行距必须 auto —— exact 会把分式/求和的下半截裁掉。
    编号靠 居中制表位 + 右对齐制表位 实现，不能用空格凑。
    parts 可为单个 MATH，或混合 MATH / 普通字符串 / ("text", s) 的列表。
    """
    af = ascii_font or cn
    ppr = (
        _pstyle(style)
        + f'<w:tabs><w:tab w:val="center" w:pos="{text_w // 2}"/>'
        + f'<w:tab w:val="right" w:pos="{text_w}"/></w:tabs>'
        + _spacing(360, "auto", before=60, after=60)
        + '<w:ind w:left="0" w:right="0" w:firstLine="0"/>'
    )
    pieces = ["<w:r><w:tab/></w:r>"]
    for item in _as_list(parts):
        if isinstance(item, MATH):
            pieces.append(item)
        elif isinstance(item, tuple) and len(item) >= 2 and item[0] == "text":
            pieces.append(_run(item[1], _rpr(af, cn, sz)))
        elif isinstance(item, str):
            pieces.append(_run(item, _rpr(af, cn, sz)))
        else:
            raise TypeError(f"eq_para 不支持的元素类型: {type(item).__name__}")
    if number is not None and str(number) != "":
        pieces.append("<w:r><w:tab/></w:r>")
        pieces.append(_run(f"（{number}）", _rpr(af, cn, sz)))
    return _p(ppr, "".join(pieces))


def body_with_math(parts, sz=BODY_SZ, indent=480, cn="宋体", ascii_font=None,
                   line=480, style=None):
    """正文里夹行内公式。行内别用 m:f，会撑高整行 —— 用 2/‖w‖ 这种斜杠写法。"""
    af = ascii_font or cn
    ppr = (
        _pstyle(style)
        + _spacing(line)
        + f'<w:ind w:left="0" w:right="0" w:firstLine="{indent}"/>'
    )
    pieces = []
    for item in _as_list(parts):
        if isinstance(item, MATH):
            pieces.append(item)
        else:
            pieces.append(_run(item, _rpr(af, cn, sz)))
    return _p(ppr, "".join(pieces))


# ---------------------------------------------------------------- 代码块

def _border(color, pt=3):
    c = _attr(color)
    side = f'w:val="single" w:sz="4" w:space="{pt}" w:color="{c}"'
    tb = f'w:val="single" w:sz="4" w:space="2" w:color="{c}"'
    return (
        f"<w:pBdr><w:top {tb}/><w:left {side}/>"
        f"<w:bottom {tb}/><w:right {side}/></w:pBdr>"
    )


def code_para(segments, fill=CODE_FILL, edge=CODE_EDGE, sz=16, line=210,
              before=0, after=0, style=None):
    """一行代码。连续多行同款边框会自动并成一个整框，跨页也不会散。"""
    ppr = (
        _pstyle(style)
        + _border(edge)
        + f'<w:shd w:val="clear" w:color="auto" w:fill="{_attr(fill)}"/>'
        + _spacing(line, "exact", before=before, after=after)
        + '<w:ind w:left="60" w:right="60" w:firstLine="0"/>'
    )
    runs = [
        _run(t, _rpr("Consolas", "宋体", sz, color=COLORS.get(k, COLORS["tx"])))
        for t, k in segments if t
    ]
    if not runs:
        runs = [f"<w:r>{_rpr('Consolas', '宋体', sz)}</w:r>"]
    return _p(ppr, "".join(runs))


def code_block(src, max_units=84, lang="python", tabsize=4, on_overflow="raise",
               fill=CODE_FILL, edge=CODE_EDGE, sz=16, line=210, style=None):
    """整段代码 -> 段落元素列表。先自查全部行的宽度，超宽时一次性汇总报错或告警。

    lang 支持: python(默认) / c / cpp / java / js / ts / sql / matlab / bash / text。
    on_overflow: "raise"(默认) | "warn" | "ignore"。
    """
    if on_overflow not in ("raise", "warn", "ignore"):
        raise ValueError(f"on_overflow 必须为 raise/warn/ignore，收到: {on_overflow}")

    spans, lines = highlight(src, lang=lang, tabsize=tabsize)
    if max_units is not None and on_overflow != "ignore":
        overflows = []
        for i, raw in enumerate(lines, start=1):
            units = display_width(raw)
            if units > max_units:
                overflows.append((i, units, raw[:50]))
        if overflows:
            detail = "\n".join(
                f"  第 {ln} 行 ({u} > {max_units} 半角当量): {preview}"
                for ln, u, preview in overflows
            )
            msg = f"代码存在 {len(overflows)} 行超宽，Word 中会折行:\n{detail}"
            if on_overflow == "raise":
                raise ValueError(msg)
            warnings.warn(msg, UserWarning, stacklevel=2)

    els = []
    total_lines = len(lines)
    for i, raw in enumerate(lines, start=1):
        els.append(code_para(
            split_line(raw, spans.get(i)),
            fill=fill,
            edge=edge,
            sz=sz,
            line=line,
            before=140 if i == 1 else 0,
            after=140 if i == total_lines else 0,
            style=style,
        ))
    return els


# ---------------------------------------------------------------- 三线表

_TBL_PR = (
    '<w:tblPr %(ns)s>'
    '<w:tblW w:w="%(w)d" w:type="dxa"/>'
    '<w:jc w:val="center"/>'
    '<w:tblBorders>'
    '<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
    '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
    '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
    '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
    '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
    '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
    '</w:tblBorders>'
    '<w:tblLayout w:type="fixed"/>'
    '<w:tblCellMar>'
    '<w:top w:w="50" w:type="dxa"/><w:left w:w="90" w:type="dxa"/>'
    '<w:bottom w:w="50" w:type="dxa"/><w:right w:w="90" w:type="dxa"/>'
    '</w:tblCellMar>'
    '<w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0"'
    ' w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>'
    '</w:tblPr>'
)

_ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
}


def _insert_tcpr_child(tc_pr, child):
    """按 ECMA-376 CT_TcPr 元素顺序插入或替换子元素。"""
    tag_name = child.tag.split("}")[-1]
    existing = tc_pr.find(child.tag)
    if existing is not None:
        tc_pr.replace(existing, child)
        return
    try:
        target_rank = _TCPR_ORDER.index(tag_name)
    except ValueError:
        tc_pr.append(child)
        return
    for idx, sib in enumerate(tc_pr):
        sib_name = sib.tag.split("}")[-1]
        if sib_name in _TCPR_ORDER and _TCPR_ORDER.index(sib_name) > target_rank:
            tc_pr.insert(idx, child)
            return
    tc_pr.append(child)


def _cell_run(par, text, size=10.5, bold=False, align="center",
              cn_font="宋体", ascii_font="宋体"):
    par.alignment = _ALIGN_MAP.get(align, WD_ALIGN_PARAGRAPH.CENTER)
    pf = par.paragraph_format
    pf.first_line_indent = Pt(0)
    pf.left_indent = Pt(0)
    pf.right_indent = Pt(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    run = par.add_run("" if text is None else str(text))
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = ascii_font
    rf = run._element.get_or_add_rPr().get_or_add_rFonts()
    rf.set(qn("w:eastAsia"), cn_font)
    rf.set(qn("w:ascii"), ascii_font)
    rf.set(qn("w:hAnsi"), ascii_font)
    rf.set(qn("w:cs"), ascii_font)


def three_line_table(doc, data, widths, first_left=True, size=10.5,
                     aligns=None, keep_together=None,
                     cn_font="宋体", ascii_font="宋体"):
    """三线表。data[0] 是表头；widths 为各列厘米宽。返回 w:tbl 元素。

    - 支持在 data 里直接放 int/float/None（自动转字符串）
    - aligns 可传每列对齐列表（如 ["left", "right", "right"]），覆盖 first_left
    - keep_together 默认在行数 <= 12 时为 True（防短表拆页），长表自动允许跨页并重复表头
    - 表题记得用 caption(..., keep_next=True) 挂在表上方
    """
    if not data or not data[0]:
        raise ValueError("three_line_table 的 data 不能为空")
    nrow = len(data)
    ncol = len(data[0])
    for idx, rowdata in enumerate(data):
        if len(rowdata) != ncol:
            raise ValueError(f"第 {idx} 行列数({len(rowdata)})与表头列数({ncol})不一致")
    if len(widths) != ncol:
        raise ValueError(f"widths 长度({len(widths)})与表头列数({ncol})不一致")
    if aligns is not None and len(aligns) != ncol:
        raise ValueError(f"aligns 长度({len(aligns)})与表头列数({ncol})不一致")

    if keep_together is None:
        keep_together = nrow <= 12

    col_twips = [int(round(Cm(w).twips)) for w in widths]
    total = sum(col_twips)

    t = doc.add_table(rows=nrow, cols=ncol)
    tbl = t._tbl
    tbl.replace(tbl.tblPr, parse_xml(_TBL_PR % {"ns": nsdecls("w"), "w": total}))

    # 精确同步 tblGrid 与每个单元格的 tcW，避免四舍五入漂移
    old_grid = tbl.find(qn("w:tblGrid"))
    new_grid = parse_xml(
        f"<w:tblGrid {nsdecls('w')}>"
        + "".join(f'<w:gridCol w:w="{w}"/>' for w in col_twips)
        + "</w:tblGrid>"
    )
    if old_grid is not None:
        tbl.replace(old_grid, new_grid)
    else:
        tbl.insert(1, new_grid)

    for r, rowdata in enumerate(data):
        head = r == 0
        for c, val in enumerate(rowdata):
            cell = t.cell(r, c)
            tc_pr = cell._tc.get_or_add_tcPr()
            _insert_tcpr_child(
                tc_pr,
                parse_xml(f'<w:tcW {nsdecls("w")} w:w="{col_twips[c]}" w:type="dxa"/>'),
            )
            if head:
                _insert_tcpr_child(
                    tc_pr,
                    parse_xml(
                        f'<w:tcBorders {nsdecls("w")}>'
                        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                        "</w:tcBorders>"
                    ),
                )
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            par = cell.paragraphs[0]
            col_align = (
                aligns[c]
                if aligns is not None
                else ("left" if (c == 0 and first_left) else "center")
            )
            _cell_run(
                par, val, size=size, bold=head, align=col_align,
                cn_font=cn_font, ascii_font=ascii_font,
            )
            if keep_together and r < nrow - 1:
                par.paragraph_format.keep_with_next = True
            elif head and nrow > 1:
                # 即使长表允许跨页，也保证表头不与第一行数据分离
                par.paragraph_format.keep_with_next = True

    for r, row in enumerate(t.rows):
        tr = row._tr
        old = tr.find(qn("w:trPr"))
        if old is not None:
            tr.remove(old)
        props = "<w:cantSplit/>" + ("<w:tblHeader/>" if r == 0 else "")
        tr.insert(0, parse_xml(f"<w:trPr {nsdecls('w')}>{props}</w:trPr>"))
    return tbl


# ---------------------------------------------------------------- 插图与定位工具

def image_para(doc, path, width_cm, keep_next=True):
    """居中插图。默认设 keepNext，免得图片和下方图注被分页拆开。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.first_line_indent = Pt(0)
    pf.left_indent = Pt(0)
    pf.right_indent = Pt(0)
    pf.line_spacing = 1.0
    pf.space_before = Pt(6)
    pf.space_after = Pt(2)
    pf.keep_with_next = keep_next
    p.add_run().add_picture(str(path), width=Cm(width_cm))
    return p._p


def insert_after(anchor, elements, remove_anchor=True):
    """把一串元素插到 anchor 后面，默认删掉占位 anchor。

    若 anchor 位于表格单元格 <w:tc> 内，会自动保证单元格末尾仍是一个 <w:p>，
    避免以嵌套 <w:tbl> 结尾或空单元格导致 Word 报文件损坏。
    """
    parent = anchor.getparent()
    if parent is None:
        raise ValueError("anchor 没有父节点，无法定位插入")
    cur = anchor
    for e in elements:
        cur.addnext(e)
        cur = e
    if remove_anchor:
        parent.remove(anchor)

    if parent.tag == qn("w:tc"):
        blocks = [
            ch for ch in parent
            if ch.tag in (qn("w:p"), qn("w:tbl"), qn("w:sdt"))
        ]
        if not blocks or blocks[-1].tag != qn("w:p"):
            parent.append(spacer(20))


def measure_width(doc, anchor=None):
    """自动测算可用排版宽度（twips）。

    传入 anchor 且其位于表格单元格 <w:tc> 内时，返回单元格扣除边距后的净宽；
    否则返回文档首页版心宽度（页面宽 - 左边距 - 右边距）。
    """
    if anchor is not None:
        el = anchor._p if hasattr(anchor, "_p") else anchor
        while el is not None:
            if el.tag == qn("w:tc"):
                w = _dc._cell_inner_width_twips(el)
                if w:
                    return w
                break
            el = el.getparent()
    return _dc._body_width_twips(doc)


def replace_paragraph_text(paragraph, text):
    """Run 级安全改字：保留模板原有首 run 的字体/字号/颜色等全部格式，不清空整段样式。"""
    runs = paragraph.runs
    if not runs:
        paragraph.add_run(str(text))
        return paragraph
    runs[0].text = str(text)
    for extra in runs[1:]:
        extra.text = ""
    return paragraph


def safe_save(doc, path, fallback=False):
    """安全保存 docx：先探测是否被 Word/WPS 占用，避免直接抛出晦涩错误。

    fallback=False（默认）：被占用时抛出带中文提示的 PermissionError。
    fallback=True：被占用时自动另存为 `<stem>_new.docx` 并返回实际保存路径。
    """
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)

    locked = False
    if target.exists():
        try:
            with open(target, "r+b"):
                pass
        except PermissionError:
            locked = True

    if locked:
        if not fallback:
            raise PermissionError(
                f"无法写入 {target}：文件正被 Word 或 WPS 占用。请先关闭它，或传入 fallback=True 自动另存。"
            )
        idx = 1
        while True:
            suffix = "_new" if idx == 1 else f"_new{idx}"
            cand = target.with_name(f"{target.stem}{suffix}{target.suffix}")
            if not cand.exists():
                target = cand
                break
            idx += 1

    doc.save(str(target))
    return target


# ---------------------------------------------------------------- CLI 入口

def _cli(argv=None):
    parser = argparse.ArgumentParser(
        prog="docx_helpers.py",
        description="cn-lab-report 模板探测与六条硬性要求自动体检工具",
    )
    sub_parsers = parser.add_subparsers(dest="cmd", required=True)

    p_ins = sub_parsers.add_parser("inspect", help="探测 docx 模板结构、版心宽度与空白占位槽")
    p_ins.add_argument("file", help="模板 .docx 路径")
    p_ins.add_argument("--json", action="store_true", help="以 JSON 格式输出")

    p_chk = sub_parsers.add_parser("check", help="按 XML 完整性 + 六条要求自动体检 docx")
    p_chk.add_argument("file", help="待检查 .docx 路径")
    p_chk.add_argument("--max-units", type=int, default=None, help="手动指定代码最大半角当量")
    p_chk.add_argument("--strict", action="store_true", help="有警告时也返回非零退出码")
    p_chk.add_argument("--json", action="store_true", help="以 JSON 格式输出")

    args = parser.parse_args(argv)
    if args.cmd == "inspect":
        info = inspect_template(args.file)
        if args.json:
            print(json.dumps(info, ensure_ascii=False, indent=2))
        else:
            print(_dc.format_inspect_report(info))
        return 0

    if args.cmd == "check":
        res = validate_docx(args.file, max_units=args.max_units)
        if args.json:
            print(json.dumps(res, ensure_ascii=False, indent=2))
        else:
            print(_dc.format_check_report(res))
        if not res["ok"]:
            return 1
        if args.strict and res["warnings"]:
            return 2
        return 0
    return 0


if __name__ == "__main__":
    sys.exit(_cli())
