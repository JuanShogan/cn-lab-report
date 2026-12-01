# -*- coding: utf-8 -*-
"""中文实验报告 docx 工具集

配合 cn-lab-report skill 使用。三块内容：
  1. OMML 公式构造 —— python-docx 不支持公式，这里直接拼 Word 原生公式 XML
  2. 三线表 —— 顶线 / 表头线 / 底线，无竖线
  3. 带边框着色的代码块 —— 段落级 pBdr + shd，跨页自动续框

依赖：python-docx(1.2+) / lxml。不需要 pandoc，也不需要 Office 的 MML2OMML.XSL。
"""

import io
import keyword
import tokenize
from xml.sax.saxutils import escape

from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt

# 版心宽度(twips)。A4 + 左右各 1.25in 边距 ≈ 8304
TEXT_W = 8304
BODY_SZ = 24          # 半磅: 12pt(小四)
CODE_FILL = "F7F9FB"
CODE_EDGE = "C9D6E2"

COLORS = {
    "tx": "24292F",   # 普通
    "kw": "0000C0",   # 关键字
    "bi": "0B6E99",   # 内置函数
    "st": "A31515",   # 字符串
    "cm": "2E7D32",   # 注释
    "nu": "098658",   # 数字
}

_KEYWORDS_EXTRA = {"True", "False", "None", "self", "__file__", "__name__"}
_BUILTINS = {"print", "len", "zip", "range", "str", "int", "float", "list",
             "dict", "sum", "round", "open", "enumerate", "sorted", "min",
             "max", "abs", "isinstance"}


# ---------------------------------------------------------------- 通用段落

def _rpr(ascii_, cn, sz, bold=False, color=None):
    b = "<w:b/><w:bCs/>" if bold else ""
    c = '<w:color w:val="%s"/>' % color if color else ""
    return ('<w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" '
            'w:cs="%s"/>%s%s<w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr>'
            % (ascii_, ascii_, cn, ascii_, b, c, sz, sz))


def _run(text, rpr):
    return ('<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>'
            % (rpr, escape(text)))


def _p(ppr, body):
    return parse_xml("<w:p %s><w:pPr>%s</w:pPr>%s</w:p>"
                     % (nsdecls("w"), ppr, body))


def _spacing(line, rule="exact", before=0, after=0):
    return ('<w:spacing w:before="%d" w:after="%d" w:line="%d" '
            'w:lineRule="%s"/>' % (before, after, line, rule))


def body_para(text, sz=BODY_SZ, indent=480, cn="宋体"):
    """正文段: 首行缩进 2 字符, 固定行距 24 磅"""
    ppr = ('<w:pStyle w:val="Normal"/>' + _spacing(480) +
           '<w:ind w:start="0" w:firstLine="%d" w:end="-51"/>' % indent)
    return _p(ppr, _run(text, _rpr(cn, cn, sz)))


def caption(text, sz=21, before=30, after=70, keep_next=False):
    """图注(表题在表上方也要用这个, 只是 keep_next 传 True)"""
    k = "<w:keepNext/>" if keep_next else ""
    ppr = ('<w:pStyle w:val="Normal"/>' + k + _spacing(480, before=before,
                                                       after=after) +
           '<w:ind w:start="0" w:firstLine="0" w:end="-51"/>'
           '<w:jc w:val="center"/>')
    return _p(ppr, _run(text, _rpr("宋体", "宋体", sz)))


def spacer(half_pt=120):
    """表后空一小段, 免得和下文贴死"""
    return _p('<w:pStyle w:val="Normal"/>' + _spacing(half_pt, "exact") +
              '<w:ind w:start="0" w:firstLine="0" w:end="-51"/>', "")


# ---------------------------------------------------------------- OMML 公式
# 元素顺序不能错: m:rPr -> w:rPr -> m:t

class MATH(str):
    """标记: 这段是 OMML, 插入时不能当普通文字转义"""


NS_MATH = ('xmlns:m="http://schemas.openxmlformats.org/officeDocument/'
           '2006/math" xmlns:w="http://schemas.openxmlformats.org/'
           'wordprocessingml/2006/main"')


def _math_rpr(sz=BODY_SZ, upright=False, bold=False):
    m = '<m:rPr><m:sty m:val="p"/></m:rPr>' if upright else ""
    b = "<w:b/><w:bCs/>" if bold else ""
    return (m + '<w:rPr><w:rFonts w:ascii="Cambria Math" '
            'w:hAnsi="Cambria Math" w:eastAsia="宋体" w:cs="Cambria Math"/>'
            '%s<w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr>' % (b, sz, sz))


def mr(text, upright=False, sz=BODY_SZ):
    """公式里的文本 run。upright=True 用于 min/exp/sign 这类正体函数名"""
    return ('<m:r>%s<m:t xml:space="preserve">%s</m:t></m:r>'
            % (_math_rpr(sz, upright), escape(text)))


def frac(num, den):
    return "<m:f><m:num>%s</m:num><m:den>%s</m:den></m:f>" % (num, den)


def sup(base, s):
    return "<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>" % (base, s)


def sub(base, s):
    return "<m:sSub><m:e>%s</m:e><m:sub>%s</m:sub></m:sSub>" % (base, s)


def subsup(base, sb, sp):
    return ("<m:sSubSup><m:e>%s</m:e><m:sub>%s</m:sub><m:sup>%s</m:sup>"
            "</m:sSubSup>" % (base, sb, sp))


def nsum(sb, sp, body):
    """求和号, 上下限写在符号正上下"""
    return ('<m:nary><m:naryPr><m:chr m:val="\u2211"/>'
            '<m:limLoc m:val="undOvr"/><m:subHide m:val="0"/>'
            '<m:supHide m:val="0"/></m:naryPr>'
            '<m:sub>%s</m:sub><m:sup>%s</m:sup><m:e>%s</m:e></m:nary>'
            % (sb, sp, body))


def delim(inner, beg="(", end=")"):
    return ('<m:d><m:dPr><m:begChr m:val="%s"/><m:endChr m:val="%s"/>'
            "</m:dPr><m:e>%s</m:e></m:d>" % (beg, end, inner))


def limlow(base, lim):
    """min 下面挂 (w,b) 这种"""
    return "<m:limLow><m:e>%s</m:e><m:lim>%s</m:lim></m:limLow>" % (base, lim)


def omath(*parts):
    return MATH('<m:oMath %s>%s</m:oMath>' % (NS_MATH, "".join(parts)))


def _as_list(parts):
    return [parts] if isinstance(parts, str) else list(parts)


def eq_para(parts, number=None, text_w=TEXT_W):
    """独立公式段。

    行距必须 auto —— exact 会把分式/求和的下半截裁掉。
    编号靠 居中制表位 + 右对齐制表位 实现, 不能用空格凑。
    """
    ppr = ('<w:pStyle w:val="Normal"/>'
           '<w:tabs><w:tab w:val="center" w:pos="%d"/>'
           '<w:tab w:val="right" w:pos="%d"/></w:tabs>'
           % (text_w // 2, text_w) +
           _spacing(360, "auto", before=60, after=60) +
           '<w:ind w:start="0" w:firstLine="0" w:end="-51"/>')
    pieces = ["<w:r><w:tab/></w:r>"]
    for item in _as_list(parts):
        if isinstance(item, MATH):
            pieces.append(item)
        elif isinstance(item, tuple) and item[0] == "text":
            pieces.append(_run(item[1], _rpr("宋体", "宋体", BODY_SZ)))
    if number:
        pieces.append("<w:r><w:tab/></w:r>")
        pieces.append(_run("（%s）" % number, _rpr("宋体", "宋体", BODY_SZ)))
    return _p(ppr, "".join(pieces))


def body_with_math(parts):
    """正文里夹行内公式。行内别用 m:f, 会撑高整行 —— 用 2/‖w‖ 这种斜杠写法"""
    ppr = ('<w:pStyle w:val="Normal"/>' + _spacing(480) +
           '<w:ind w:start="0" w:firstLine="480" w:end="-51"/>')
    pieces = []
    for item in _as_list(parts):
        if isinstance(item, MATH):
            pieces.append(item)
        else:
            pieces.append(_run(item, _rpr("宋体", "宋体", BODY_SZ)))
    return _p(ppr, "".join(pieces))


# ---------------------------------------------------------------- 代码块

def _border(color, pt=3):
    side = 'w:val="single" w:sz="4" w:space="%d" w:color="%s"' % (pt, color)
    tb = 'w:val="single" w:sz="4" w:space="2" w:color="%s"' % color
    return ("<w:pBdr><w:top %s/><w:left %s/><w:bottom %s/><w:right %s/></w:pBdr>"
            % (tb, side, tb, side))


def code_para(segments, fill=CODE_FILL, edge=CODE_EDGE, sz=16, line=210,
              before=0, after=0):
    """一行代码。连续多行同款边框会自动并成一个整框, 跨页也不会散。"""
    ppr = ('<w:pStyle w:val="Normal"/>' + _border(edge) +
           '<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % fill +
           _spacing(line, "exact", before=before, after=after) +
           '<w:ind w:start="60" w:end="60"/>')
    runs = [_run(t, _rpr("Consolas", "宋体", sz, color=COLORS.get(k, "24292F")))
            for t, k in segments if t]
    if not runs:
        runs = ["<w:r>%s</w:r>" % _rpr("Consolas", "宋体", sz)]
    return _p(ppr, "".join(runs))


def highlight(src):
    """返回 ({行号: [(起, 止, 类别)]}, 行列表) —— 给 code_para 配色用"""
    lines = src.split("\n")
    spans = {}
    try:
        toks = list(tokenize.generate_tokens(io.StringIO(src).readline))
    except (tokenize.TokenError, IndentationError):
        return spans, lines
    for tok in toks:
        ttype, tstr, (srow, scol), (erow, ecol), _ = tok
        kind = None
        if ttype == tokenize.COMMENT:
            kind = "cm"
        elif ttype == tokenize.STRING:
            kind = "st"
        elif ttype == tokenize.NUMBER:
            kind = "nu"
        elif ttype == tokenize.NAME:
            if keyword.iskeyword(tstr) or tstr in _KEYWORDS_EXTRA:
                kind = "kw"
            elif tstr in _BUILTINS:
                kind = "bi"
        if kind is None:
            continue
        if srow == erow:
            spans.setdefault(srow, []).append([scol, ecol, kind])
        else:
            for r in range(srow, erow + 1):
                a = scol if r == srow else 0
                b = ecol if r == erow else len(lines[r - 1])
                if b > a:
                    spans.setdefault(r, []).append([a, b, kind])
    return spans, lines


def split_line(line, marks):
    """把一行切成 [(文本, 类别)]"""
    if not marks:
        return [(line, "tx")]
    out, pos = [], 0
    for a, b, kind in sorted(marks):
        a, b = max(a, pos), min(b, len(line))
        if a > pos:
            out.append((line[pos:a], "tx"))
        if b > a:
            out.append((line[a:b], kind))
        pos = max(pos, b)
    if pos < len(line):
        out.append((line[pos:], "tx"))
    return out or [(line, "tx")]


def code_block(src, max_units=84):
    """整段代码 -> 元素列表。先自查宽度, 超了会折行。

    8pt Consolas 在 14.36cm 版心里约能放 84 个"半角当量"(一个汉字算 2)。
    """
    spans, lines = highlight(src)
    for i, line in enumerate(lines, start=1):
        units = sum(2 if ord(c) > 127 else 1 for c in line)
        if units > max_units:
            raise ValueError("第 %d 行太宽(%d 半角当量), 会折行: %s"
                             % (i, units, line[:50]))
    els = []
    for i, line in enumerate(lines, start=1):
        els.append(code_para(
            split_line(line, spans.get(i)),
            before=140 if i == 1 else 0,
            after=140 if i == len(lines) else 0))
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


def _cell_run(par, text, size=10.5, bold=False, align="center"):
    par.alignment = (WD_ALIGN_PARAGRAPH.CENTER if align == "center"
                     else WD_ALIGN_PARAGRAPH.LEFT)
    pf = par.paragraph_format
    pf.first_line_indent = Pt(0)
    pf.left_indent = Pt(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    run = par.add_run(text)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = "宋体"
    rf = run._element.get_or_add_rPr().get_or_add_rFonts()
    for attr in ("w:eastAsia", "w:hAnsi", "w:ascii"):
        rf.set(qn(attr), "宋体")


def three_line_table(doc, data, widths, first_left=True, size=10.5):
    """三线表。data[0] 是表头; widths 为各列厘米宽。返回 w:tbl 元素。

    表格行设了 cantSplit 和行间 keepNext, 不会被分页拆开;
    表题记得用 caption(..., keep_next=True) 挂在表上方。
    """
    nrow, ncol = len(data), len(data[0])
    t = doc.add_table(rows=nrow, cols=ncol)
    tbl = t._tbl
    total = int(round(sum(widths) * 567))
    tbl.replace(tbl.tblPr,
                parse_xml(_TBL_PR % {"ns": nsdecls("w"), "w": total}))

    for i, w in enumerate(widths):
        t.columns[i].width = Cm(w)
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)

    for r, rowdata in enumerate(data):
        for c, val in enumerate(rowdata):
            cell = t.cell(r, c)
            head = (r == 0)
            par = cell.paragraphs[0]
            _cell_run(par, val, size=size, bold=head,
                      align="left" if (c == 0 and first_left) else "center")
            if r < nrow - 1:
                par.paragraph_format.keep_with_next = True
            if head:
                cell._tc.get_or_add_tcPr().append(parse_xml(
                    '<w:tcBorders %s><w:bottom w:val="single" w:sz="6"'
                    ' w:space="0" w:color="000000"/></w:tcBorders>'
                    % nsdecls("w")))
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    for r, row in enumerate(t.rows):
        tr = row._tr
        old = tr.find(qn("w:trPr"))
        if old is not None:
            tr.remove(old)
        props = "<w:cantSplit/>" + ("<w:tblHeader/>" if r == 0 else "")
        tr.insert(0, parse_xml("<w:trPr %s>%s</w:trPr>"
                               % (nsdecls("w"), props)))
    return tbl


# ---------------------------------------------------------------- 插图

def image_para(doc, path, width_cm):
    """居中插图。设 keepNext, 免得图片和图注被分页拆开。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.first_line_indent = Pt(0)
    pf.line_spacing = 1.0
    pf.space_before = Pt(6)
    pf.space_after = Pt(2)
    pf.keep_with_next = True
    p.add_run().add_picture(path, width=Cm(width_cm))
    return p._p


def insert_after(anchor, elements):
    """把一串元素插到 anchor 后面, 然后删掉 anchor 本身"""
    cur = anchor
    for e in elements:
        cur.addnext(e)
        cur = e
    anchor.getparent().remove(anchor)
