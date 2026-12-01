# -*- coding: utf-8 -*-
"""模板探测（inspect）与六条硬性要求自动体检（check）。

既可被 Python 代码调用，也可通过 `python assets/docx_helpers.py inspect/check` 命令行运行。
"""

import re
import zipfile
from collections import Counter
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

try:
    from .code_highlight import display_width
except ImportError:
    try:
        from code_highlight import display_width
    except ImportError:
        import importlib.util as _ilu

        _spec = _ilu.spec_from_file_location(
            "_cn_lab_code_highlight",
            Path(__file__).resolve().parent / "code_highlight.py",
        )
        _ch_mod = _ilu.module_from_spec(_spec)
        _spec.loader.exec_module(_ch_mod)
        display_width = _ch_mod.display_width

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_W = f"{{{_W_NS}}}"
_M = f"{{{_M_NS}}}"

_MONO_FONTS = {
    "consolas", "courier new", "courier", "menlo", "monaco",
    "jetbrains mono", "fira code", "cascadia mono", "cascadia code",
    "source code pro", "dejavu sans mono", "ubuntu mono",
}

_AI_CLICHE_PATTERNS = [
    ("套话衔接", re.compile(r"首先[，,]|其次[，,]|综上所述|总而言之|值得注意的是|不难看出|由此可见")),
    ("空洞大词", re.compile(r"具有重要意义|效果良好|显著提升|不可或缺|卓越的性能|极高的实用价值")),
    ("假升华结尾", re.compile(r"通过本次实验[，,]?我深刻认识|深刻体会到了|受益匪浅")),
]

_TERMINAL_PATTERNS = [
    ("Python 异常堆栈", re.compile(r"Traceback \(most recent call last\)")),
    ("训练日志粘贴", re.compile(r"\bEpoch\s+\d+\s*/\s*\d+", re.IGNORECASE)),
    ("sklearn 原始分类报告", re.compile(r"precision\s+recall\s+f1-score", re.IGNORECASE)),
    ("命令行提示符", re.compile(r"^\s*(?:PS [A-Za-z]:\\|\$\s+(?:python|gcc|g\+\+|java|./)|>>>\s)")),
    ("ASCII 字符表格", re.compile(r"\+[-=]{3,}\+[-=]{3,}\+")),
]

_DUP_HEADING_RE = re.compile(
    r"^\s*([一二三四五六七八九十]+、)\s*\1|^\s*(（[一二三四五六七八九十]+）)\s*\2|^\s*(\d+\.)\s*\3"
)
_CN_PREFIX_RE = re.compile(r"^\s*(?:[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）|\d+[、.])")
_PLAIN_MATH_RE = re.compile(r"(?:[a-zA-Z]\s*[·×]\s*[a-zA-Z]|[∑∫√‖]|w\s*·\s*x)")
_EQ_NUM_TAIL_RE = re.compile(r"[（(]\s*(\d+(?:\.\d+)?)\s*[）)]\s*$")
_TABLE_CAP_RE = re.compile(r"^\s*表\s*[\d一二三四五六七八九十]")
_FIG_CAP_RE = re.compile(r"^\s*图\s*[\d一二三四五六七八九十]")
_FULL_CODE_RE = re.compile(r"完整代码(?:见下|如下)")


def calc_max_code_units(text_w_twips, font_pt=8.0):
    """按可用宽度（twips）与等宽字号估算单行最大半角当量。"""
    if not text_w_twips or text_w_twips <= 400:
        return 84
    # 左右缩进 60+60 + 边框与留白 ~120 twips；Consolas 8pt 含安全余量约 96 twips/半角
    unit_twips = font_pt * 12.0
    return max(20, int((text_w_twips - 240) // unit_twips))


def _int_attr(el, attr):
    if el is None:
        return None
    val = el.get(qn(attr))
    if val is None:
        return None
    try:
        return int(val)
    except ValueError:
        return None


def _cell_inner_width_twips(tc):
    """测算单个 w:tc 单元格扣除左右边距后的可用宽度（twips）。"""
    tc_pr = tc.find(f"{_W}tcPr")
    tc_w = None
    if tc_pr is not None:
        w_el = tc_pr.find(f"{_W}tcW")
        if w_el is not None and w_el.get(f"{_W}type", "dxa") == "dxa":
            tc_w = _int_attr(w_el, "w:w")

    if not tc_w:
        # 从 tblGrid 推算
        tr = tc.getparent()
        tbl = tr.getparent() if tr is not None else None
        if tbl is not None:
            grid = tbl.find(f"{_W}tblGrid")
            if grid is not None:
                cols = [_int_attr(c, "w:w") or 0 for c in grid.findall(f"{_W}gridCol")]
                # 计算当前单元格起始列偏移
                col_idx = 0
                for sib in tr.findall(f"{_W}tc"):
                    if sib is tc:
                        break
                    sib_pr = sib.find(f"{_W}tcPr")
                    gs = sib_pr.find(f"{_W}gridSpan") if sib_pr is not None else None
                    col_idx += _int_attr(gs, "w:val") or 1
                gs = tc_pr.find(f"{_W}gridSpan") if tc_pr is not None else None
                span = _int_attr(gs, "w:val") or 1
                if col_idx < len(cols):
                    tc_w = sum(cols[col_idx:col_idx + span])

    if not tc_w:
        return None

    # 单元格左右内边距：优先 tcMar，其次 tblCellMar，默认 108+108 twips
    left_mar = right_mar = None
    if tc_pr is not None:
        tc_mar = tc_pr.find(f"{_W}tcMar")
        if tc_mar is not None:
            left_mar = _int_attr(tc_mar.find(f"{_W}left"), "w:w")
            if left_mar is None:
                left_mar = _int_attr(tc_mar.find(f"{_W}start"), "w:w")
            right_mar = _int_attr(tc_mar.find(f"{_W}right"), "w:w")
            if right_mar is None:
                right_mar = _int_attr(tc_mar.find(f"{_W}end"), "w:w")

    if left_mar is None or right_mar is None:
        tr = tc.getparent()
        tbl = tr.getparent() if tr is not None else None
        tbl_pr = tbl.find(f"{_W}tblPr") if tbl is not None else None
        tbl_mar = tbl_pr.find(f"{_W}tblCellMar") if tbl_pr is not None else None
        if tbl_mar is not None:
            if left_mar is None:
                left_mar = _int_attr(tbl_mar.find(f"{_W}left"), "w:w")
                if left_mar is None:
                    left_mar = _int_attr(tbl_mar.find(f"{_W}start"), "w:w")
            if right_mar is None:
                right_mar = _int_attr(tbl_mar.find(f"{_W}right"), "w:w")
                if right_mar is None:
                    right_mar = _int_attr(tbl_mar.find(f"{_W}end"), "w:w")

    left_mar = 108 if left_mar is None else left_mar
    right_mar = 108 if right_mar is None else right_mar
    return max(1000, tc_w - left_mar - right_mar)


def _body_width_twips(doc):
    try:
        sec = doc.sections[0]
        if sec.page_width and sec.left_margin is not None and sec.right_margin is not None:
            return int(round(sec.page_width.twips - sec.left_margin.twips - sec.right_margin.twips))
    except Exception:
        pass
    return 8304


def _para_text(p_el):
    return "".join(t.text or "" for t in p_el.iter(f"{_W}t"))


def _para_is_code(p_el):
    ppr = p_el.find(f"{_W}pPr")
    if ppr is not None:
        if ppr.find(f"{_W}pBdr") is not None and ppr.find(f"{_W}shd") is not None:
            return True
    runs = p_el.findall(f"{_W}r")
    if not runs:
        return False
    mono_hits = 0
    text_runs = 0
    for r in runs:
        if r.find(f"{_W}t") is None:
            continue
        text_runs += 1
        rpr = r.find(f"{_W}rPr")
        rf = rpr.find(f"{_W}rFonts") if rpr is not None else None
        if rf is not None:
            ascii_f = (rf.get(f"{_W}ascii") or "").strip().lower()
            if ascii_f in _MONO_FONTS:
                mono_hits += 1
    return text_runs > 0 and mono_hits == text_runs


def _p_border_signature(p_el):
    ppr = p_el.find(f"{_W}pPr")
    bdr = ppr.find(f"{_W}pBdr") if ppr is not None else None
    if bdr is None:
        return None
    sig = []
    for side in ("top", "left", "bottom", "right"):
        s_el = bdr.find(f"{_W}{side}")
        if s_el is None:
            sig.append((side, None))
        else:
            sig.append((
                side,
                s_el.get(f"{_W}val"),
                s_el.get(f"{_W}sz"),
                s_el.get(f"{_W}space"),
                s_el.get(f"{_W}color"),
            ))
    return tuple(sig)


def _para_font_summary(p_el):
    for r in p_el.findall(f"{_W}r"):
        rpr = r.find(f"{_W}rPr")
        if rpr is None:
            continue
        rf = rpr.find(f"{_W}rFonts")
        sz = rpr.find(f"{_W}sz")
        font = None
        if rf is not None:
            font = rf.get(f"{_W}eastAsia") or rf.get(f"{_W}ascii")
        size_pt = (_int_attr(sz, "w:val") / 2.0) if sz is not None and _int_attr(sz, "w:val") else None
        if font or size_pt:
            return font, size_pt
    return None, None


# ---------------------------------------------------------------- 模板探测

def inspect_template(docx_path):
    """扫描模板结构：版心、默认样式、正文段落（含自动编号与空槽）、表格单元格尺寸与内容。"""
    path = Path(docx_path)
    doc = Document(str(path))
    sec = doc.sections[0]
    body_w = _body_width_twips(doc)

    default_style_id = None
    for st in doc.styles:
        el = st._element
        if el.get(f"{_W}type") == "paragraph" and el.get(f"{_W}default") == "1":
            default_style_id = el.get(f"{_W}styleId")
            break

    body_paras = []
    for idx, p in enumerate(doc.paragraphs):
        p_el = p._p
        ppr = p_el.find(f"{_W}pPr")
        has_num = ppr is not None and ppr.find(f"{_W}numPr") is not None
        pstyle = ppr.find(f"{_W}pStyle").get(f"{_W}val") if (ppr is not None and ppr.find(f"{_W}pStyle") is not None) else None
        font, size_pt = _para_font_summary(p_el)
        txt = p.text
        body_paras.append({
            "index": idx,
            "blank": not txt.strip(),
            "style": pstyle,
            "auto_numbered": has_num,
            "font": font,
            "size_pt": size_pt,
            "preview": txt.strip()[:60],
        })

    tables = []
    for t_idx, tbl in enumerate(doc.tables):
        seen_tcs = set()
        cells = []
        for r_idx, row in enumerate(tbl.rows):
            for c_idx, cell in enumerate(row.cells):
                tc = cell._tc
                if tc in seen_tcs:
                    continue
                seen_tcs.add(tc)
                w_twips = _cell_inner_width_twips(tc) or body_w
                ps = tc.findall(f"{_W}p")
                blank_indices = [i for i, pe in enumerate(ps) if not _para_text(pe).strip()]
                previews = [_para_text(pe).strip()[:45] for pe in ps if _para_text(pe).strip()][:3]
                has_num_paras = [
                    i for i, pe in enumerate(ps)
                    if pe.find(f"{_W}pPr/{_W}numPr") is not None
                ]
                cells.append({
                    "row": r_idx,
                    "col": c_idx,
                    "width_twips": w_twips,
                    "width_cm": round(w_twips / 566.929133858, 2),
                    "max_code_units": calc_max_code_units(w_twips),
                    "para_count": len(ps),
                    "blank_para_indices": blank_indices,
                    "auto_numbered_indices": has_num_paras,
                    "previews": previews,
                })
        tables.append({
            "index": t_idx,
            "rows": len(tbl.rows),
            "cols": len(tbl.columns),
            "cells": cells,
        })

    return {
        "file": str(path),
        "page": {
            "width_cm": round(sec.page_width.cm, 2) if sec.page_width else None,
            "height_cm": round(sec.page_height.cm, 2) if sec.page_height else None,
            "left_margin_cm": round(sec.left_margin.cm, 2) if sec.left_margin else None,
            "right_margin_cm": round(sec.right_margin.cm, 2) if sec.right_margin else None,
            "body_width_twips": body_w,
            "body_width_cm": round(body_w / 566.929133858, 2),
            "max_code_units_8pt": calc_max_code_units(body_w),
            "default_paragraph_style_id": default_style_id,
        },
        "paragraphs": body_paras,
        "tables": tables,
    }


def format_inspect_report(info):
    p = info["page"]
    lines = [
        f"模板文件: {info['file']}",
        f"页面版心: {p['width_cm']}x{p['height_cm']} cm (左右边距 {p['left_margin_cm']}/{p['right_margin_cm']} cm)",
        f"正文可用宽: {p['body_width_twips']} twips ({p['body_width_cm']} cm), 8pt 代码建议 max_units={p['max_code_units_8pt']}",
        f"默认正文样式 styleId: {p['default_paragraph_style_id'] or '(未显式标记)'}",
        "",
        f"正文段落 ({len(info['paragraphs'])} 个):",
    ]
    for item in info["paragraphs"]:
        flags = []
        if item["auto_numbered"]:
            flags.append("自动编号")
        if item["style"]:
            flags.append(f"style={item['style']}")
        if item["font"] or item["size_pt"]:
            flags.append(f"{item['font'] or '?'}/{item['size_pt'] or '?'}pt")
        tag = f" [{' '.join(flags)}]" if flags else ""
        body = "(空段落占位)" if item["blank"] else item["preview"]
        lines.append(f"  P{item['index']:02d}{tag}: {body}")

    lines.append("")
    lines.append(f"表格 ({len(info['tables'])} 个):")
    for t in info["tables"]:
        lines.append(f"  Table {t['index']} ({t['rows']}x{t['cols']}):")
        for c in t["cells"]:
            text_part = " | ".join(c["previews"]) if c["previews"] else "(空白单元格)"
            extra = []
            if c["blank_para_indices"]:
                extra.append(f"空段={c['blank_para_indices']}")
            if c["auto_numbered_indices"]:
                extra.append(f"自动编号段={c['auto_numbered_indices']}")
            ex = f" ({', '.join(extra)})" if extra else ""
            lines.append(
                f"    [{c['row']},{c['col']}] 宽 {c['width_cm']}cm (twips={c['width_twips']}, "
                f"code≤{c['max_code_units']}): {text_part}{ex}"
            )
    return "\n".join(lines)


# ---------------------------------------------------------------- 自动体检

def _iter_block_containers(body):
    """遍历 body 及所有嵌套表格单元格容器，返回 (容器名, 容器元素, 可用宽 twips)。"""
    yield "body", body, None
    for t_idx, tc in enumerate(body.iter(f"{_W}tc")):
        yield f"cell#{t_idx}", tc, _cell_inner_width_twips(tc)


def validate_docx(docx_path, max_units=None):
    """按 OOXML 完整性 + 六条硬性要求自动体检生成好的 docx。

    返回 dict: {"ok": bool, "errors": [...], "warnings": [...], "stats": {...}}
    """
    path = Path(docx_path)
    errors = []
    warnings = []
    stats = {
        "omath_count": 0,
        "display_eq_count": 0,
        "code_lines": 0,
        "code_blocks": 0,
        "tables": 0,
        "images": 0,
    }

    # 1. ZIP 与全 XML 完整性检查
    if not path.exists():
        return {
            "ok": False,
            "errors": [{"rule": "IO", "location": str(path), "message": "文件不存在"}],
            "warnings": [],
            "stats": stats,
        }

    try:
        with zipfile.ZipFile(str(path), "r") as zf:
            names = zf.namelist()
            dups = [n for n, cnt in Counter(names).items() if cnt > 1]
            if dups:
                errors.append({
                    "rule": "XML",
                    "location": "zip",
                    "message": f"压缩包内存在重复部件: {', '.join(dups)}",
                })
            for name in names:
                if name.endswith(".xml") or name.endswith(".rels"):
                    try:
                        etree.fromstring(zf.read(name))
                    except etree.XMLSyntaxError as exc:
                        errors.append({
                            "rule": "XML",
                            "location": name,
                            "message": f"XML 解析失败: {exc}",
                        })
    except zipfile.BadZipFile as exc:
        return {
            "ok": False,
            "errors": [{"rule": "XML", "location": str(path), "message": f"不是有效的 docx/zip 文件: {exc}"}],
            "warnings": [],
            "stats": stats,
        }

    if errors:
        return {"ok": False, "errors": errors, "warnings": warnings, "stats": stats}

    doc = Document(str(path))
    body = doc.element.body
    body_w = _body_width_twips(doc)

    # 2. OOXML 结构红线：tc 尾段必须是 w:p；trPr 必须是 tr 首个子元素；m:r 子元素顺序
    for idx, tc in enumerate(body.iter(f"{_W}tc")):
        block_children = [
            ch for ch in tc
            if ch.tag in (f"{_W}p", f"{_W}tbl", f"{_W}sdt")
        ]
        if not block_children or block_children[-1].tag != f"{_W}p":
            errors.append({
                "rule": "XML",
                "location": f"cell#{idx}",
                "message": "表格单元格 <w:tc> 未以 <w:p> 结尾，Word 打开会报文件损坏（可在末尾补 spacer() 或升级 insert_after）",
            })

    for idx, tr in enumerate(body.iter(f"{_W}tr")):
        tr_pr = tr.find(f"{_W}trPr")
        if tr_pr is not None and tr.index(tr_pr) != 0:
            errors.append({
                "rule": "XML",
                "location": f"row#{idx}",
                "message": "<w:trPr> 不是 <w:tr> 的第一个子元素",
            })

    for idx, mr_el in enumerate(body.iter(f"{_M}r")):
        tags = [ch.tag for ch in mr_el]
        order = {f"{_M}rPr": 0, f"{_W}rPr": 1, f"{_M}t": 2}
        ranks = [order[t] for t in tags if t in order]
        if ranks != sorted(ranks):
            errors.append({
                "rule": "R3",
                "location": f"m:r#{idx}",
                "message": f"OMML <m:r> 子元素顺序错误（应为 m:rPr -> w:rPr -> m:t）: {[etree.QName(t).localname for t in tags]}",
            })

    stats["tables"] = len(list(body.iter(f"{_W}tbl")))
    stats["images"] = len(list(body.iter(f"{_W}drawing"))) + len(list(body.iter(f"{_W}pict")))

    # 3. 逐容器扫描六条硬性要求
    eq_numbers = []
    for cname, container, c_width in _iter_block_containers(body):
        eff_w = c_width or body_w
        eff_max_units = max_units if max_units is not None else calc_max_code_units(eff_w)
        children = list(container)

        in_code = False
        cur_code_len = 0
        prev_code_bdr = None

        for idx, ch in enumerate(children):
            if ch.tag != f"{_W}p":
                if in_code:
                    if cur_code_len > 160:
                        warnings.append({
                            "rule": "R6",
                            "location": f"{cname}:elem#{idx}",
                            "message": f"连续代码块长达 {cur_code_len} 行，请确认是否已剔除绘图/样板代码只保留核心代码",
                        })
                    in_code = False
                    cur_code_len = 0
                    prev_code_bdr = None
                continue

            loc = f"{cname}:p#{idx}"
            txt = _para_text(ch)
            stripped = txt.strip()
            omaths = list(ch.iter(f"{_M}oMath"))
            is_code = _para_is_code(ch)

            # 代码块统计、宽度与并框一致性
            if is_code:
                if not in_code:
                    stats["code_blocks"] += 1
                    in_code = True
                    cur_code_len = 0
                    prev_code_bdr = None
                stats["code_lines"] += 1
                cur_code_len += 1

                w_units = display_width(txt)
                if w_units > eff_max_units:
                    warnings.append({
                        "rule": "R4",
                        "location": loc,
                        "message": f"代码行超宽（{w_units} > {eff_max_units} 半角当量），Word 中会折行: {stripped[:40]}",
                    })

                bdr_sig = _p_border_signature(ch)
                if prev_code_bdr is not None and bdr_sig != prev_code_bdr:
                    warnings.append({
                        "rule": "R4",
                        "location": loc,
                        "message": "相邻代码段边框参数不一致，Word 无法自动合并为整框",
                    })
                prev_code_bdr = bdr_sig
                continue
            else:
                if in_code:
                    if cur_code_len > 160:
                        warnings.append({
                            "rule": "R6",
                            "location": loc,
                            "message": f"连续代码块长达 {cur_code_len} 行，请确认是否已剔除绘图/样板代码只保留核心代码",
                        })
                    in_code = False
                    cur_code_len = 0
                    prev_code_bdr = None

            # 公式段检查（第 3 条）
            if omaths:
                stats["omath_count"] += len(omaths)
                ppr = ch.find(f"{_W}pPr")
                sp = ppr.find(f"{_W}spacing") if ppr is not None else None
                non_num_text = _EQ_NUM_TAIL_RE.sub("", stripped).strip()
                is_display = (ch.find(f".//{_W}tab") is not None) or (non_num_text == "")
                if sp is not None and sp.get(f"{_W}lineRule") == "exact":
                    has_tall = any(
                        ch.find(f".//{_M}{tag}") is not None
                        for tag in ("f", "nary", "rad", "m", "limLow", "limUpp")
                    )
                    if has_tall or is_display:
                        errors.append({
                            "rule": "R3",
                            "location": loc,
                            "message": "含公式/分式/求和的段落使用了 exact 固定行距，会裁切公式上下半截，应改为 auto",
                        })
                m_num = _EQ_NUM_TAIL_RE.search(stripped)
                if m_num and is_display:
                    stats["display_eq_count"] += 1
                    eq_numbers.append((m_num.group(1), loc))

            if not stripped:
                continue

            # 第 1 条：重复编号检查
            ppr = ch.find(f"{_W}pPr")
            has_num_pr = ppr is not None and ppr.find(f"{_W}numPr") is not None
            if _DUP_HEADING_RE.search(stripped):
                errors.append({
                    "rule": "R1",
                    "location": loc,
                    "message": f"检测到重复标题编号: {stripped[:30]}",
                })
            elif has_num_pr and _CN_PREFIX_RE.match(stripped):
                warnings.append({
                    "rule": "R1",
                    "location": loc,
                    "message": f"段落已有自动编号 (w:numPr)，文字开头又写了手动编号: {stripped[:30]}",
                })

            # 第 2 条：AI 味检测
            for label, pat in _AI_CLICHE_PATTERNS:
                hit = pat.search(stripped)
                if hit:
                    warnings.append({
                        "rule": "R2",
                        "location": loc,
                        "message": f"疑似 AI 味（{label}）“{hit.group()}”: {stripped[:45]}",
                    })

            # 第 3 条：疑似纯文字假公式
            if not omaths and len(stripped) <= 70:
                if _PLAIN_MATH_RE.search(stripped) and ("=" in stripped or _EQ_NUM_TAIL_RE.search(stripped)):
                    warnings.append({
                        "rule": "R3",
                        "location": loc,
                        "message": f"疑似纯文字公式而非公式编辑器对象: {stripped[:50]}",
                    })

            # 第 5 条：疑似直接粘贴终端输出
            for label, pat in _TERMINAL_PATTERNS:
                if pat.search(txt):
                    warnings.append({
                        "rule": "R5",
                        "location": loc,
                        "message": f"疑似直接粘贴了原始终端输出（{label}），应拆成三线表: {stripped[:45]}",
                    })
                    break

            # 第 5 条：表题位置与 keepNext 检查
            nxt = children[idx + 1] if idx + 1 < len(children) else None
            prv = children[idx - 1] if idx > 0 else None
            has_keep_next = ppr is not None and ppr.find(f"{_W}keepNext") is not None

            if _TABLE_CAP_RE.match(stripped):
                if nxt is not None and nxt.tag == f"{_W}tbl":
                    if not has_keep_next:
                        warnings.append({
                            "rule": "R5",
                            "location": loc,
                            "message": f"表题未设置 keepNext，可能与下方表格被分页拆开: {stripped[:30]}",
                        })
                elif prv is not None and prv.tag == f"{_W}tbl":
                    warnings.append({
                        "rule": "R5",
                        "location": loc,
                        "message": f"表题放到了表格下方（中文规范要求表题在表格上方）: {stripped[:30]}",
                    })

            # 图片与下方图注的 keepNext 检查
            has_img = (ch.find(f".//{_W}drawing") is not None) or (ch.find(f".//{_W}pict") is not None)
            if has_img and nxt is not None and nxt.tag == f"{_W}p":
                if _FIG_CAP_RE.match(_para_text(nxt).strip()) and not has_keep_next:
                    warnings.append({
                        "rule": "R5",
                        "location": loc,
                        "message": "插图段落未设置 keepNext，可能与下方图注被分页拆开",
                    })

            # 第 6 条：“完整代码见下”检查
            if _FULL_CODE_RE.search(stripped):
                warnings.append({
                    "rule": "R6",
                    "location": loc,
                    "message": f"引导句写了“完整代码见下”，建议改为“核心代码见下”并说明省略部分: {stripped[:45]}",
                })

        if in_code and cur_code_len > 160:
            warnings.append({
                "rule": "R6",
                "location": f"{cname}:end",
                "message": f"连续代码块长达 {cur_code_len} 行，请确认是否已剔除绘图/样板代码只保留核心代码",
            })

    # 检查纯整数公式编号连续性
    int_eqs = [(int(n), loc) for n, loc in eq_numbers if n.isdigit()]
    if int_eqs:
        nums = [n for n, _ in int_eqs]
        expected = list(range(1, len(nums) + 1))
        if nums != expected:
            warnings.append({
                "rule": "R3",
                "location": "document",
                "message": f"独立公式编号不连续或存在重复: 实际 {nums}，期望 {expected}",
            })

    return {
        "ok": len(errors) == 0,
        "errors": errors,
        "warnings": warnings,
        "stats": stats,
    }


def format_check_report(result):
    s = result["stats"]
    status = "PASS" if result["ok"] else "FAIL"
    lines = [
        f"体检结果: {status} | 错误 {len(result['errors'])} 条 | 警告 {len(result['warnings'])} 条",
        (
            f"文档统计: OMML 公式 {s['omath_count']} 个（独立编号 {s['display_eq_count']}）| "
            f"代码块 {s['code_blocks']} 段（共 {s['code_lines']} 行）| "
            f"表格 {s['tables']} 个 | 图片 {s['images']} 张"
        ),
    ]
    if result["errors"]:
        lines.append("\n[错误 - 必须修复]")
        for item in result["errors"]:
            lines.append(f"  - [{item['rule']}] ({item['location']}) {item['message']}")
    if result["warnings"]:
        lines.append("\n[警告 - 建议核查]")
        for item in result["warnings"]:
            lines.append(f"  - [{item['rule']}] ({item['location']}) {item['message']}")
    return "\n".join(lines)
