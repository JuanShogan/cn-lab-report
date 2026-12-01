# -*- coding: utf-8 -*-
"""零依赖轻量化 LaTeX -> OMML 转换器。

覆盖中文理工科实验报告 95% 的常见公式：
  - 分式 \\frac{a}{b}、根式 \\sqrt[n]{x}
  - 上下标 x^2, x_i, x_i^2, x_{i,j}^{(k)}
  - 求和/连乘/积分 \\sum, \\prod, \\int（支持上下限或省略其中一侧）
  - 重音 \\hat, \\bar, \\vec, \\tilde, \\dot, \\overline
  - 正体函数与下标极限 \\min, \\max, \\lim, \\arg\\min, \\exp, \\log, \\ln, \\sin, \\cos, \\sign...
  - 加粗/正体/文本 \\mathbf, \\boldsymbol, \\mathrm, \\text（保留内部空格）
  - 自适应括号 \\left( ... \\right), \\left\\| ... \\right\\|
  - 矩阵与分段函数 \\begin{pmatrix|bmatrix|vmatrix|matrix|cases} ... \\end{...}
  - 希腊字母与常见数学运算符

遇到极其复杂的宏时，可直接用 docx_helpers 里的底层原语 (mr/frac/nsum/...) 手拼。
"""

import re
from xml.sax.saxutils import escape

# ---------------------------------------------------------------- OMML 原语

BODY_SZ = 24  # 半磅: 12pt(小四)

NS_MATH = (
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
)


class MATH(str):
    """标记: 这段是 OMML, 插入段落时不能当普通文字转义。"""


def _attr(val):
    return escape(str(val), {'"': "&quot;", "'": "&apos;"})


def _math_rpr(sz=BODY_SZ, upright=False, bold=False):
    # ECMA-376 §22.1.2.98: Cambria Math 必须用 m:sty 控制正斜与加粗
    if bold and upright:
        sty = "b"
    elif bold:
        sty = "bi"
    elif upright:
        sty = "p"
    else:
        sty = None
    m = f'<m:rPr><m:sty m:val="{sty}"/></m:rPr>' if sty else ""
    b = "<w:b/><w:bCs/>" if bold else ""
    return (
        m
        + '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" '
        f'w:eastAsia="宋体" w:cs="Cambria Math"/>{b}'
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
    )


def mr(text, upright=False, sz=BODY_SZ, bold=False):
    """公式里的文本 run。upright=True 用于 min/exp/sign；bold=True 用于向量/矩阵。"""
    return (
        f'<m:r>{_math_rpr(sz=sz, upright=upright, bold=bold)}'
        f'<m:t xml:space="preserve">{escape(str(text))}</m:t></m:r>'
    )


def frac(num, den):
    return f"<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"


def sup(base, s):
    return f"<m:sSup><m:e>{base}</m:e><m:sup>{s}</m:sup></m:sSup>"


def sub(base, s):
    return f"<m:sSub><m:e>{base}</m:e><m:sub>{s}</m:sub></m:sSub>"


def subsup(base, sb, sp):
    return f"<m:sSubSup><m:e>{base}</m:e><m:sub>{sb}</m:sub><m:sup>{sp}</m:sup></m:sSubSup>"


def sqrt(expr, deg=None):
    """平方根或 n 次根式。deg=None 时隐藏根指数占位框。"""
    if deg:
        return (
            '<m:rad><m:radPr><m:degHide m:val="0"/></m:radPr>'
            f"<m:deg>{deg}</m:deg><m:e>{expr}</m:e></m:rad>"
        )
    return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{expr}</m:e></m:rad>'


def accent(base, char="\u0302"):
    """数学重音: hat(\u0302) / bar(\u0304) / tilde(\u0303) / vec(\u20d7) / dot(\u0307)。"""
    return f'<m:acc><m:accPr><m:chr m:val="{_attr(char)}"/></m:accPr><m:e>{base}</m:e></m:acc>'


def hat(base):
    return accent(base, "\u0302")


def bar(base):
    return accent(base, "\u0304")


def vec(base):
    return accent(base, "\u20d7")


def nary(op, sb="", sp="", body="", lim_loc="undOvr"):
    """通用大型运算符（求和/连乘/积分），空上下限自动隐藏避免出现虚线框。"""
    sub_hide = "0" if sb else "1"
    sup_hide = "0" if sp else "1"
    return (
        f'<m:nary><m:naryPr><m:chr m:val="{_attr(op)}"/>'
        f'<m:limLoc m:val="{_attr(lim_loc)}"/>'
        f'<m:subHide m:val="{sub_hide}"/><m:supHide m:val="{sup_hide}"/>'
        f"</m:naryPr><m:sub>{sb}</m:sub><m:sup>{sp}</m:sup><m:e>{body}</m:e></m:nary>"
    )


def nsum(sb, sp, body):
    """求和号，上下限写在符号正上下。"""
    return nary("\u2211", sb=sb, sp=sp, body=body, lim_loc="undOvr")


def nprod(sb, sp, body):
    """连乘号，上下限写在符号正上下。"""
    return nary("\u220f", sb=sb, sp=sp, body=body, lim_loc="undOvr")


def nint(sb, sp, body):
    """积分号，上下限写在符号右上/右下。"""
    return nary("\u222b", sb=sb, sp=sp, body=body, lim_loc="subSup")


def delim(inner, beg="(", end=")"):
    return (
        f'<m:d><m:dPr><m:begChr m:val="{_attr(beg)}"/>'
        f'<m:endChr m:val="{_attr(end)}"/></m:dPr><m:e>{inner}</m:e></m:d>'
    )


def limlow(base, lim):
    """min / argmin / lim 下方挂条件。"""
    return f"<m:limLow><m:e>{base}</m:e><m:lim>{lim}</m:lim></m:limLow>"


def limupp(base, lim):
    """上方挂注释或条件。"""
    return f"<m:limUpp><m:e>{base}</m:e><m:lim>{lim}</m:lim></m:limUpp>"


def matrix(rows):
    """OMML 矩阵。rows 为二维列表，每个元素是 OMML 片段字符串。"""
    if not rows:
        raise ValueError("matrix rows 不能为空")
    ncols = max(len(r) for r in rows)
    mcs = "".join(
        '<m:mc><m:mcPr><m:count m:val="1"/><m:mcJc m:val="center"/></m:mcPr></m:mc>'
        for _ in range(ncols)
    )
    mrs = []
    for row in rows:
        cells = "".join(f"<m:e>{cell}</m:e>" for cell in row)
        if len(row) < ncols:
            cells += "<m:e/>" * (ncols - len(row))
        mrs.append(f"<m:mr>{cells}</m:mr>")
    return f"<m:m><m:mPr><m:mcs>{mcs}</m:mcs></m:mPr>{''.join(mrs)}</m:m>"


def cases(rows):
    """分段函数（左大括号包矩阵）。rows 每行可为 1~2 列 OMML 片段。"""
    if not rows:
        raise ValueError("cases rows 不能为空")
    norm_rows = [[r] if isinstance(r, str) else list(r) for r in rows]
    ncols = max(len(r) for r in norm_rows)
    mcs = "".join(
        '<m:mc><m:mcPr><m:count m:val="1"/><m:mcJc m:val="left"/></m:mcPr></m:mc>'
        for _ in range(ncols)
    )
    mrs = []
    for row in norm_rows:
        cells = "".join(f"<m:e>{cell}</m:e>" for cell in row)
        if len(row) < ncols:
            cells += "<m:e/>" * (ncols - len(row))
        mrs.append(f"<m:mr>{cells}</m:mr>")
    m = f"<m:m><m:mPr><m:mcs>{mcs}</m:mcs></m:mPr>{''.join(mrs)}</m:m>"
    return delim(m, beg="{", end="")


def omath(*parts):
    return MATH(f"<m:oMath {NS_MATH}>{''.join(parts)}</m:oMath>")


# ---------------------------------------------------------------- LaTeX 解析器

_SYMBOLS = {
    # 希腊字母（小写）
    "alpha": "\u03b1", "beta": "\u03b2", "gamma": "\u03b3", "delta": "\u03b4",
    "epsilon": "\u03f5", "varepsilon": "\u03b5", "zeta": "\u03b6", "eta": "\u03b7",
    "theta": "\u03b8", "vartheta": "\u03d1", "iota": "\u03b9", "kappa": "\u03ba",
    "lambda": "\u03bb", "mu": "\u03bc", "nu": "\u03bd", "xi": "\u03be",
    "pi": "\u03c0", "rho": "\u03c1", "sigma": "\u03c3", "tau": "\u03c4",
    "upsilon": "\u03c5", "phi": "\u03d5", "varphi": "\u03c6", "chi": "\u03c7",
    "psi": "\u03c8", "omega": "\u03c9",
    # 希腊字母（大写）
    "Gamma": "\u0393", "Delta": "\u0394", "Theta": "\u0398", "Lambda": "\u039b",
    "Xi": "\u039e", "Pi": "\u03a0", "Sigma": "\u03a3", "Phi": "\u03a6",
    "Psi": "\u03a8", "Omega": "\u03a9",
    # 运算与关系符
    "cdot": "\u00b7", "times": "\u00d7", "div": "\u00f7", "pm": "\u00b1",
    "mp": "\u2213", "circ": "\u2218", "ast": "\u2217", "oplus": "\u2295",
    "otimes": "\u2297", "le": "\u2264", "leq": "\u2264", "ge": "\u2265",
    "geq": "\u2265", "ne": "\u2260", "neq": "\u2260", "approx": "\u2248",
    "equiv": "\u2261", "sim": "\u223c", "propto": "\u221d", "in": "\u2208",
    "notin": "\u2209", "subset": "\u2282", "subseteq": "\u2286", "cup": "\u222a",
    "cap": "\u2229", "infty": "\u221e", "partial": "\u2202", "nabla": "\u2207",
    "forall": "\u2200", "exists": "\u2203", "to": "\u2192", "rightarrow": "\u2192",
    "leftarrow": "\u2190", "Rightarrow": "\u21d2", "Leftarrow": "\u21d0",
    "Leftrightarrow": "\u21d4", "iff": "\u21d4", "mapsto": "\u21a6",
    "dots": "\u2026", "ldots": "\u2026", "cdots": "\u22ef", "vdots": "\u22ee",
    "ddots": "\u22f1", "perp": "\u22a5", "parallel": "\u2225", "angle": "\u2220",
    "degree": "\u00b0", "ell": "\u2113", "top": "\u22a4", "bot": "\u22a5",
    "dagger": "\u2020", "star": "\u22c6", "bullet": "\u2022", "prime": "\u2032",
    "setminus": "\u2216", "emptyset": "\u2205", "varnothing": "\u2205",
    "land": "\u2227", "wedge": "\u2227", "lor": "\u2228", "vee": "\u2228",
    "neg": "\u00ac", "lnot": "\u00ac", "ll": "\u226a", "gg": "\u226b",
    "simeq": "\u2243", "cong": "\u2245", "supset": "\u2283", "supseteq": "\u2287",
    "mid": "|", "colon": ":",
    # 括号/转义符
    "{": "{", "}": "}", "|": "\u2016", ",": "\u2009", ";": " ", " ": " ",
    "quad": "  ", "qquad": "    ", "%": "%", "_": "_", "&": "&", "#": "#",
    "langle": "\u27e8", "rangle": "\u27e9", "lfloor": "\u230a", "rfloor": "\u230b",
    "lceil": "\u2308", "rceil": "\u2309", "lvert": "|", "rvert": "|",
    "lVert": "\u2016", "rVert": "\u2016",
}

_FUNCTIONS = {
    "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
    "sinh", "cosh", "tanh", "exp", "log", "ln", "lg", "det", "dim", "gcd",
    "hom", "ker", "Pr", "rank", "tr", "sign", "sgn", "softmax", "ReLU",
    "min", "max", "sup", "inf", "lim", "arg", "argmin", "argmax", "mod",
}

_LIM_FUNCTIONS = {"min", "max", "sup", "inf", "lim", "argmin", "argmax"}

_ACCENTS = {
    "hat": "\u0302",
    "widehat": "\u0302",
    "bar": "\u0304",
    "overline": "\u0304",
    "tilde": "\u0303",
    "widetilde": "\u0303",
    "vec": "\u20d7",
    "dot": "\u0307",
    "ddot": "\u0308",
}

_NARY_OPS = {
    "sum": ("\u2211", "undOvr"),
    "prod": ("\u220f", "undOvr"),
    "int": ("\u222b", "subSup"),
    "iint": ("\u222c", "subSup"),
    "oint": ("\u222e", "subSup"),
    "bigcup": ("\u22c3", "undOvr"),
    "bigcap": ("\u22c2", "undOvr"),
}

_MATRIX_DELIMS = {
    "matrix": (None, None),
    "pmatrix": ("(", ")"),
    "bmatrix": ("[", "]"),
    "Bmatrix": ("{", "}"),
    "vmatrix": ("|", "|"),
    "Vmatrix": ("\u2016", "\u2016"),
}

_NARY_BREAK_CHARS = {"+", "-", "=", ",", ";", "<", ">", ")", "]"}
_NARY_BREAK_CMDS = {
    "right", "end", "\\", "le", "leq", "ge", "geq", "ne", "neq", "approx",
    "equiv", "to", "rightarrow", "Rightarrow", "iff",
}

_TOKEN_RE = re.compile(
    r'\s+'
    r'|(?P<cmd>\\(?:[A-Za-z]+|[^A-Za-z\s]))'
    r'|(?P<sym>[{}\[\]^_&])'
    r'|(?P<num>\d+(?:\.\d+)?)'
    r'|(?P<ch>.)'
)


def _tokenize_latex(expr):
    """返回 [(kind, val, start, end), ...]，保留源码位置以便 \\text 还原空格。"""
    tokens = []
    for m in _TOKEN_RE.finditer(expr):
        if m.lastgroup is None:
            continue
        if m.lastgroup == "cmd":
            tokens.append(("CMD", m.group("cmd")[1:], m.start(), m.end()))
        else:
            tokens.append((m.lastgroup.upper(), m.group(), m.start(), m.end()))
    return tokens


class _LatexParser:
    def __init__(self, expr, tokens, sz=BODY_SZ):
        self.expr = expr
        self.tokens = tokens
        self.pos = 0
        self.sz = sz

    def peek(self, offset=0):
        idx = self.pos + offset
        if 0 <= idx < len(self.tokens):
            k, v, _, _ = self.tokens[idx]
            return (k, v)
        return None

    def peek_full(self, offset=0):
        idx = self.pos + offset
        return self.tokens[idx] if 0 <= idx < len(self.tokens) else None

    def pop(self):
        tok = self.tokens[self.pos]
        self.pos += 1
        return tok

    def _mr(self, text, upright=False, bold=False):
        return mr(text, upright=upright, sz=self.sz, bold=bold)

    def parse_seq(self, stop_tokens=(), upright=False, bold=False):
        parts = []
        while self.pos < len(self.tokens):
            tok = self.peek()
            if tok in stop_tokens:
                break
            parts.append(self.parse_item(upright=upright, bold=bold))
        return "".join(parts)

    def parse_group(self, upright=False, bold=False):
        tok = self.peek()
        if tok is None:
            return ""
        if tok == ("SYM", "{"):
            self.pop()
            content = self.parse_seq(stop_tokens={("SYM", "}")}, upright=upright, bold=bold)
            if self.peek() == ("SYM", "}"):
                self.pop()
            return content
        return self.parse_atom(upright=upright, bold=bold)

    def parse_optional_bracket(self):
        if self.peek() != ("SYM", "["):
            return None
        self.pop()
        content = self.parse_seq(stop_tokens={("SYM", "]")})
        if self.peek() == ("SYM", "]"):
            self.pop()
        return content

    def parse_raw_group_text(self):
        """读取花括号内的原文文本，完整保留内部空格。"""
        full = self.peek_full()
        if full is None:
            return ""
        if (full[0], full[1]) != ("SYM", "{"):
            self.pop()
            return full[1]
        _, _, _, open_end = self.pop()
        depth = 1
        close_start = open_end
        while self.pos < len(self.tokens) and depth > 0:
            kind, val, s, _ = self.pop()
            if (kind, val) == ("SYM", "{"):
                depth += 1
            elif (kind, val) == ("SYM", "}"):
                depth -= 1
                if depth == 0:
                    close_start = s
                    break
        return self.expr[open_end:close_start]

    def _read_scripts(self):
        sb, sp = None, None
        while self.peek() in (("SYM", "_"), ("SYM", "^")):
            op = self.pop()[1]
            arg = self.parse_group()
            if op == "_":
                sb = arg
            else:
                sp = arg
        return sb, sp

    def _parse_nary_body(self, upright=False, bold=False):
        parts = []
        paren_depth = 0
        while self.pos < len(self.tokens):
            tok = self.peek()
            if tok is None:
                break
            kind, val = tok
            if paren_depth == 0:
                if tok in (("SYM", "}"), ("SYM", "]"), ("SYM", "&")):
                    break
                if kind == "CMD" and val in _NARY_BREAK_CMDS:
                    break
                if kind == "CH" and val in _NARY_BREAK_CHARS:
                    break
            if kind == "CH" and val == "(":
                paren_depth += 1
            elif kind == "CH" and val == ")" and paren_depth > 0:
                paren_depth -= 1
            parts.append(self.parse_item(upright=upright, bold=bold))
        return "".join(parts)

    def parse_item(self, upright=False, bold=False):
        tok = self.peek()
        # 大型运算符（\sum, \prod, \int）
        if tok and tok[0] == "CMD" and tok[1] in _NARY_OPS:
            op_name = self.pop()[1]
            op_char, lim_loc = _NARY_OPS[op_name]
            sb, sp = self._read_scripts()
            body = self._parse_nary_body(upright=upright, bold=bold)
            return nary(op_char, sb=sb or "", sp=sp or "", body=body, lim_loc=lim_loc)

        # \arg\min_{...} / \arg\max_{...}
        if tok == ("CMD", "arg") and self.peek(1) in (("CMD", "min"), ("CMD", "max")):
            self.pop()
            fn = "arg " + self.pop()[1]
            base = self._mr(fn, upright=True, bold=bold)
            sb, sp = self._read_scripts()
            if sb and not sp:
                return limlow(base, sb)
            if sb and sp:
                return subsup(base, sb, sp)
            if sp:
                return sup(base, sp)
            return base

        # 下挂极限函数（如 \min_{w,b}, \lim_{n \to \infty}）
        if tok and tok[0] == "CMD" and tok[1] in _LIM_FUNCTIONS:
            fn = self.pop()[1]
            base = self._mr(fn, upright=True, bold=bold)
            sb, sp = self._read_scripts()
            if sb and not sp:
                return limlow(base, sb)
            if sb and sp:
                return subsup(base, sb, sp)
            if sp:
                return sup(base, sp)
            return base

        atom = self.parse_atom(upright=upright, bold=bold)
        sb, sp = self._read_scripts()
        if sb is not None and sp is not None:
            return subsup(atom, sb, sp)
        if sb is not None:
            return sub(atom, sb)
        if sp is not None:
            return sup(atom, sp)
        return atom

    def _read_delim_char(self):
        tok = self.peek()
        if tok is None:
            return ""
        kind, val, _, _ = self.pop()
        if kind == "CMD":
            return _SYMBOLS.get(val, val)
        if val == ".":
            return ""
        return val

    def _parse_environment(self, env):
        rows = []
        cur_row = []
        while self.pos < len(self.tokens):
            cell = self.parse_seq(stop_tokens={("SYM", "&"), ("CMD", "\\"), ("CMD", "end")})
            cur_row.append(cell)
            nxt = self.peek()
            if nxt == ("SYM", "&"):
                self.pop()
            elif nxt == ("CMD", "\\"):
                self.pop()
                rows.append(cur_row)
                cur_row = []
            elif nxt == ("CMD", "end"):
                self.pop()
                end_name = self.parse_raw_group_text().strip()
                if end_name != env:
                    raise ValueError(f"LaTeX 环境不匹配: \\begin{{{env}}} vs \\end{{{end_name}}}")
                if any(c != "" for c in cur_row):
                    rows.append(cur_row)
                break
            else:
                raise ValueError(f"LaTeX 环境未闭合: \\begin{{{env}}}")

        if env == "cases":
            return cases(rows)
        if env in _MATRIX_DELIMS:
            beg, end = _MATRIX_DELIMS[env]
            m = matrix(rows)
            return delim(m, beg=beg, end=end) if beg is not None else m
        raise ValueError(f"暂不支持的 LaTeX 环境: {env}")

    def parse_atom(self, upright=False, bold=False):
        tok = self.peek()
        if tok is None:
            return ""
        kind, val = tok

        if (kind, val) == ("SYM", "{"):
            return self.parse_group(upright=upright, bold=bold)

        if kind == "NUM":
            self.pop()
            return self._mr(val, upright=True, bold=bold)

        if kind == "CH":
            self.pop()
            is_letter = val.isascii() and val.isalpha()
            return self._mr(val, upright=(upright or not is_letter), bold=bold)

        if kind == "SYM":
            self.pop()
            return self._mr(val, upright=True, bold=bold)

        # kind == "CMD"
        self.pop()
        if val in ("frac", "dfrac", "tfrac"):
            num = self.parse_group()
            den = self.parse_group()
            return frac(num, den)
        if val == "sqrt":
            deg = self.parse_optional_bracket()
            inner = self.parse_group()
            return sqrt(inner, deg=deg)
        if val in _ACCENTS:
            inner = self.parse_group()
            return accent(inner, _ACCENTS[val])
        if val in ("mathbf", "bf", "symbf"):
            return self.parse_group(upright=True, bold=True)
        if val in ("boldsymbol", "bm"):
            return self.parse_group(upright=False, bold=True)
        if val in ("mathrm", "operatorname"):
            return self.parse_group(upright=True, bold=bold)
        if val in ("text", "textrm", "mbox"):
            txt = self.parse_raw_group_text()
            return self._mr(txt, upright=True, bold=bold)
        if val == "mathbb":
            txt = self.parse_raw_group_text()
            bb = {
                "R": "\u211d", "N": "\u2115", "Z": "\u2124",
                "Q": "\u211a", "C": "\u2102", "E": "\U0001d53c",
            }
            mapped = "".join(bb.get(ch, ch) for ch in txt)
            return self._mr(mapped, upright=True, bold=bold)
        if val == "mathcal":
            txt = self.parse_raw_group_text()
            cal = {
                "D": "\U0001d49f", "F": "\U0001d4a1", "H": "\u210b",
                "L": "\u2112", "N": "\U0001d4a9", "O": "\U0001d4aa",
                "P": "\U0001d4ab", "R": "\u211b", "S": "\U0001d4ae",
                "X": "\U0001d4b3", "Y": "\U0001d4b4",
            }
            mapped = "".join(cal.get(ch, ch) for ch in txt)
            return self._mr(mapped, upright=True, bold=bold)
        if val == "left":
            beg = self._read_delim_char()
            inner = self.parse_seq(stop_tokens={("CMD", "right")}, upright=upright, bold=bold)
            if self.peek() != ("CMD", "right"):
                raise ValueError("LaTeX \\left 缺少对应的 \\right")
            self.pop()
            end = self._read_delim_char()
            return delim(inner, beg=beg, end=end)
        if val == "begin":
            env = self.parse_raw_group_text().strip()
            return self._parse_environment(env)
        if val in _FUNCTIONS:
            return self._mr(val, upright=True, bold=bold)
        if val in _SYMBOLS:
            sym = _SYMBOLS[val]
            is_lower_greek = "\u03b1" <= sym <= "\u03c9" or sym in ("\u03f5", "\u03d1", "\u03d5")
            return self._mr(sym, upright=(upright or not is_lower_greek), bold=bold)
        if val in ("big", "Big", "bigg", "Bigg", "displaystyle", "limits", "nolimits"):
            return ""
        raise ValueError(f"暂不支持的 LaTeX 命令: \\{val}（可用 mr/frac 等 OMML 原语手拼）")


def latex_to_omml(expr, sz=BODY_SZ):
    """将常见 LaTeX 公式字符串转为原生 OMML MATH 对象。

    会自动去掉外层包裹的 `$...$`、`$$...$$`、`\\(...\\)` 或 `\\[...\\]`。
    """
    s = expr.strip()
    if s.startswith("$$") and s.endswith("$$") and len(s) >= 4:
        s = s[2:-2].strip()
    elif s.startswith("$") and s.endswith("$") and len(s) >= 2:
        s = s[1:-1].strip()
    elif (s.startswith(r"\(") and s.endswith(r"\)")) or (s.startswith(r"\[") and s.endswith(r"\]")):
        s = s[2:-2].strip()
    tokens = _tokenize_latex(s)
    parser = _LatexParser(s, tokens, sz=sz)
    inner = parser.parse_seq()
    if parser.pos < len(tokens):
        raise ValueError(f"LaTeX 解析未完整消费，剩余 token: {tokens[parser.pos:]}")
    return omath(inner)
