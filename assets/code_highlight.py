# -*- coding: utf-8 -*-
"""零依赖多语言词法着色器。

按词法状态逐 token 扫描，字符串里的 `#` / `//` / `/*` / `--` 不会被误染成注释。
Python 使用标准库 tokenize（兼容 Python 3.12+ PEP 701 f-string token）；
其他常见实验课语言（C/C++、Java、JS/TS、SQL、MATLAB、Bash）使用单遍正则词法器。
"""

import io
import keyword
import re
import tokenize
import unicodedata

COLORS = {
    "tx": "24292F",   # 普通文本
    "kw": "0000C0",   # 关键字
    "bi": "0B6E99",   # 内置函数 / 常用类型
    "st": "A31515",   # 字符串
    "cm": "2E7D32",   # 注释
    "nu": "098658",   # 数字
    "pp": "795E26",   # 预处理 / 装饰器
}

_PY_KEYWORDS_EXTRA = {"True", "False", "None", "self", "cls", "__file__", "__name__"}
_PY_BUILTINS = {
    "abs", "all", "any", "bool", "bytes", "callable", "chr", "dict", "dir",
    "divmod", "enumerate", "filter", "float", "format", "frozenset", "getattr",
    "hasattr", "hash", "hex", "id", "input", "int", "isinstance", "issubclass",
    "iter", "len", "list", "map", "max", "min", "next", "object", "open", "ord",
    "pow", "print", "property", "range", "repr", "reversed", "round", "set",
    "setattr", "slice", "sorted", "staticmethod", "classmethod", "str", "sum",
    "super", "tuple", "type", "vars", "zip",
}

_FSTRING_TOKENS = tuple(
    getattr(tokenize, name)
    for name in ("FSTRING_START", "FSTRING_MIDDLE", "FSTRING_END")
    if hasattr(tokenize, name)
)

_LANG_ALIASES = {
    "py": "python",
    "python": "python",
    "python3": "python",
    "c": "c",
    "h": "c",
    "cpp": "cpp",
    "c++": "cpp",
    "cc": "cpp",
    "cxx": "cpp",
    "hpp": "cpp",
    "java": "java",
    "js": "js",
    "javascript": "js",
    "ts": "ts",
    "typescript": "ts",
    "sql": "sql",
    "matlab": "matlab",
    "octave": "matlab",
    "sh": "bash",
    "bash": "bash",
    "shell": "bash",
    "zsh": "bash",
    "text": "text",
    "txt": "text",
    "plain": "text",
}

_C_KEYWORDS = {
    "auto", "break", "case", "char", "const", "continue", "default", "do",
    "double", "else", "enum", "extern", "float", "for", "goto", "if", "inline",
    "int", "long", "register", "restrict", "return", "short", "signed", "sizeof",
    "static", "struct", "switch", "typedef", "union", "unsigned", "void",
    "volatile", "while", "NULL", "true", "false",
}
_C_BUILTINS = {
    "printf", "scanf", "fprintf", "fscanf", "sprintf", "snprintf", "puts",
    "fgets", "malloc", "calloc", "realloc", "free", "memcpy", "memset",
    "memmove", "strlen", "strcpy", "strncpy", "strcmp", "strncmp", "fopen",
    "fclose", "fread", "fwrite", "exit", "perror", "fork", "execvp", "wait",
    "waitpid", "pipe", "pthread_create", "pthread_join", "pthread_mutex_lock",
    "pthread_mutex_unlock", "sem_wait", "sem_post", "size_t", "uint8_t",
    "uint16_t", "uint32_t", "uint64_t", "int32_t", "int64_t", "pid_t", "FILE",
}
_CPP_KEYWORDS = _C_KEYWORDS | {
    "alignas", "alignof", "and", "bool", "catch", "class", "constexpr",
    "const_cast", "decltype", "delete", "dynamic_cast", "explicit", "export",
    "final", "friend", "mutable", "namespace", "new", "noexcept", "nullptr",
    "operator", "override", "private", "protected", "public", "reinterpret_cast",
    "static_assert", "static_cast", "template", "this", "throw", "try",
    "typename", "using", "virtual",
}
_CPP_BUILTINS = _C_BUILTINS | {
    "std", "cin", "cout", "cerr", "endl", "string", "vector", "map",
    "unordered_map", "set", "unordered_set", "pair", "queue", "stack",
    "priority_queue", "deque", "array", "shared_ptr", "unique_ptr", "sort",
    "swap", "min", "max", "move", "make_pair", "make_shared", "make_unique",
}
_JAVA_KEYWORDS = {
    "abstract", "assert", "boolean", "break", "byte", "case", "catch", "char",
    "class", "const", "continue", "default", "do", "double", "else", "enum",
    "extends", "final", "finally", "float", "for", "if", "implements", "import",
    "instanceof", "int", "interface", "long", "native", "new", "package",
    "private", "protected", "public", "return", "short", "static", "strictfp",
    "super", "switch", "synchronized", "this", "throw", "throws", "transient",
    "try", "void", "volatile", "while", "true", "false", "null", "var", "record",
}
_JAVA_BUILTINS = {
    "String", "System", "Object", "Integer", "Long", "Double", "Boolean",
    "Math", "List", "ArrayList", "LinkedList", "Map", "HashMap", "Set",
    "HashSet", "Queue", "Arrays", "Collections", "Scanner", "Thread",
    "Runnable", "Exception", "Override",
}
_JS_KEYWORDS = {
    "async", "await", "break", "case", "catch", "class", "const", "continue",
    "debugger", "default", "delete", "do", "else", "export", "extends",
    "finally", "for", "from", "function", "if", "import", "in", "instanceof",
    "let", "new", "of", "return", "static", "super", "switch", "this", "throw",
    "try", "typeof", "var", "void", "while", "with", "yield", "true", "false",
    "null", "undefined",
}
_TS_KEYWORDS = _JS_KEYWORDS | {
    "interface", "type", "enum", "implements", "private", "protected", "public",
    "readonly", "as", "keyof", "namespace", "abstract", "declare", "unknown",
    "never", "any", "string", "number", "boolean",
}
_JS_BUILTINS = {
    "console", "Math", "JSON", "Promise", "Array", "Object", "Map", "Set",
    "Date", "RegExp", "Error", "Number", "String", "Boolean", "parseInt",
    "parseFloat", "setTimeout", "setInterval", "fetch", "document", "window",
}
_SQL_KEYWORDS = {
    "SELECT", "FROM", "WHERE", "INSERT", "INTO", "VALUES", "UPDATE", "SET",
    "DELETE", "CREATE", "TABLE", "DATABASE", "INDEX", "VIEW", "DROP", "ALTER",
    "ADD", "COLUMN", "PRIMARY", "KEY", "FOREIGN", "REFERENCES", "NOT", "NULL",
    "UNIQUE", "DEFAULT", "CHECK", "JOIN", "INNER", "LEFT", "RIGHT", "FULL",
    "OUTER", "ON", "AS", "AND", "OR", "IN", "BETWEEN", "LIKE", "IS", "EXISTS",
    "GROUP", "BY", "HAVING", "ORDER", "ASC", "DESC", "LIMIT", "OFFSET",
    "DISTINCT", "UNION", "ALL", "CASE", "WHEN", "THEN", "ELSE", "END",
    "BEGIN", "COMMIT", "ROLLBACK", "TRANSACTION", "GRANT", "REVOKE", "EXPLAIN",
}
_SQL_BUILTINS = {
    "COUNT", "SUM", "AVG", "MIN", "MAX", "COALESCE", "CAST", "CONVERT",
    "CONCAT", "SUBSTRING", "LENGTH", "LOWER", "UPPER", "NOW", "DATE",
    "INT", "INTEGER", "BIGINT", "VARCHAR", "CHAR", "TEXT", "DECIMAL",
    "NUMERIC", "FLOAT", "DOUBLE", "BOOLEAN", "TIMESTAMP",
}
_MATLAB_KEYWORDS = {
    "break", "case", "catch", "classdef", "continue", "else", "elseif", "end",
    "for", "function", "global", "if", "otherwise", "parfor", "persistent",
    "return", "spmd", "switch", "try", "while", "true", "false",
}
_MATLAB_BUILTINS = {
    "disp", "fprintf", "plot", "figure", "subplot", "xlabel", "ylabel", "title",
    "legend", "grid", "hold", "zeros", "ones", "eye", "linspace", "meshgrid",
    "size", "length", "sum", "mean", "std", "min", "max", "abs", "sqrt", "sin",
    "cos", "exp", "log", "fft", "ifft", "inv", "det", "eig", "svd", "norm",
    "reshape", "transpose", "find", "sort", "load", "save",
}
_BASH_KEYWORDS = {
    "if", "then", "else", "elif", "fi", "for", "in", "do", "done", "while",
    "until", "case", "esac", "function", "select", "return", "exit", "break",
    "continue", "local", "export", "readonly", "set", "unset", "true", "false",
}
_BASH_BUILTINS = {
    "echo", "printf", "cd", "pwd", "ls", "cat", "grep", "awk", "sed", "find",
    "xargs", "sort", "uniq", "wc", "head", "tail", "cut", "tr", "chmod",
    "chown", "mkdir", "rm", "cp", "mv", "ln", "tar", "curl", "wget", "ps",
    "kill", "gcc", "g++", "make", "python", "python3", "git", "sudo",
}


def normalize_code(src, tabsize=4):
    """规范化换行符（CRLF/CR -> LF），可选将 Tab 展开为空格。"""
    text = src.replace("\r\n", "\n").replace("\r", "\n")
    if tabsize is not None and tabsize > 0:
        text = text.expandtabs(tabsize)
    return text


def display_width(line):
    """估算等宽字体下的半角当量宽度（中文/全角记 2，零宽组合符记 0，其余记 1）。"""
    total = 0
    for ch in line:
        cat = unicodedata.category(ch)
        if cat in ("Mn", "Me", "Cf"):
            continue
        eaw = unicodedata.east_asian_width(ch)
        if eaw in ("W", "F"):
            total += 2
        elif eaw == "A":
            # 中文字体回退（宋体）下，全角破折号/省略号/中文间隔号等常按全角渲染
            total += 2 if ord(ch) > 127 else 1
        else:
            total += 1
    return total


def _add_span(spans, lines, srow, scol, erow, ecol, kind):
    if srow == erow:
        if ecol > scol:
            spans.setdefault(srow, []).append([scol, ecol, kind])
        return
    for r in range(srow, erow + 1):
        a = scol if r == srow else 0
        b = ecol if r == erow else len(lines[r - 1])
        if b > a:
            spans.setdefault(r, []).append([a, b, kind])


def _highlight_python(src, lines):
    spans = {}
    try:
        toks = list(tokenize.generate_tokens(io.StringIO(src).readline))
    except (tokenize.TokenError, IndentationError):
        return _highlight_regex(
            src,
            lines,
            _PY_FALLBACK_RE,
            set(keyword.kwlist) | _PY_KEYWORDS_EXTRA,
            _PY_BUILTINS,
        )

    prev_at = False
    for tok in toks:
        ttype, tstr, (srow, scol), (erow, ecol), _ = tok
        kind = None
        if ttype == tokenize.COMMENT:
            kind = "cm"
        elif ttype == tokenize.STRING or ttype in _FSTRING_TOKENS:
            kind = "st"
        elif ttype == tokenize.NUMBER:
            kind = "nu"
        elif ttype == tokenize.OP and tstr == "@":
            kind = "pp"
            prev_at = True
            _add_span(spans, lines, srow, scol, erow, ecol, kind)
            continue
        elif ttype == tokenize.NAME:
            if prev_at:
                kind = "pp"
            elif keyword.iskeyword(tstr) or tstr in _PY_KEYWORDS_EXTRA:
                kind = "kw"
            elif tstr in _PY_BUILTINS:
                kind = "bi"
        prev_at = False
        if kind is not None:
            _add_span(spans, lines, srow, scol, erow, ecol, kind)
    return spans


_PY_FALLBACK_RE = re.compile(
    r'(?P<cm>#[^\n]*)'
    r'|(?P<st>[rRbBuUfF]{0,2}(?:"""[\s\S]*?"""|\'\'\'[\s\S]*?\'\'\'|"(?:\\.|[^"\\\n])*"|\'(?:\\.|[^\'\\\n])*\'))'
    r'|(?P<pp>@[A-Za-z_][A-Za-z0-9_.]*)'
    r'|(?P<nu>\b(?:0[xXbBoO][0-9a-fA-F_]+|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?j?)\b)'
    r'|(?P<id>\b[A-Za-z_][A-Za-z0-9_]*\b)'
)

_CL_SPEC = {
    "c": (
        re.compile(
            r'(?P<cm>//[^\n]*|/\*[\s\S]*?\*/)'
            r'|(?P<pp>^[ \t]*#[ \t]*[A-Za-z_]\w*)'
            r'|(?P<st>"(?:\\.|[^"\\\n])*"|\'(?:\\.|[^\'\\\n])*\')'
            r'|(?P<nu>\b(?:0[xX][0-9a-fA-F]+[uUlL]*|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?[fFlLuU]*)\b)'
            r'|(?P<id>\b[A-Za-z_]\w*\b)',
            re.MULTILINE,
        ),
        _C_KEYWORDS,
        _C_BUILTINS,
        False,
    ),
    "cpp": (
        re.compile(
            r'(?P<cm>//[^\n]*|/\*[\s\S]*?\*/)'
            r'|(?P<pp>^[ \t]*#[ \t]*[A-Za-z_]\w*)'
            r'|(?P<st>"(?:\\.|[^"\\\n])*"|\'(?:\\.|[^\'\\\n])*\')'
            r'|(?P<nu>\b(?:0[xX][0-9a-fA-F\']+[uUlL]*|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?[fFlLuU]*)\b)'
            r'|(?P<id>\b[A-Za-z_]\w*\b)',
            re.MULTILINE,
        ),
        _CPP_KEYWORDS,
        _CPP_BUILTINS,
        False,
    ),
    "java": (
        re.compile(
            r'(?P<cm>//[^\n]*|/\*[\s\S]*?\*/)'
            r'|(?P<pp>@[A-Za-z_]\w*)'
            r'|(?P<st>"""[\s\S]*?"""|"(?:\\.|[^"\\\n])*"|\'(?:\\.|[^\'\\\n])*\')'
            r'|(?P<nu>\b(?:0[xX][0-9a-fA-F_]+[lL]?|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?[fFdDlL]?)\b)'
            r'|(?P<id>\b[A-Za-z_]\w*\b)'
        ),
        _JAVA_KEYWORDS,
        _JAVA_BUILTINS,
        False,
    ),
    "js": (
        re.compile(
            r'(?P<cm>//[^\n]*|/\*[\s\S]*?\*/)'
            r'|(?P<st>`(?:\\.|[^`\\])*`|"(?:\\.|[^"\\\n])*"|\'(?:\\.|[^\'\\\n])*\')'
            r'|(?P<nu>\b(?:0[xXbBoO][0-9a-fA-F_]+|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?n?)\b)'
            r'|(?P<id>\b[A-Za-z_$][\w$]*\b)'
        ),
        _JS_KEYWORDS,
        _JS_BUILTINS,
        False,
    ),
    "ts": (
        re.compile(
            r'(?P<cm>//[^\n]*|/\*[\s\S]*?\*/)'
            r'|(?P<pp>@[A-Za-z_]\w*)'
            r'|(?P<st>`(?:\\.|[^`\\])*`|"(?:\\.|[^"\\\n])*"|\'(?:\\.|[^\'\\\n])*\')'
            r'|(?P<nu>\b(?:0[xXbBoO][0-9a-fA-F_]+|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?n?)\b)'
            r'|(?P<id>\b[A-Za-z_$][\w$]*\b)'
        ),
        _TS_KEYWORDS,
        _JS_BUILTINS,
        False,
    ),
    "sql": (
        re.compile(
            r'(?P<cm>--[^\n]*|/\*[\s\S]*?\*/)'
            r'|(?P<st>\'(?:\'\'|[^\'\\\n]|\\.)*\'|"(?:""|[^"\\\n]|\\.)*")'
            r'|(?P<nu>\b\d+(?:\.\d+)?\b)'
            r'|(?P<id>\b[A-Za-z_]\w*\b)'
        ),
        _SQL_KEYWORDS,
        _SQL_BUILTINS,
        True,
    ),
    "matlab": (
        re.compile(
            r'(?P<cm>%\{[\s\S]*?%\}|%[^\n]*)'
            r'|(?P<st>"(?:""|[^"\n])*"|(?<![A-Za-z0-9_)\]])\'(?:\'\'|[^\'\n])*\')'
            r'|(?P<nu>\b\d+(?:\.\d+)?(?:[eE][+-]?\d+)?[ij]?\b)'
            r'|(?P<id>\b[A-Za-z_]\w*\b)'
        ),
        _MATLAB_KEYWORDS,
        _MATLAB_BUILTINS,
        False,
    ),
    "bash": (
        re.compile(
            r'(?P<cm>#[^\n]*)'
            r'|(?P<st>"(?:\\.|[^"\\])*"|\'[^\']*\')'
            r'|(?P<pp>\$(?:\{[^}\n]+\}|[A-Za-z_]\w*|[0-9@#?*!]))'
            r'|(?P<nu>\b\d+(?:\.\d+)?\b)'
            r'|(?P<id>\b[A-Za-z_][A-Za-z0-9_+-]*\b)'
        ),
        _BASH_KEYWORDS,
        _BASH_BUILTINS,
        False,
    ),
}


def _offset_to_pos(line_starts, offset):
    # 二分定位 (1-based row, 0-based col)
    lo, hi = 0, len(line_starts) - 1
    while lo < hi:
        mid = (lo + hi + 1) // 2
        if line_starts[mid] <= offset:
            lo = mid
        else:
            hi = mid - 1
    return lo + 1, offset - line_starts[lo]


def _highlight_regex(src, lines, pattern, keywords, builtins, ignore_case=False):
    spans = {}
    line_starts = []
    pos = 0
    for line in lines:
        line_starts.append(pos)
        pos += len(line) + 1

    for m in pattern.finditer(src):
        grp = m.lastgroup
        if grp == "id":
            word = m.group()
            probe = word.upper() if ignore_case else word
            if probe in keywords:
                kind = "kw"
            elif probe in builtins:
                kind = "bi"
            else:
                continue
        else:
            kind = grp
        srow, scol = _offset_to_pos(line_starts, m.start())
        erow, ecol = _offset_to_pos(line_starts, m.end())
        _add_span(spans, lines, srow, scol, erow, ecol, kind)
    return spans


def highlight(src, lang="python", tabsize=4):
    """返回 ({行号: [(起, 止, 类别)]}, 行列表) —— 给 code_para 配色用。

    支持 lang: python(默认) / c / cpp / java / js / ts / sql / matlab / bash / text。
    """
    norm = normalize_code(src, tabsize=tabsize)
    lines = norm.split("\n")
    key = _LANG_ALIASES.get((lang or "text").strip().lower(), "text")
    if key == "text":
        return {}, lines
    if key == "python":
        return _highlight_python(norm, lines), lines
    pattern, keywords, builtins, ignore_case = _CL_SPEC[key]
    return _highlight_regex(norm, lines, pattern, keywords, builtins, ignore_case), lines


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
