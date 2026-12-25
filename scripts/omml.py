# -*- coding: utf-8 -*-
"""极小 LaTeX 子集 → OMML（Word/WPS 原生数学公式）生成器。

用法::

    from omml import omml_element
    p._p.append(omml_element(r"\\frac{\\sqrt{5}-1}{2}", size=10.5, bold=False))

支持：^ _ 上下标、\\sqrt{...}、\\frac{...}{...}、\\left( \\right)（忽略命令，
括号仍照常配对）、() [] 自动配对为一个整体（便于整体加上标）、常用符号命令
（\\cdot \\times \\pm \\leq \\geq \\neq \\pi \\Delta \\angle \\triangle \\odot
\\perp \\parallel \\cong \\because \\therefore \\to 等）、\\text{...} 直立文本。
"""
from xml.sax.saxutils import escape

from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

_SYMBOLS = {
    r"\cdot": "·",
    r"\times": "×",
    r"\div": "÷",
    r"\pm": "±",
    r"\mp": "∓",
    r"\leq": "≤",
    r"\le": "≤",
    r"\geq": "≥",
    r"\ge": "≥",
    r"\neq": "≠",
    r"\ne": "≠",
    r"\approx": "≈",
    r"\pi": "π",
    r"\Delta": "Δ",
    r"\alpha": "α",
    r"\beta": "β",
    r"\theta": "θ",
    r"\infty": "∞",
    r"\to": "→",
    r"\rightarrow": "→",
    r"\leftarrow": "←",
    r"\Rightarrow": "⇒",
    r"\because": "∵",
    r"\therefore": "∴",
    r"\in": "∈",
    r"\notin": "∉",
    r"\angle": "∠",
    r"\triangle": "△",
    r"\odot": "⊙",
    r"\perp": "⊥",
    r"\parallel": "∥",
    r"\cong": "≌",
    r"\sim": "∽",
    r"\degree": "°",
    r"\circ": "°",
}

_MATH_FONT = "Cambria Math"


_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


class _Ctx:
    def __init__(self, size, bold, color, host="docx"):
        self.size = size
        self.bold = bold
        self.color = color
        self.host = host

    def _rpr(self):
        if self.host == "pptx":
            # DrawingML 的 a:rPr@sz 单位是 1/100 磅（不是 Word 的半磅）：
            # 写成 size*2 会得到 26=0.26pt 这种非法值，PowerPoint/WPS 会回退成默认 18pt，
            # 公式被放大 1.38 倍，行变宽变高挤到下一条，解析就会重叠。
            sz = int(round(self.size * 100))
            # PowerPoint DrawingML 公式：m:r 内是 <a:rPr>（不是 w:rPr）
            rpr = '<a:rPr lang="en-US" sz="%d" b="%d">' % (sz, 1 if self.bold else 0)
            rpr += '<a:latin typeface="%s"/><a:cs typeface="%s"/>' % (
                _MATH_FONT, _MATH_FONT)
            if self.color:
                rpr += '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % self.color
            return rpr + "</a:rPr>"
        sz = int(round(self.size * 2))  # Word 的 w:sz 才是半磅
        rpr = (
            '<w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>'
            % (_MATH_FONT, _MATH_FONT, _MATH_FONT, _MATH_FONT)
        )
        if self.bold:
            rpr += "<w:b/><w:bCs/>"
        if self.color:
            rpr += '<w:color w:val="%s"/>' % self.color
        rpr += '<w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr>' % (sz, sz)
        return rpr

    def run(self, ch):
        return '<m:r>%s<m:t xml:space="preserve">%s</m:t></m:r>' % (
            self._rpr(),
            escape(str(ch)),
        )

    def run_text(self, txt):
        return '<m:r><m:rPr><m:nor/></m:rPr>%s<m:t xml:space="preserve">%s</m:t></m:r>' % (
            self._rpr(),
            escape(str(txt)),
        )


def _find_group(s, i):
    """s[i] == '{'，返回 (花括号内的原文, 右括号后的下标)。"""
    depth = 0
    j = i
    while j < len(s):
        c = s[j]
        if c == "{":
            depth += 1
        elif c == "}":
            depth -= 1
            if depth == 0:
                return s[i + 1:j], j + 1
        j += 1
    raise ValueError("花括号不配对: %s" % s)


def _match_paren(s, i):
    """s[i] 为 ( 或 [，返回与之配对的右括号下标。"""
    pairs = {"(": ")", "[": "]"}
    stack = [pairs[s[i]]]
    j = i + 1
    while j < len(s):
        c = s[j]
        if c in "([":
            stack.append(pairs[c])
        elif c in ")]":
            if c == stack[-1]:
                stack.pop()
                if not stack:
                    return j
        j += 1
    raise ValueError("圆括号不配对: %s" % s)


def _parse_seq(s, ctx):
    out = []
    i = 0
    while i < len(s):
        if s[i] in " \t\n":
            i += 1
            continue
        node, i = _parse_term(s, i, ctx)
        if node:
            out.append(node)
    return "".join(out)


def _parse_arg(s, i, ctx):
    """解析一个参数：{...} 组，或单个原子。"""
    if i < len(s) and s[i] == "{":
        inner, j = _find_group(s, i)
        return _parse_seq(inner, ctx), j
    return _parse_atom(s, i, ctx)


def _parse_term(s, i, ctx):
    base, i = _parse_atom(s, i, ctx)
    sub = sup = None
    while i < len(s) and s[i] in "^_":
        which = s[i]
        arg, i = _parse_arg(s, i + 1, ctx)
        if which == "^":
            sup = arg
        else:
            sub = arg
    if sub is not None and sup is not None:
        return (
            "<m:sSubSup><m:e>%s</m:e><m:sub>%s</m:sub><m:sup>%s</m:sup></m:sSubSup>"
            % (base, sub, sup),
            i,
        )
    if sup is not None:
        return "<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>" % (base, sup), i
    if sub is not None:
        return "<m:sSub><m:e>%s</m:e><m:sub>%s</m:sub></m:sSub>" % (base, sub), i
    return base, i


def _rad(inner):
    return (
        '<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>'
        "<m:deg/><m:e>%s</m:e></m:rad>" % inner
    )


def _parse_atom(s, i, ctx):
    c = s[i]
    # 无反斜杠的轻量写法：sqrt{...} / frac{...}{...} / text{...}
    if s.startswith("sqrt{", i):
        inner, k = _find_group(s, i + 4)
        return _rad(_parse_seq(inner, ctx)), k
    if s.startswith("frac{", i):
        num, j = _find_group(s, i + 4)
        den, j = _find_group(s, j)
        return (
            "<m:f><m:num>%s</m:num><m:den>%s</m:den></m:f>"
            % (_parse_seq(num, ctx), _parse_seq(den, ctx)),
            j,
        )
    if s.startswith("text{", i):
        inner, k = _find_group(s, i + 4)
        return ctx.run_text(inner), k
    if c == "\\":
        j = i + 1
        while j < len(s) and s[j].isalpha():
            j += 1
        if j == i + 1:
            cmd = s[i + 1]
            k = i + 2
            if cmd in "{}":
                return ctx.run(cmd), k
            if cmd in ",;: !":
                return "", k
            raise ValueError("不支持的转义 \\%s: %s" % (cmd, s))
        cmd = s[i:j]
        if cmd == r"\sqrt":
            if j < len(s) and s[j] == "{":
                inner, k = _find_group(s, j)
                return _rad(_parse_seq(inner, ctx)), k
            arg, k = _parse_arg(s, j, ctx)
            return _rad(arg), k
        if cmd == r"\frac":
            num, j = _parse_arg(s, j, ctx)
            den, j = _parse_arg(s, j, ctx)
            return "<m:f><m:num>%s</m:num><m:den>%s</m:den></m:f>" % (num, den), j
        if cmd == r"\text":
            if j < len(s) and s[j] == "{":
                inner, k = _find_group(s, j)
                return ctx.run_text(inner), k
            raise ValueError(r"\text 需要 {...}: %s" % s)
        if cmd in (r"\left", r"\right"):
            return "", j
        if cmd in _SYMBOLS:
            return ctx.run(_SYMBOLS[cmd]), j
        raise ValueError("未知命令 %s: %s" % (cmd, s))
    if c in "([":
        k = _match_paren(s, i)
        inner = s[i + 1:k]
        close = ")" if c == "(" else "]"
        return ctx.run(c) + _parse_seq(inner, ctx) + ctx.run(close), k + 1
    if c == "-":
        return ctx.run("\u2212"), i + 1
    if c == "'":
        return ctx.run("\u2032"), i + 1
    return ctx.run(c), i + 1


def omml_xml(expr, size=10.5, bold=False, color=None, host="docx"):
    """返回 <m:oMath> 的 XML 字符串（不带命名空间声明）。
    host="docx" 用 w:rPr；host="pptx" 用 a:rPr（DrawingML 公式）。"""
    ctx = _Ctx(size, bold, color, host=host)
    return "<m:oMath>%s</m:oMath>" % _parse_seq(expr, ctx)


def omml_element(expr, size=10.5, bold=False, color=None):
    """返回可直接 append 到段落 p._p 的 <m:oMath> 元素。"""
    xml = omml_xml(expr, size=size, bold=bold, color=color)
    xml = xml.replace("<m:oMath>", "<m:oMath %s>" % nsdecls("m", "w"), 1)
    return parse_xml(xml)


if __name__ == "__main__":
    print(omml_xml(r"\sqrt{(k-1)^{2}}-\sqrt{(2-k)^{2}}"))
    print(omml_xml(r"\frac{\sqrt{5}-1}{2}"))
    print(omml_xml(r"\left(\frac{9}{2}, 0\right)"))

# ---------------------------------------------------------------------------
# PowerPoint 原生公式：a14:m 包裹 m:oMath（PowerPoint 2010+ / 新版 WPS 可编辑）
# 文本里写 `$\frac{3}{2}$`、`$x^2-3x-4=0$`，由 build_ppt 的 T() 拆段写入。
# ---------------------------------------------------------------------------
_A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
_M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def pptx_math_xml(expr, size=15.0, bold=False, color=None):
    """返回 `<a14:m><m:oMath>…</m:oMath></a14:m>` 字符串（带命名空间声明）。
    m:r 内用 a:rPr / m:t，PowerPoint 与新版 WPS 均可编辑渲染。"""
    body = omml_xml(expr, size=size, bold=bold, color=color, host="pptx")
    return (
        f'<a14:m xmlns:a14="{_A14_NS}" xmlns:a="{_A_NS}" xmlns:m="{_M_NS}" '
        f'xmlns:w="{_W_NS}">{body}</a14:m>'
    )


def pptx_math_element(expr, size=15.0, bold=False, color=None):
    """返回可 append 到 python-pptx 段落 p._p 的 a14:m 元素。"""
    from lxml import etree
    return etree.fromstring(pptx_math_xml(expr, size=size, bold=bold, color=color).encode("utf-8"))
