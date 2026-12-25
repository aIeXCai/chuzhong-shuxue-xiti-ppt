# -*- coding: utf-8 -*-
"""《«TITLE»》讲评课件模板（极简风 · 5 页骨架，2026-12 v1.3）。

用法：scaffold_lesson.py 复制到工程目录后改内容。保留 helper 与命名约定：
- 封面只留标题/时间，不写题量统计与流程箭头；封面后直接进入第 1 题；
- 不设“答案速查”页，也不设“小结/总结”页：最后一道题讲完即结束，收束语放讲稿备注；
- 解答题/多问题：第 1 页是题干页（只放题干＋重点圈画＋原图，不写解析/提示/分值），
  之后每个小问一页，页顶用 `subq_strip(...)` 只放本问的题干，不再重复整段题干；
- 重点圈画：正文里写 `{{…}}`，渲染成红色加粗（可含 `$...$`）；
- 每次单击出现的文本/辅助图叠加层命名 `s{页码}_{步号}`；底图常显，命名 `fig{页码}base`；
- 文本里数学式写 `$...$`（如 `$\\frac{3}{2}$`、`$x^2-3x-4=0$`），输出为原生可编辑公式；
- 几何推理列用 `∵ … ∴ …`，不用 ①②③ / 1234 / → 引导；
- 备注写“教师视角”的发问/预期回答/易错点，不要手写“第N次单击”。
"""
import re
import sys
from pathlib import Path

from PIL import Image
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from omml import pptx_math_element  # noqa: E402

TITLE = "«TITLE»"
FOOTER = "«TITLE» · 习题讲评"
TOTAL = 5

ASSETS = HERE / "assets"
FIGS = ASSETS / "figs"

INK = RGBColor(0x18, 0x18, 0x18)
GREY = RGBColor(0x6E, 0x6E, 0x6E)
LGREY = RGBColor(0x9A, 0x9A, 0x9A)
RED = RGBColor(0xB3, 0x26, 0x1E)
RULE = RGBColor(0xDD, 0xDB, 0xD6)
FONT = "Microsoft YaHei"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
WARN = []

# 本问题干条：固定在标题下方一条带内；正文一律从 SUBQ_BODY 起排。
# 不再用“估算高度”决定正文起点，避免 OMML 分式行高被低估后压住解析。
SUBQ_Y = 1.36
SUBQ_BOTTOM = 2.38
SUBQ_BODY = 2.48


def _set_font(run, size, bold, color, italic=False):
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = color
    f.name = FONT
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", FONT)


def _fill_para(p, text, size, bold, color, italic=False):
    """写入一段文字：`$...$` → 原生 OMML 公式；`{{...}}` → 红色加粗（重点圈画）。"""
    for seg in re.split(r"(\{\{.*?\}\}|\$[^$\n]+\$)", text):
        if not seg:
            continue
        if seg.startswith("{{") and seg.endswith("}}") and len(seg) > 4:
            _fill_para(p, seg[2:-2], size, True, RED, italic)
        elif len(seg) > 2 and seg.startswith("$") and seg.endswith("$"):
            expr = seg[1:-1]
            try:
                p._p.append(pptx_math_element(
                    expr, size=size, bold=bold, color=str(color)))
            except Exception as exc:
                WARN.append(f"math fallback {expr!r}: {exc}")
                r = p.add_run()
                r.text = seg
                _set_font(r, size, bold, color, italic)
        else:
            r = p.add_run()
            r.text = seg
            _set_font(r, size, bold, color, italic)


def T(slide, x, y, w, h, s, size=17, bold=False, color=INK,
      align=PP_ALIGN.LEFT, line=1.3, name=None, italic=False):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP
    for i, seg in enumerate(s.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line
        _fill_para(p, seg, size, bold, color, italic)
    if name:
        box.name = name
    return box


def L(slide, x1, y1, x2, y2, color=INK, w=1.2, dash=False, name=None):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = color
    c.line.width = Pt(w)
    if dash:
        c.line.dash_style = MSO_LINE.DASH
    if name:
        c.name = name
    return c


def hr(slide, y, x1=0.8, x2=12.53, color=RULE, w=0.75):
    L(slide, x1, y, x2, y, color, w)


def page(idx, section, title, tsize=24):
    s = prs.slides.add_slide(BLANK)
    T(s, 0.8, 0.28, 8.0, 0.3, section, 10.5, color=GREY)
    T(s, 10.5, 0.28, 2.03, 0.3, f"{idx:02d} / {TOTAL:02d}", 10.5, color=GREY, align=PP_ALIGN.RIGHT)
    hr(s, 0.62)
    T(s, 0.8, 0.76, 11.75, 0.55, title, tsize, bold=True)
    T(s, 0.8, 7.08, 8.6, 0.26, FOOTER, 8.5, color=LGREY)
    return s


# ---------- 行宽 / 行数估算（公式段按 OMML 实际渲染宽度，不再按等宽字符粗估） ----------

_MATH_K = 0.85

_MW_REL = {"\\le": 1.22, "\\ge": 1.22, "\\ne": 1.22, "\\cong": 1.30, "\\perp": 1.22,
           "\\approx": 1.22, "\\sim": 1.10, "\\equiv": 1.22}
_MW_SYM = {"\\triangle": 1.05, "\\angle": 0.98, "\\odot": 1.0, "\\Delta": 1.05,
           "\\cdot": 0.95, "\\times": 1.05, "\\pm": 1.05, "\\circ": 0.55,
           "\\ldots": 1.5, "\\cdots": 1.5, "\\infty": 0.9}
_MW_BIN = {"\\cdot", "\\times", "\\pm"}


def _mw_group(s, i):
    """读取一个参数：{...} 或单个原子。返回 (原文, 新下标)。"""
    while i < len(s) and s[i] == " ":
        i += 1
    if i < len(s) and s[i] == "{":
        depth, j = 0, i
        while j < len(s):
            if s[j] == "{":
                depth += 1
            elif s[j] == "}":
                depth -= 1
                if depth == 0:
                    return s[i + 1:j], j + 1
            j += 1
        return s[i + 1:], len(s)
    _, j, _ = _mw_atom(s, i)
    return s[i:j], j


def _mw_atom(s, i):
    """返回 (宽 em, 新下标, 类别)；类别：rel / bin / sign / ord。"""
    if i >= len(s):
        return 0.0, i, "ord"
    if s[i] == "{":
        content, j = _mw_group(s, i)
        return _mw_math(content), j, "ord"
    if s[i] == "\\":
        m = re.match(r"\\([a-zA-Z]+)", s[i:])
        if not m:
            return 0.4, i + 1, "ord"
        cmd = "\\" + m.group(1)
        j = i + len(cmd)
        if cmd == "frac":
            a, j = _mw_group(s, j)
            b, j = _mw_group(s, j)
            return 0.86 * max(_mw_math(a), _mw_math(b)) + 0.34, j, "ord"
        if cmd == "sqrt":
            if j < len(s) and s[j] == "[":
                j = s.index("]", j) + 1
            a, j = _mw_group(s, j)
            return 0.85 + _mw_math(a), j, "ord"
        if cmd in ("left", "right"):
            if j < len(s) and s[j] == ".":
                return 0.0, j + 1, "ord"
            return (0.50, j + 1, "ord") if j < len(s) else (0.0, j, "ord")
        if cmd == "text":
            a, j = _mw_group(s, j)
            return sum(0.52 if ord(c) < 128 else 1.0 for c in a), j, "ord"
        if cmd in _MW_REL:
            return _MW_REL[cmd], j, "rel"
        if cmd in _MW_SYM:
            return _MW_SYM[cmd], j, "bin" if cmd in _MW_BIN else "ord"
        if cmd in ("\\quad", "\\qquad"):
            return 1.0 if cmd == "\\quad" else 2.0, j, "ord"
        if cmd in ("\\{", "\\}", "\\|"):
            return 0.50, j, "ord"
        return 0.62, j, "ord"
    ch = s[i]
    if ch in "^_":
        a, j = _mw_group(s, i + 1)
        return 0.70 * _mw_math(a), j, "sup"
    if ch in "=<>":
        return 1.22, i + 1, "rel"
    if ch in "+-":
        return 0.68, i + 1, "sign"
    if ch.isdigit():
        return 0.55, i + 1, "ord"
    if ch.isalpha():
        return 0.60, i + 1, "ord"
    if ch in "()[]":
        return 0.48, i + 1, "ord"
    if ch in ",;":
        return 0.38, i + 1, "ord"
    if ch == ".":
        return 0.32, i + 1, "ord"
    if ch == ":":
        return 0.42, i + 1, "ord"
    if ch == "|":
        return 0.38, i + 1, "ord"
    if ch == "/":
        return 0.45, i + 1, "ord"
    if ch == "!":
        return 0.30, i + 1, "ord"
    if ch == "'":
        return 0.40, i + 1, "ord"
    if ch == " ":
        return 0.0, i + 1, "ord"
    return 0.60, i + 1, "ord"


def _mw_math(latex):
    s = latex
    i, total, prev = 0, 0.0, "open"
    while i < len(s):
        w, j, kind = _mw_atom(s, i)
        if kind == "sign":
            w = 1.10 if prev in ("ord", "sup", "rel") else 0.68
            prev = "ord"
        elif kind in ("rel", "bin"):
            prev = "ord" if kind == "bin" else "rel"
        else:
            prev = "ord"
        total += w
        i = j
    return total + 0.28


def math_w(latex):
    return _mw_math(latex) * _MATH_K


def _tokens(txt):
    t = txt.replace("{{", "").replace("}}", "")
    out = []
    pos = 0
    for m in re.finditer(r"\$([^$\n]+)\$", t):
        for ch in t[pos:m.start()]:
            out.append((0.52 if ord(ch) < 128 else 1.0, 0))
        out.append((math_w(m.group(1)), 1))
        pos = m.end()
    for ch in t[pos:]:
        out.append((0.52 if ord(ch) < 128 else 1.0, 0))
    return out


def n_lines(txt, w, size):
    cap = w * 0.96 * 72.0 / size
    total = 0
    for seg in txt.split("\n"):
        lines, lw = 1, 0.0
        for em, kind in _tokens(seg):
            if lw + em > cap and lw > 0:
                lines += 1
                lw = em
                if kind == 1:
                    while lw > cap:
                        lines += 1
                        lw -= cap
            else:
                lw += em
        total += lines
    return total


# 行内含这些结构时，PowerPoint/WPS 会把该行撑高（OMML 分式/根号/大括号）
_TALL = re.compile(r"\\frac|\\sqrt|\\left\s*[\(\[]")


def est_h(txt, w, size, line=1.4):
    """估算文本框高度：普通行按 1.2 倍；含分式/根号的行按 1.9 倍（每行最多算一次）。"""
    lines = n_lines(txt, w, size)
    tall = len(_TALL.findall(txt))
    base = size * line * 1.2 / 72.0
    tall_lh = size * line * 1.9 / 72.0
    extra = min(tall, lines) * (tall_lh - base)
    return lines * base + extra + 0.04


def pic(slide, path, x, y, w=None, h=None, name=None):
    p = slide.shapes.add_picture(str(path), Inches(x), Inches(y),
                                 Inches(w) if w else None, Inches(h) if h else None)
    if name:
        p.name = name
    return p


def fig_layers(slide, no, x, y, w, stem, steps, name=None):
    """底图（常显）＋按单击逐步显示的透明叠加层（命名 s{页}_{步}）。"""
    base = FIGS / f"{stem}_0.png"
    with Image.open(base) as im:
        h = w * im.height / im.width
    pic(slide, base, x, y, w=w, h=h, name=name or f"fig{no}base")
    for k in steps:
        pic(slide, FIGS / f"{stem}_{k}.png", x, y, w=w, h=h, name=f"s{no}_{k}")
    return h


def qtext(slide, x, y, w, s, size=17, line=1.5, label="题干", color=INK):
    h = est_h(s, w, size, line)
    T(slide, x, y, w, h, s, size, color=color, line=line, name=label)
    if y + h > 6.95:
        WARN.append(f"{label}: bottom {y + h:.2f} > 6.95")
    return y + h


def subq_strip(slide, text, label="本问", y=SUBQ_Y, x=0.8, w=11.7,
               size=13.2, line=1.42, bottom=SUBQ_BOTTOM):
    """本问题干条：续页只放这一问的题干（1–2 行），下面划细线。

    固定在标题下一条带内，正文和配图一律从 SUBQ_BODY 起排——不依赖估算高度，
    所以不会像旧版“整段题干回看条”那样被 OMML 行高撑开压住解析。
    """
    full = f"{{{{{label}}}}}　{text}" if label else text
    h = est_h(full, w, size, line)
    if y + h > bottom:
        WARN.append(f"subq_strip too tall {y + h:.2f} > {bottom:.2f}"
                    "（只放本问的题干；太长就拆小问，不要贴整段题干）")
    T(slide, x, y, w, h, full, size, color=INK, line=line, name="本问题干")
    hr(slide, bottom)
    return SUBQ_BODY


def steps_col(slide, x, y, w, key, rows, size=15.5, gap=0.17, line=1.42, bottom=6.82):
    """逐步揭晓列。rows：字符串 / dict(t=, size=, bold=, color=, same=True)。
    帧中同一条单击要出现多行时，给第 2 行起加 same=True（沿用上一步号）。"""
    cy = y
    step = 0
    for row in rows:
        if isinstance(row, str):
            row = {"t": row}
        segs = row["t"] if isinstance(row["t"], list) else [row["t"]]
        size_i = row.get("size", size)
        bold = row.get("bold", False)
        color = row.get("color", INK)
        if row.get("same"):
            pass
        else:
            step += 1
        for j, seg in enumerate(segs):
            h = est_h(seg, w, size_i, line)
            T(slide, x, cy, w, h, seg, size_i, bold=bold, color=color, line=line, name=f"{key}{step}")
            cy += h + (0.05 if j < len(segs) - 1 else 0)
        cy += gap
    if cy - gap > bottom:
        WARN.append(f"{key}: bottom {cy - gap:.2f} > {bottom:.2f}")
    return cy - gap


def note(slide, x, y, w, s, size=14, color=RED, line=1.45, bottom=6.95):
    """左侧红竖线提示框。提示框也是首屏可见，不能写答案。"""
    h = est_h(s, w - 0.2, size, line)
    if y + h > bottom:
        WARN.append(f"note bottom {y + h:.2f} > {bottom:.2f}: {s[:18]}")
    L(slide, x, y + 0.03, x, y + h - 0.04, color, 2.2)
    T(slide, x + 0.18, y, w - 0.2, h, s, size, color=color, line=line)


def divider(slide, x=7.78, y1=1.5, y2=6.8):
    L(slide, x, y1, x, y2, RULE, 0.75)


# ===================================================================== P1 封面
s = prs.slides.add_slide(BLANK)
T(s, 0.8, 0.9, 7.0, 0.32, "数学讲评", 12.5, color=GREY)
T(s, 0.78, 2.1, 11.9, 0.95, TITLE, 46, bold=True)
L(s, 0.8, 3.35, 4.4, 3.35, INK, 1.2)
T(s, 0.8, 6.5, 11.6, 0.4, "2026 年 12 月", 13, color=GREY)

# ===================================================================== P2 选择/填空（单页：左题干＋图，右逐步解析）
s = page(2, "选择题 · 第 1 题", "第 1 题 · 等腰三角形中的线段计算")
y = qtext(s, 0.8, 1.50, 6.85,
          "如图，在 $\\triangle ABC$ 中，$AB=AC=5$，$BC=6$，$D$ 是 $BC$ 的{{中点}}，连接 $AD$，则 $AD$ 的长为（　　）",
          15.5, 1.48)
y = qtext(s, 0.8, y + 0.10, 6.85, "A．$3$　　　B．$4$　　　C．$5$　　　D．$6$", 15, 1.42, label="选项")
fig_layers(s, 2, 1.86, y + 0.16, 4.60, "p2", [1, 2, 3])
note(s, 0.8, 6.38, 6.85, "先在图上把已知长度标出来，再想用哪个三角形求 $AD$。", 13, color=GREY)
divider(s)
steps_col(s, 8.0, 1.56, 4.53, "s2_", [
    "连接 $AD$（图中还没有这条线）",
    "∵ $AB=AC$，$D$ 为 $BC$ 中点，∴ $AD\\perp BC$，$BD=DC=\\frac{1}{2}BC=3$（三线合一）",
    "在 $Rt\\triangle ABD$ 中，$\\angle ADB=90^\\circ$，∴ $AD=\\sqrt{AB^2-BD^2}=\\sqrt{5^2-3^2}=4$",
    {"t": "∴ 选 B", "size": 19, "bold": True, "color": RED, "same": True},
    {"t": "等腰＋中点：先想三线合一；5、6 拆成 3、4、5。",
     "size": 13.5, "color": GREY, "same": True},
], size=15.5, gap=0.18)

# ===================================================================== P3 解答题题干页（只放题干＋圈画＋图）
s = page(3, "解答题 · 第 2 题", "第 2 题 · 等腰三角形中证垂直、求高")
if (FIGS / "p4_0.png").exists():
    pic(s, FIGS / "p4_0.png", 0.8, 1.52, w=4.35, name="fig3")
qtext(s, 5.65, 1.52, 6.85,
      "如图，在 $\\triangle ABC$ 中，{{$AB=AC=5$}}，$BC=6$，{{$D$ 是 $BC$ 的中点}}．\n"
      "（1）求证：$AD\\perp BC$；\n"
      "（2）求 $AD$ 的长．", 18.5, 1.72)

# ===================================================================== P4 第 (1) 问：只放本问题干
s = page(4, "解答题 · 第 2 题", "第 2 题（第 1 问）· 证明 $AD\\perp BC$")
yb = subq_strip(s, "求证：$AD\\perp BC$．", label="第 (1) 问")
steps_col(s, 0.8, yb, 7.35, "s4_", [
    "连接 $AD$（图中还没有这条线，第一句先写“连接 $AD$”）",
    "在 $\\triangle ABD$ 和 $\\triangle ACD$ 中，∵ $AB=AC$，$BD=CD$，$AD=AD$，∴ $\\triangle ABD\\cong\\triangle ACD$（SSS）",
    "∴ $\\angle ADB=\\angle ADC$；又 $\\angle ADB+\\angle ADC=180^\\circ$，∴ $\\angle ADB=90^\\circ$，即 $AD\\perp BC$",
], size=16.5, gap=0.26)
fig_layers(s, 4, 8.45, SUBQ_BODY + 0.10, 3.60, "p4", [1, 2, 3])
note(s, 0.8, 6.34, 11.6,
     "“三线合一”可当结论直接用，但解答题要先把全等或等角写出来；辅助线必须写在第一行。", 14.5)

# ===================================================================== P5 第 (2) 问：只放本问题干
s = page(5, "解答题 · 第 2 题", "第 2 题（第 2 问）· 求 $AD$ 的长")
yb = subq_strip(s, "求 $AD$ 的长．", label="第 (2) 问")
steps_col(s, 0.8, yb, 7.35, "s5_", [
    "∵ $AB=AC$，$D$ 为 $BC$ 中点，∴ $AD\\perp BC$，$BD=\\frac{1}{2}BC=3$（三线合一）",
    "在直角三角形 $ABD$ 中：$AD=\\sqrt{AB^2-BD^2}=\\sqrt{5^2-3^2}=4$",
    {"t": "∴ $AD$ 的长为 $4$", "size": 19, "bold": True, "color": RED},
    {"t": "等腰＋中点：先想三线合一；5、6 拆成 3、4、5。",
     "size": 13.5, "color": GREY, "same": True},
], size=16.5, gap=0.26)
fig_layers(s, 5, 8.45, SUBQ_BODY + 0.10, 3.60, "p5", [1, 2, 3])

# ===================================================================== 备注（教师视角）
NOTES = {
    1: "开场。直接进第 1 题，不在封面交代题量或流程。",
    2: "先不点。问：D 是中点能推出什么？（BD＝DC＝3）AB＝AC 又给什么？（三线合一，AD⊥BC）然后在 Rt△ABD 里勾股算出 4。追问：为什么不是用 △ABC 直接算？",
    3: "给 1 分钟读题，只读题不讲解析：先让学生把“AB＝AC＝5”“D 是中点”圈出来，问第 (1) 问要证什么、第 (2) 问已知什么。",
    4: "点一步说一步，对照右图：连 AD（红线）→ 标 AB＝AC、BD＝CD 两组等长记号 → SSS 全等 → 等角互补得 90°。强调辅助线写在第一行。",
    5: "由第 (1) 问的三线合一得 AD⊥BC、BD＝3，在 Rt△ABD 里勾股得 AD＝4。追问：如果把 5、6 换成别的数，方法变不变？",
}
for i, sld in enumerate(prs.slides, 1):
    sld.notes_slide.notes_text_frame.text = NOTES.get(i, "")

out = HERE / "build"
if not out.exists():
    out.mkdir(parents=True)
prs.save(str(out / "base.pptx"))
print("slides:", len(prs.slides._sldIdLst))
print("warnings:", WARN if WARN else "none")
