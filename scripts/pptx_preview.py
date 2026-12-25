# -*- coding: utf-8 -*-
"""把 base/lesson.pptx 近似渲染为 HTML（用于目检版式：溢出、重叠、字重、公式）。

用法::

    python3 pptx_preview.py deck.pptx /tmp/prev            # 全部对象（终态）
    python3 pptx_preview.py deck.pptx /tmp/prev --step 2   # 只显示 s{页}_{步} 步号 <= 2 的层
    python3 pptx_preview.py deck.pptx /tmp/prev --no-math  # 把公式按线性文本显示（排查用）

仅作版式预览，不代替真实 PowerPoint/WPS 渲染。
"""
import argparse
import base64
import html
import re
from pathlib import Path

from pptx import Presentation

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
A14 = "{http://schemas.microsoft.com/office/drawing/2010/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"

# 公式里按运算符处理的字符（预览时近似两侧数学间距）
_MATH_SPACED = {"=", "<", ">", "\u2212", "+", "\u00d7", "\u00b7", "\u00b1",
                "\u2264", "\u2265", "\u2260", "\u2248", "\u2245"}

ap = argparse.ArgumentParser()
ap.add_argument("src")
ap.add_argument("out")
ap.add_argument("--step", type=int, default=None,
                help="只渲染步号 <= K 的对象（检查逐步动画中间态）")
ap.add_argument("--no-math", action="store_true",
                help="公式按线性文本显示，便于对照")
args = ap.parse_args()

SRC = Path(args.src)
OUT = Path(args.out)
OUT.mkdir(parents=True, exist_ok=True)
prs = Presentation(str(SRC))
PX = 96 / 914400  # EMU -> px at 96dpi


def px(v):
    return round(float(v) * PX, 2)


def visible(name):
    if args.step is None:
        return True
    m = re.match(r"^s\d+_(\d+)$", name or "")
    return (int(m.group(1)) <= args.step) if m else True


def _omml_text(el):
    """线性化（--no-math 或降级用）。"""
    tag = el.tag.split("}")[-1]
    if tag == "t":
        return el.text or ""
    if tag == "f":
        num = el.find(M + "num")
        den = el.find(M + "den")
        return "(%s)/(%s)" % (_omml_text(num), _omml_text(den))
    if tag == "sSup":
        return _omml_text(el.find(M + "e")) + "^" + _omml_text(el.find(M + "sup"))
    if tag == "sSub":
        return _omml_text(el.find(M + "e")) + "_" + _omml_text(el.find(M + "sub"))
    if tag == "sSubSup":
        return (_omml_text(el.find(M + "e")) + "_" + _omml_text(el.find(M + "sub"))
                + "^" + _omml_text(el.find(M + "sup")))
    if tag == "rad":
        return "√(" + _omml_text(el.find(M + "e")) + ")"
    return "".join(_omml_text(c) for c in el)


def _omml_html(el):
    tag = el.tag.split("}")[-1]
    if tag == "r":
        txt = "".join(t.text or "" for t in el.iter(M + "t"))
        nor = el.find(M + "rPr/" + M + "nor") is not None
        if not txt:
            return ""
        esc = html.escape(txt)
        rpr = el.find(A + "rPr")
        style = ""
        if rpr is not None and rpr.get("sz"):
            # a:rPr@sz 是 1/100 磅；画布 96dpi，px = pt * 4/3
            style += f"font-size:{float(rpr.get('sz')) / 100 * 4 / 3:g}px;"
        if rpr is not None:
            if rpr.get("b") == "1":
                style += "font-weight:700;"
            fill = rpr.find(A + "solidFill")
            if fill is not None:
                clr = fill.find(A + "srgbClr")
                if clr is not None and clr.get("val"):
                    style += f"color:#{clr.get('val')};"
        if txt in _MATH_SPACED:
            # 近似 PowerPoint 公式运算符两侧的数学间距（二元/关系符）
            style += "margin:0 0.20em;"
        if nor or not any(ch.isalpha() and ord(ch) < 128 for ch in txt):
            style += "font-style:normal"
        else:
            style += "font-style:italic"
        return f'<span style="{style}">{esc}</span>'

    if tag == "f":
        num = "".join(_omml_html(c) for c in el.find(M + "num"))
        den = "".join(_omml_html(c) for c in el.find(M + "den"))
        return (
            '<span style="display:inline-flex;flex-direction:column;vertical-align:middle;'
            'line-height:1.05;text-align:center;font-size:0.86em;margin:0 0.12em">'
            f'<span style="border-bottom:1px solid currentColor;padding:0 2px">{num}</span>'
            f'<span style="padding:0 2px">{den}</span></span>'
        )
    if tag == "sSup":
        return (_omml_html(el.find(M + "e")) + '<sup style="font-size:0.72em">'
                + _omml_html(el.find(M + "sup")) + "</sup>")
    if tag == "sSub":
        return (_omml_html(el.find(M + "e")) + '<sub style="font-size:0.72em">'
                + _omml_html(el.find(M + "sub")) + "</sub>")
    if tag == "sSubSup":
        return (_omml_html(el.find(M + "e")) + '<sub style="font-size:0.72em">'
                + _omml_html(el.find(M + "sub")) + "</sub>"
                + '<sup style="font-size:0.72em">'
                + _omml_html(el.find(M + "sup")) + "</sup>")
    if tag == "rad":
        inner = "".join(_omml_html(c) for c in el.find(M + "e"))
        return ('√<span style="border-top:1px solid currentColor;padding:0 2px">'
                + inner + "</span>")
    return "".join(_omml_html(c) for c in el)


def render_omml(el):
    if args.no_math:
        return "".join(html.escape(_omml_text(el)) for _ in [el])
    body = "".join(_omml_html(c) for c in el)
    return ('<span class="omath" style="font-family:\'Cambria Math\',\'STIX Two Math\','
            '"PingFang SC",serif;white-space:nowrap">' + body + "</span>")


def render_text(shape):
    tf = shape.text_frame
    paras = []
    for p in tf.paragraphs:
        ls = p.line_spacing if p.line_spacing else 1.2
        align = {1: "left", 2: "center", 3: "right"}.get(
            int(p.alignment) if p.alignment is not None else 1, "left")
        runs = []
        for child in p._p:
            if child.tag == A + "r":
                rPr = child.find(A + "rPr")
                sz = 18.0
                if rPr is not None and rPr.get("sz"):
                    sz = float(rPr.get("sz")) / 100.0
                b = rPr is not None and rPr.get("b") == "1"
                col = "#181818"
                if rPr is not None:
                    fill = rPr.find(A + "solidFill")
                    if fill is not None:
                        clr = fill.find(A + "srgbClr")
                        if clr is not None and clr.get("val"):
                            col = "#" + clr.get("val")
                t = child.find(A + "t")
                txt = (t.text or "") if t is not None else ""
                runs.append(
                    f'<span style="font-size:{sz * 4 / 3:g}px;font-weight:{700 if b else 400};'
                    f'color:{col}">{html.escape(txt)}</span>')
            elif child.tag == A14 + "m":
                runs.append(render_omml(child))
            elif child.tag == A + "br":
                runs.append("<br>")
        if not runs:
            runs.append("<span>&nbsp;</span>")
        paras.append(
            f'<p style="margin:0;text-align:{align};line-height:{ls * 1.2:.2f}">'
            f'{"".join(runs)}</p>')
    return "".join(paras)


def color_of_line(sh):
    try:
        return "#%s" % sh.line.color.rgb
    except Exception:
        return "#181818"


def slide_html(slide, idx):
    w = px(prs.slide_width)
    h = px(prs.slide_height)
    parts = []
    lines = []
    for sh in slide.shapes:
        if not visible(sh.name):
            continue
        x, y = px(sh.left), px(sh.top)
        sw, shh = px(sh.width), px(sh.height)
        if sh.shape_type == 13 or sh.__class__.__name__ == "Picture":
            try:
                img = sh.image
                fp = OUT / f"_img_{idx}_{sh.shape_id}.{img.ext}"
                fp.write_bytes(img.blob)
                parts.append(
                    f'<img class="obj" data-name="{html.escape(sh.name)}" src="{fp.name}" '
                    f'style="left:{x}px;top:{y}px;width:{sw}px;height:{shh}px">')
            except Exception as e:
                parts.append(f"<div>IMG ERR {e}</div>")
            continue
        if sh.shape_type is not None and "Connector" in sh.__class__.__name__:
            spPr = sh._element.spPr
            xfrm = spPr.find(A + "xfrm")
            fh = xfrm.get("flipH") == "1" if xfrm is not None else False
            fv = xfrm.get("flipV") == "1" if xfrm is not None else False
            x1, y1, x2, y2 = x, y, x + sw, y + shh
            if fh:
                x1, x2 = x2, x1
            if fv:
                y1, y2 = y2, y1
            col = color_of_line(sh)
            try:
                lw = sh.line.width.pt if sh.line.width else 1
            except Exception:
                lw = 1
            lines.append(f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" '
                         f'stroke="{col}" stroke-width="{lw}"/>')
            continue
        if not sh.has_text_frame or not sh.text_frame.text.strip():
            # 只有公式、没有普通文本的文本框也要渲染
            if not (sh.has_text_frame and any(
                    c.tag == A14 + "m" for c in sh.text_frame._txBody.iter(A14 + "m"))):
                continue
        parts.append(
            f'<div class="obj txt" data-name="{html.escape(sh.name)}" data-h="{shh}" '
            f'style="left:{x}px;top:{y}px;width:{sw}px">'
            f'{render_text(sh)}</div>')
    svg = f'<svg class="lines" width="{w}" height="{h}" viewBox="0 0 {w} {h}">{"".join(lines)}</svg>'
    page = f"""<!doctype html><html><head><meta charset="utf-8"><style>
html,body{{margin:0;padding:0;background:#fff}}
.stage{{position:relative;width:{w}px;height:{h}px;overflow:hidden;background:#fff;
font-family:"PingFang SC","Microsoft YaHei",sans-serif;color:#181818}}
.obj{{position:absolute}}
.txt p{{white-space:pre-wrap;word-break:break-word}}
.lines{{position:absolute;left:0;top:0;pointer-events:none}}
</style></head><body><div class="stage" data-step="{args.step if args.step is not None else 'all'}">{svg}{''.join(parts)}</div>
<script>
window.__overflow=[];
document.querySelectorAll('.txt').forEach(function(el){{
  // 与 PPT 里分配的文本框高度（data-h）比较：实际排版更高就是会溢出压到下一步
  var boxH=parseFloat(el.dataset.h);
  var realH=el.getBoundingClientRect().height;
  if(realH>boxH+4){{ window.__overflow.push(el.dataset.name+':'+Math.round(boxH)+'->'+Math.round(realH)); }}
}});
document.body.setAttribute('data-overflow', window.__overflow.join(' | '));
</script></body></html>"""
    return page


for i, slide in enumerate(prs.slides, 1):
    (OUT / f"slide_{i:02d}.html").write_text(slide_html(slide, i), encoding="utf-8")
print("rendered", len(prs.slides._sldIdLst), "slides to", OUT,
      "(step=%s)" % (args.step if args.step is not None else "all"))
