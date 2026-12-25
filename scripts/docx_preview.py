# -*- coding: utf-8 -*-
"""docx → HTML（含 OMML 公式近似渲染），仅用于本机目检版式。"""
import sys, os, zipfile, base64, re, posixpath
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
V = "{urn:schemas-microsoft-com:vml}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def info(style):
    w = h = None
    if style:
        m = re.search(r"width:\s*([\d.]+)pt", style); w = float(m.group(1)) if m else None
        m = re.search(r"height:\s*([\d.]+)pt", style); h = float(m.group(1)) if m else None
    return w, h


def img_tag(data, w=None, h=None, cls=""):
    s = f'<img src="data:image/png;base64,{base64.b64encode(data).decode()}"'
    if w: s += f' width="{w:.1f}pt"'
    if h: s += f' height="{h:.1f}pt"'
    if cls: s += f' class="{cls}"'
    return s + '/>'


def omml_html(el):
    tag = el.tag.split("}")[-1]
    if tag == "r":
        txt = "".join(t.text or "" for t in el.findall(M + "t"))
        rpr = el.find(M + "rPr")
        nor = rpr is not None and rpr.find(M + "nor") is not None
        italic = (not nor) and any(ch.isascii() and ch.isalpha() for ch in txt)
        cls = "mi" if italic else "mn"
        return f'<span class="{cls}">{esc(txt)}</span>'
    if tag == "sSup":
        return ('<span class="ss">%s<sup>%s</sup></span>'
                % (omml_html(el.find(M + "e")), omml_html(el.find(M + "sup"))))
    if tag == "sSub":
        return ('<span class="ss">%s<sub>%s</sub></span>'
                % (omml_html(el.find(M + "e")), omml_html(el.find(M + "sub"))))
    if tag == "sSubSup":
        return ('<span class="ss">%s<sub>%s</sub><sup>%s</sup></span>'
                % (omml_html(el.find(M + "e")), omml_html(el.find(M + "sub")),
                   omml_html(el.find(M + "sup"))))
    if tag == "f":
        return ('<span class="frac"><span class="num">%s</span>'
                '<span class="den">%s</span></span>'
                % (omml_html(el.find(M + "num")), omml_html(el.find(M + "den"))))
    if tag == "rad":
        return ('<span class="rad"><span class="rs">√</span>'
                '<span class="rc">%s</span></span>' % omml_html(el.find(M + "e")))
    if tag in ("oMath", "e", "num", "den", "sub", "sup", "deg", "oMathPara"):
        return "".join(omml_html(c) for c in el)
    return "".join(omml_html(c) for c in el)


def main(docx, out):
    z = zipfile.ZipFile(docx)
    rels = {}
    rx = ET.fromstring(z.read("word/_rels/document.xml.rels"))
    for e in rx:
        rels[e.get("Id")] = e.get("Target")
    media = {}
    for n in z.namelist():
        if n.startswith("word/media/"):
            media[posixpath.normpath("word/" + posixpath.basename(n))] = z.read(n)
            media[posixpath.basename(n)] = media[posixpath.normpath("word/" + posixpath.basename(n))]

    def get_media(rid):
        t = rels.get(rid, "")
        key = posixpath.normpath("word/" + t) if not t.startswith("/") else t.lstrip("/")
        return media.get(key) or media.get(posixpath.basename(t))

    def para(el, cell=False):
        res = ["<div>"] if cell else ["<p>"]
        for ch in el:
            tag = ch.tag
            if tag == W + "r":
                for r in ch:
                    if r.tag == W + "t":
                        res.append(esc(r.text or ""))
                    elif r.tag == W + "tab":
                        res.append("&emsp;")
                    elif r.tag == W + "br":
                        res.append("<br/>")
                    elif r.tag == W + "object":
                        sh = r.find(V + "shape")
                        if sh is not None:
                            im = sh.find(V + "imagedata")
                            w, h = info(sh.get("style", ""))
                            d = get_media(im.get(R + "id")) if im is not None else None
                            if d: res.append(img_tag(d, w, h, "fml"))
                    elif r.tag == W + "drawing":
                        ex = ch.find(f".//{WP}extent")
                        bl = r.find(f".//{A}blip")
                        d = get_media(bl.get(R + "embed")) if bl is not None else None
                        if d:
                            w = h = None
                            if ex is not None:
                                w = int(ex.get("cx")) / 12700; h = int(ex.get("cy")) / 12700
                            res.append(img_tag(d, w, h, "fig"))
                    elif r.tag == M + "oMath":
                        res.append('<span class="omml">%s</span>' % omml_html(r))
            elif tag == W + "hyperlink":
                for r in ch.iter(W + "t"):
                    res.append(esc(r.text or ""))
            elif tag == M + "oMath":
                res.append('<span class="omml">%s</span>' % omml_html(ch))
        res.append("</div>" if cell else "</p>")
        return "".join(res)

    def walk(el):
        res = []
        for ch in el:
            if ch.tag == W + "p":
                res.append(para(ch))
            elif ch.tag == W + "tbl":
                res.append("<table>")
                for tr in ch.findall(W + "tr"):
                    res.append("<tr>")
                    for tc in tr.findall(W + "tc"):
                        res.append("<td>" + "".join(walk(tc)) + "</td>")
                    res.append("</tr>")
                res.append("</table>")
            elif ch.tag == W + "sdt":
                c = ch.find(W + "sdtContent")
                if c is not None: res.extend(walk(c))
        return res

    body = ET.fromstring(z.read("word/document.xml")).find(W + "body")
    html = """<!doctype html><html><head><meta charset="utf-8"><style>
@page { size: A4; margin: 14mm 13mm; }
body { font-family: "Songti SC","STSong",serif; font-size: 10pt; line-height: 1.55; color:#111; }
p { margin: 2pt 0; text-align: justify; }
img.fml { vertical-align: middle; max-height: 30pt; }
img.fig { max-width: 78%; display: inline-block; }
table { border-collapse: collapse; margin: 4pt 0; font-size: 9pt; }
td { border: 0.5pt solid #888; padding: 2pt 5pt; vertical-align: middle; }
td div { margin:0; }
.omml { font-family: "Times New Roman","Cambria Math",serif; font-size: 1.02em; white-space: nowrap; }
.omml .mi { font-style: italic; }
.omml .frac { display: inline-block; vertical-align: -0.48em; text-align: center; margin: 0 1px; line-height: 1.12; }
.omml .frac > .num { display: block; padding: 0 2px; border-bottom: 0.7pt solid #000; }
.omml .frac > .den { display: block; padding: 0 2px; }
.omml .rad { white-space: nowrap; }
.omml .rad .rc { border-top: 0.7pt solid #000; padding: 0 1px 0 2px; margin-left: -1px; }
.omml sup { font-size: 68%; vertical-align: super; line-height: 0; }
.omml sub { font-size: 68%; vertical-align: sub; line-height: 0; }
</style></head><body>""" + "\n".join(walk(body)) + "</body></html>"
    open(out, "w", encoding="utf-8").write(html)
    print("wrote", out, len(html))


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
