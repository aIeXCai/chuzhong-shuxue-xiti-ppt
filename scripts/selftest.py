#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""回归自检：锁住三类历史坑（公式字号单位 / 预览度量 / 公式宽度估算）与门禁本身。

用法::

    python3 scripts/selftest.py

背景（见 references/pitfalls.md 第 39–41 条）：
- 第 39 条：PPT 公式 a:rPr@sz 单位是 1/100 磅，写成 Word 的半磅 size*2 会得到
  0.26pt 非法值 → PowerPoint/WPS 回退 18pt，公式被放大后折行压住下一条；
- 第 40 条：预览脚本原先把 pt 当 px 画（小 25%）且忽略公式字号，导致目检看不出来；
- 第 41 条：行宽估算原先把公式当等宽字符，低估后少算 1 行。

本脚本只做快速断言（几秒内跑完），不改任何文件；返回码 0 全过、1 有失败。
改 omml.py / pptx_preview.py / 模板估算函数后，先跑本脚本再重建课件。
"""
import ast
import re
import subprocess
import sys
import tempfile
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TEMPLATE = ROOT / "assets" / "templates" / "build_ppt_template.py"
PREVIEW = SCRIPT_DIR / "pptx_preview.py"

if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
M_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"

_results = []


def check(name, cond, detail=""):
    ok = bool(cond)
    _results.append((name, ok))
    print(("PASS  " if ok else "FAIL  ") + name + ("" if ok or not detail else f"   [{detail}]"))
    return ok


def load_width_model():
    """从模板源码里抽取行宽估算函数（模板顶层会执行构建，不能直接 import）。"""
    src = TEMPLATE.read_text(encoding="utf-8")
    tree = ast.parse(src)
    keep_funcs = ("_mw_group", "_mw_atom", "_mw_math", "math_w", "_tokens", "n_lines", "est_h")
    keep_consts = {"_MATH_K", "_MW_REL", "_MW_SYM", "_MW_BIN", "_TALL"}
    body = []
    for node in tree.body:
        if isinstance(node, ast.FunctionDef) and node.name in keep_funcs:
            body.append(node)
        elif isinstance(node, ast.Assign):
            names = [t.id for t in node.targets if isinstance(t, ast.Name)]
            if names and names[0] in keep_consts:
                body.append(node)
    ns = {"re": re}
    exec(compile(ast.Module(body=body, type_ignores=[]), str(TEMPLATE), "exec"), ns)
    missing = [f for f in keep_funcs + ("math_w",) if f not in ns]
    if missing:
        raise RuntimeError(f"模板缺少估算函数: {missing}")
    return ns


def main():
    from omml import pptx_math_xml, omml_xml, pptx_math_element
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from preflight import lint_sizes

    # ---------------- 1. omml 字号单位 ----------------
    for size in (13.0, 13.2, 15.0, 24.0):
        x = pptx_math_xml(r"\frac{1}{2}", size=size)
        szs = re.findall(r'<a:rPr[^>]*\ssz="(\d+)"', x)
        want = int(round(size * 100))
        check(f"omml pptx：{size:g}pt → a:rPr@sz={want}（1/100 磅）",
              szs and all(int(v) == want for v in szs) and min(map(int, szs)) >= 600,
              f"got {szs}")
    y = omml_xml(r"\frac{1}{2}", size=13.2, host="docx")
    vals = re.findall(r'<w:sz w:val="(\d+)"', y)
    check("omml docx：仍用半磅（13.2pt → 26）", vals and set(vals) == {"26"}, f"got {vals}")

    # ---------------- 2. 预览度量（用一张极小课件走真实渲染） ----------------
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        s = prs.slides.add_slide(prs.slide_layouts[6])
        tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(7), Inches(1))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = "解析："
        run.font.size = Pt(13)
        p._p.append(pptx_math_element(r"y=-2x-3", size=13))
        good = td / "tiny.pptx"
        prs.save(str(good))

        out = td / "pv"
        r = subprocess.run([sys.executable, str(PREVIEW), str(good), str(out), "--step", "99"],
                           capture_output=True, text=True)
        check("pptx_preview 能渲染小型课件", r.returncode == 0, (r.stderr or "")[-200:])
        h = (out / "slide_01.html").read_text(encoding="utf-8") if r.returncode == 0 else ""
        n13 = h.count("font-size:17.3333px")
        check("预览正文 13pt → 17.3333px（pt×4/3，96dpi）", n13 >= 1, f"count={n13}")
        check("预览公式读 a:rPr@sz 同样换算（与正文一致，不再固定字号）", n13 >= 2, f"count={n13}")
        check("预览不再把 pt 直接当 px（无 font-size:13px）", "font-size:13px" not in h)
        # data-overflow 由页面内脚本运行时写到 body 上，静态 HTML 里只有 setAttribute 调用
        check("预览页带 data-h 与运行时写入 data-overflow 的脚本",
              'data-h=' in h and "setAttribute('data-overflow'" in h and "window.__overflow" in h)

        # ---------------- 3. 门禁 lint 自测 ----------------
        ok_res = lint_sizes(Presentation(str(good)))
        check("preflight.lint_sizes：正常公式字号应 PASS", not ok_res["fails"] and ok_res["n_formula"] > 0,
              str(ok_res["fails"][:2]))

        for mr in s._element.iter(M_NS + "r"):
            rpr = mr.find(A_NS + "rPr")
            if rpr is not None:
                rpr.set("sz", "26")           # 复现历史错误：0.26pt
        bad = td / "bad.pptx"
        prs.save(str(bad))
        bad_res = lint_sizes(Presentation(str(bad)))
        check("preflight.lint_sizes：sz=26（历史错误）必须报 FAIL",
              any("26" in f for f in bad_res["fails"]), str(bad_res["fails"][:2]))

    # ---------------- 4. 行宽 / 行高模型 ----------------
    ns = load_width_model()
    cases = [
        ("把 $M(-2,1)$ 代入 $y=kx-3$：$1=-2k-3$，∴ $k=-2$，解析式为 $y=-2x-3$",
         7.2, 13.0, 1, "截图样本 13pt / 7.2in → 1 行"),
        (r"$S_{\triangle MOB}=\frac{1}{2}\cdot OB\cdot |x_M|=\frac{1}{2}\times 3\times 2=3$"
         "（以 $OB$ 为底，高是 $M$ 到 $y$ 轴的距离）",
         7.2, 13.0, 1, "长公式行 13pt / 7.2in → 1 行"),
        ("设 $a(x-2)^2=ax^2-4ax+4a$，对比系数：$-4a=4$，$c=4a$，∴ $a=-1$，$c=-4$",
         7.30, 15.2, 2, "校准样本 15.2pt / 7.3in → 2 行"),
    ]
    for txt, w, size, want, label in cases:
        got = ns["n_lines"](txt, w, size)
        check(f"行宽模型：{label}", got == want, f"got {got}")
    mw = ns["math_w"]("y=-2x-3")
    check("公式段按 OMML 占宽计（$y=-2x-3$ 宽于 8 个等宽字符）", mw > 8 * 0.52, f"{mw:.2f}em")
    check("含分式行按 1.9 倍行高估（est_h 更高）",
          ns["est_h"](r"$\frac{1}{2}$", 7.2, 13.0) > ns["est_h"]("$1/2$", 7.2, 13.0))

    failed = [n for n, ok in _results if not ok]
    print(f"\n== {len(_results) - len(failed)}/{len(_results)} 通过")
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
