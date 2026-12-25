#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""交付前门禁：字号合法性 / 步数同步 / 预览溢出 / 文本框实际重叠。

用法::

    python3 preflight.py deck.pptx [deck2.pptx ...]
    python3 preflight.py v3_xxx/dist/x_v3.pptx            # 自动找 ../build/inventory.json
    python3 preflight.py deck.pptx --inventory build/inventory.json
    python3 preflight.py deck.pptx --no-render            # 只跑静态检查，不调 Chrome

检查项（任一 FAIL 返回码 1，WARN 不影响返回码）：
  1. 字号：所有 a:rPr@sz 必须在 6–96pt（sz 单位 1/100 磅）；公式 run 必须有 sz；
     公式字号不得明显大于同框正文（防回退 18pt 的放大）。
  2. 步数同步：调用 check_steps.py 校验 inventory（每步都要有文字 + 图层）。
  3. 预览溢出：用 pptx_preview.py 渲染 + 无头 Chrome 实测，解析页面 data-overflow，
     文本框实际高度超过分配高度 0.10in 判 FAIL，4px–0.10in 只记 WARN。
  4. 实际重叠：用实测排版高度检测文本框之间是否交叠、是否越出页面底边。

环境变量 CHROME 可覆盖浏览器路径。仅作近似排版检查，不代替真实 PowerPoint/WPS 终检。
"""
import argparse
import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import defaultdict, deque
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path

from lxml import etree
from pptx import Presentation

SCRIPT_DIR = Path(__file__).resolve().parent
PREVIEW = SCRIPT_DIR / "pptx_preview.py"

A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
A14_NS = "{http://schemas.microsoft.com/office/drawing/2010/main}"
M_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"

EMU_PER_IN = 914400.0
PX_PER_IN = 96.0
MIN_SZ, MAX_SZ = 600, 9600        # 6pt ~ 96pt（a:rPr@sz 单位 1/100 磅）
OVERFLOW_FAIL_IN = 0.10           # 超过分配高度 0.10in 判 FAIL
PAGE_H_IN = 7.5
RATIO_WARN = 1.5                  # 公式字号 / 同框正文 的告警倍数

MEASURE_JS = """
<pre id="__m" style="display:none"></pre>
<script>
(function () {
  var out = {overflow: document.body.getAttribute('data-overflow') || '', items: []};
  document.querySelectorAll('.txt').forEach(function (el) {
    var r = el.getBoundingClientRect();
    out.items.push({n: el.dataset.name, h: +r.height.toFixed(2)});
  });
  document.getElementById('__m').textContent = '@@' + JSON.stringify(out) + '@@';
})();
</script>
"""


def pick_chrome():
    cands = []
    if os.environ.get("CHROME"):
        cands.append(os.environ["CHROME"])
    cands += [
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        "/usr/bin/google-chrome", "/usr/bin/chromium", "/usr/bin/chromium-browser",
    ]
    for p in cands:
        if p and Path(p).exists():
            return p
    return None


# --------------------------------------------------------------------------- 1. 字号
def lint_sizes(prs):
    """检查整个 deck 的字号：返回 fails / warns / 统计。"""
    fails, warns = [], []
    sizes, n_formula = [], 0
    for i, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            el = sh._element
            for rpr in el.iter(A_NS + "rPr"):
                sz = rpr.get("sz")
                if sz is None:
                    continue
                try:
                    v = int(sz)
                except ValueError:
                    fails.append(f"slide {i} {sh.name}: a:rPr@sz 非整数 {sz!r}")
                    continue
                sizes.append(v)
                if not (MIN_SZ <= v <= MAX_SZ):
                    fails.append(
                        f"slide {i} {sh.name}: a:rPr@sz={v}（{v / 100:g}pt）超出 "
                        f"{MIN_SZ / 100:g}–{MAX_SZ / 100:g}pt，PowerPoint/WPS 会回退成 18pt")
            fsz, tsz = [], []
            for mr in el.iter(M_NS + "r"):
                n_formula += 1
                rpr = mr.find(A_NS + "rPr")
                if rpr is None or rpr.get("sz") is None:
                    fails.append(f"slide {i} {sh.name}: 公式 run 缺少 a:rPr@sz")
                    continue
                try:
                    fsz.append(int(rpr.get("sz")))
                except ValueError:
                    fails.append(f"slide {i} {sh.name}: 公式 run sz 非整数 {rpr.get('sz')!r}")
            for ar in el.iter(A_NS + "r"):
                rpr = ar.find(A_NS + "rPr")
                if rpr is not None and rpr.get("sz"):
                    try:
                        tsz.append(int(rpr.get("sz")))
                    except ValueError:
                        pass
            if fsz and tsz:
                med_f = sorted(fsz)[len(fsz) // 2]
                med_t = sorted(tsz)[len(tsz) // 2]
                if med_t and med_f > med_t * RATIO_WARN:
                    warns.append(
                        f"slide {i} {sh.name}: 公式字号 {med_f / 100:g}pt 明显大于同框正文 "
                        f"{med_t / 100:g}pt，疑似字号回退被放大")
    return {
        "fails": fails, "warns": warns, "n_formula": n_formula,
        "min_sz": min(sizes) if sizes else None,
        "max_sz": max(sizes) if sizes else None,
    }


# --------------------------------------------------------------------------- 2. 步数
def run_steps(pptx_path, inv_arg):
    """返回 (True/False/None, 摘要)。None 表示跳过。"""
    inv = Path(inv_arg) if inv_arg else None
    if inv is None:
        p = Path(pptx_path).resolve()
        cand = p.parent.parent / "build" / "inventory.json"
        if p.parent.name == "dist" and cand.exists():
            inv = cand
    if inv is None or not inv.exists():
        return None, "未提供 inventory.json（--inventory 或 dist/../build/inventory.json）"
    if str(SCRIPT_DIR) not in sys.path:
        sys.path.insert(0, str(SCRIPT_DIR))
    import check_steps
    buf = StringIO()
    with redirect_stdout(buf):
        rc = check_steps.main(str(inv))
    lines = [l for l in buf.getvalue().splitlines() if l.strip()]
    return rc == 0, (lines[-1] if lines else ("通过" if rc == 0 else "失败"))


# --------------------------------------------------------------------------- 3/4. 预览
def _rendered_text_shapes(slide):
    """与 pptx_preview 的规则一致：有文本或含 a14:m 的文本框才会输出 .txt。"""
    rows = []
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        has_math = any(c.tag == A14_NS + "m" for c in sh.text_frame._txBody.iter(A14_NS + "m"))
        if not sh.text_frame.text.strip() and not has_math:
            continue
        rows.append((sh.name, (
            round(sh.left / EMU_PER_IN, 3), round(sh.top / EMU_PER_IN, 3),
            round(sh.width / EMU_PER_IN, 3), round(sh.height / EMU_PER_IN, 3))))
    return rows


def _dump_measure(chrome, html_file, profile_dir):
    cmd = [chrome, "--headless=new", "--no-sandbox", "--disable-gpu", "--hide-scrollbars",
           "--window-size=1280,720", "--virtual-time-budget=2000",
           f"--user-data-dir={profile_dir}", "--dump-dom", html_file.resolve().as_uri()]
    r = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
    m = re.search(r"@@(.*?)@@", r.stdout, re.S)
    if not m:
        return None
    return json.loads(html.unescape(m.group(1)))


def render_measure(pptx_path, prs, chrome, workdir):
    out = Path(workdir)
    subprocess.run([sys.executable, str(PREVIEW), str(pptx_path), str(out), "--step", "99"],
                   check=True, stdout=subprocess.DEVNULL)
    boxes = {i: _rendered_text_shapes(s) for i, s in enumerate(prs.slides, 1)}
    n = len(prs.slides)

    # 逐页串行 + 失败重试一次：并发启动多个无头 Chrome 在这台机器上会偶发拿不到 DOM
    res = {}
    for i in range(1, n + 1):
        src = (out / f"slide_{i:02d}.html").read_text(encoding="utf-8")
        mf = out / f"m_{i:02d}.html"
        mf.write_text(src.replace("</body>", MEASURE_JS + "</body>"), encoding="utf-8")
        data = None
        for attempt in (0, 1):
            try:
                data = _dump_measure(chrome, mf, out / f"prof_{i:02d}_{attempt}")
            except Exception:
                data = None
            if data is not None:
                break
        res[i] = data
    return res, boxes


def analyze_slide(items, shape_rows):
    """用实测高度检测文本框交叠与越出页面。"""
    q = defaultdict(deque)
    for name, box in shape_rows:
        q[name].append(box)
    boxes = []
    for it in items:
        name = it.get("n")
        if not q[name]:
            continue
        x, y, w, h = q[name].popleft()
        meas = it.get("h", 0) / PX_PER_IN
        bottom = y + max(h, meas)
        boxes.append({"n": name, "x": x, "y": y, "w": w, "h": h, "meas": meas, "bottom": bottom})
    overlaps, offpage = [], []
    for a in boxes:
        if a["bottom"] > PAGE_H_IN - 0.02:
            offpage.append(f"{a['n']} 底部 {a['bottom']:.2f}in 越出页面（{PAGE_H_IN}in）")
        for b in boxes:
            if a is b:
                continue
            if b["y"] > a["y"] + 0.02 and \
                    min(a["x"] + a["w"], b["x"] + b["w"]) - max(a["x"], b["x"]) > 0.5:
                if b["y"] < a["bottom"] - 0.05:
                    overlaps.append(
                        f"{a['n']}(底 {a['bottom']:.2f}) 压到 {b['n']}(顶 {b['y']:.2f})")
    return overlaps, offpage


# --------------------------------------------------------------------------- 主流程
def check_one(pptx_path, inv_arg, chrome, no_render):
    print(f"\n=== {pptx_path}")
    prs = Presentation(str(pptx_path))
    print(f"页数: {len(prs.slides)}")
    fails = warns = 0

    # 1. 字号
    r = lint_sizes(prs)
    if r["fails"]:
        print(f"[字号] FAIL  {len(r['fails'])} 处")
        for f in r["fails"][:20]:
            print("   ", f)
        fails += 1
    else:
        print(f"[字号] PASS  公式 run {r['n_formula']} 个；a:rPr@sz 范围 "
              f"{r['min_sz']}–{r['max_sz']}（{r['min_sz'] / 100:g}–{r['max_sz'] / 100:g}pt）")
    for w in r["warns"]:
        print("    WARN", w)
        warns += 1

    # 2. 步数同步
    ok, msg = run_steps(pptx_path, inv_arg)
    if ok is None:
        print(f"[步数] SKIP  {msg}")
    elif ok:
        print(f"[步数] PASS  {msg}")
    else:
        print(f"[步数] FAIL  {msg}")
        fails += 1

    # 3/4. 预览溢出与重叠
    if no_render or chrome is None:
        print("[预览] SKIP  " + ("--no-render" if no_render else "未找到 Chrome，可用 CHROME 指定"))
        return fails, warns

    work = tempfile.mkdtemp(prefix="preflight_")
    try:
        res, boxes = render_measure(pptx_path, prs, chrome, work)
        ov_fail, ov_warn, overlaps, offpage = [], [], [], []
        for i in range(1, len(prs.slides) + 1):
            data = res.get(i)
            if data is None:
                ov_fail.append(f"slide {i}: 无法获取实测数据（Chrome 失败）")
                continue
            ov = data.get("overflow") or ""
            for name, box_s, real_s in re.findall(r"([^:|]+):(-?\d+)->(-?\d+)", ov):
                diff = int(real_s) - int(box_s)
                if diff / PX_PER_IN > OVERFLOW_FAIL_IN:
                    ov_fail.append(
                        f"slide {i} {name.strip()}: 分配 {box_s}px → 实际 {real_s}px（+{diff}px）")
                elif diff > 0:
                    ov_warn.append(f"s{i} {name.strip()} +{diff}px")
            ovs, offs = analyze_slide(data.get("items", []), boxes.get(i, []))
            overlaps += [f"slide {i} {o}" for o in ovs]
            offpage += [f"slide {i} {o}" for o in offs]
    finally:
        shutil.rmtree(work, ignore_errors=True)

    if ov_fail:
        print(f"[溢出] FAIL  {len(ov_fail)} 处超出分配高度 {OVERFLOW_FAIL_IN:.2f}in")
        for x in ov_fail[:20]:
            print("   ", x)
        fails += 1
    elif ov_warn:
        print(f"[溢出] WARN  无 >{OVERFLOW_FAIL_IN:.2f}in 超框；轻微 +4px~{OVERFLOW_FAIL_IN * 96:.0f}px 共 "
              f"{len(ov_warn)} 处：{'、'.join(ov_warn)}")
        warns += len(ov_warn)
    else:
        print("[溢出] PASS  无文本框超出分配高度")

    if overlaps or offpage:
        print(f"[重叠] FAIL  {len(overlaps) + len(offpage)} 处")
        for x in (overlaps + offpage)[:20]:
            print("   ", x)
        fails += 1
    else:
        print("[重叠] PASS  实测排版高度不与相邻文本框交叠、未越出页面")
    return fails, warns


def main(argv=None):
    ap = argparse.ArgumentParser(description="课件交付前门禁：字号 / 步数 / 预览溢出 / 文本框重叠")
    ap.add_argument("pptx", nargs="+", help="一份或多份 pptx")
    ap.add_argument("--inventory", help="check_steps 用的 inventory.json（仅单份课件时指定）")
    ap.add_argument("--no-render", action="store_true", help="跳过预览渲染，只跑字号与步数")
    a = ap.parse_args(argv)
    if a.inventory and len(a.pptx) > 1:
        ap.error("--inventory 只配一份课件；多份时请用 dist/../build/inventory.json 自动查找")
    chrome = pick_chrome()
    total_f = total_w = 0
    for p in a.pptx:
        if not Path(p).exists():
            print(f"\n=== {p}\n找不到文件")
            total_f += 1
            continue
        f, w = check_one(p, a.inventory, chrome, a.no_render)
        total_f += f
        total_w += w
    print(f"\n== 总评: {'FAIL' if total_f else 'PASS'}  FAIL={total_f} WARN={total_w}")
    return 1 if total_f else 0


if __name__ == "__main__":
    raise SystemExit(main())
