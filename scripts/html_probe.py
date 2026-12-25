#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""无头 Chrome 实测交互 HTML：注入合成事件 + 读取页面读数。

用法::

    python3 html_probe.py 第7题_将军饮马_离线交互.html --hash "t=0.80" \
        --js "log('sum', text('vSum')); log('state', cls('state'));"

    python3 html_probe.py lesson.html --js-file /tmp/probe.js

可用的 JS 辅助（直接写进 --js / --js-file）:
    log(k, v)                 记录一行
    text(id) / cls(id) / attr(id, 'opacity')
    fire(type, x, y)         在图 #fig 的 SVG 用户坐标 (x,y) 派发 pointer 事件
    drag(x1, y1, x2, y2)     pointerdown → pointermove → pointerup
    setRange(id, val)        写滑块并触发 input/change
    click(id)                点击按钮

只依赖 Python 标准库与本机 Chrome/Chromium。输出形如 `TEST: k=v`，
`HTML 实际打开` 与“静态检查”是两件事：本脚本成功才说明页面脚本真的跑了。
"""
import argparse
import html
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HARNESS = r"""
<div id="testout" style="display:none"></div>
<script>
(function () {
  window.__probeOut = [];
  window.onerror = function (m) { window.__probeOut.push("JSERROR=" + m); };
  function log(k, v) { window.__probeOut.push(k + "=" + v); }
  function el(id) { return document.getElementById(id); }
  function text(id) { var e = el(id); return e ? String(e.textContent).replace(/\s+/g, " ").trim() : "[missing:" + id + "]"; }
  function cls(id) { var e = el(id); return e ? e.className : "[missing:" + id + "]"; }
  function attr(id, a) { var e = el(id); return e ? e.getAttribute(a) : "[missing:" + id + "]"; }
  function fire(type, x, y, id) {
    var svg = el(id || "fig");
    if (!svg || !svg.getScreenCTM) { log("ERR", "no svg #" + (id || "fig")); return; }
    var p = svg.createSVGPoint(); p.x = x; p.y = y;
    var sp = p.matrixTransform(svg.getScreenCTM());
    var ev = new PointerEvent(type, {
      clientX: sp.x, clientY: sp.y, bubbles: true, cancelable: true,
      pointerId: 1, pointerType: "mouse", isPrimary: true,
      buttons: type === "pointerup" ? 0 : 1
    });
    svg.dispatchEvent(ev);
  }
  function drag(x1, y1, x2, y2, id) {
    fire("pointerdown", x1, y1, id);
    fire("pointermove", x2, y2, id);
    fire("pointerup", x2, y2, id);
  }
  function setRange(id, val) {
    var e = el(id); e.value = String(val);
    e.dispatchEvent(new Event("input", { bubbles: true }));
    e.dispatchEvent(new Event("change", { bubbles: true }));
  }
  function click(id) { var e = el(id); if (e) e.click(); else log("ERR", "no #" + id); }
  window.addEventListener("load", function () {
    try {
__USER_JS__
    } catch (e) {
      window.__probeOut.push("JSERROR=" + (e && e.message ? e.message : e));
    }
    document.getElementById("testout").textContent = window.__probeOut.join("\n");
  });
})();
</script>
</body>"""


def find_chrome():
    cands = [os.environ.get("CHROME"), os.environ.get("CHROME_PATH"),
             "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
             "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
             "/Applications/Chromium.app/Contents/MacOS/Chromium",
             shutil.which("google-chrome"), shutil.which("google-chrome-stable"),
             shutil.which("chromium"), shutil.which("chromium-browser"),
             shutil.which("msedge")]
    for c in cands:
        if c and Path(c).exists():
            return c
    return None


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("html", help="单文件交互 HTML")
    ap.add_argument("--hash", default="", help="追加到 URL 的定位参数，如 't=0.80&show=1'")
    ap.add_argument("--js", default="", help="注入的测试 JS（可用 log/text/fire/drag/setRange/click）")
    ap.add_argument("--js-file", help="从文件读测试 JS")
    ap.add_argument("--timeout", type=int, default=30)
    args = ap.parse_args()

    js = Path(args.js_file).read_text(encoding="utf-8") if args.js_file else args.js
    src = Path(args.html).read_text(encoding="utf-8")
    if src.count("</body>") != 1:
        print("ERROR: HTML 必须有且只有一个 </body>")
        return 2
    page = src.replace("</body>", HARNESS.replace("__USER_JS__", js), 1)

    tmp = Path(tempfile.mkdtemp(prefix="htmlprobe_")) / "probe.html"
    tmp.write_text(page, encoding="utf-8")
    chrome = find_chrome()
    if not chrome:
        print("ERROR: 未找到 Chrome/Chromium/Edge，可设环境变量 CHROME")
        return 2
    url = tmp.as_uri() + (("#" + args.hash.lstrip("#")) if args.hash else "")
    cmd = [chrome, "--headless=new", "--no-sandbox", "--disable-gpu",
           "--in-process-gpu", "--hide-scrollbars",
           "--virtual-time-budget=3000", "--dump-dom", url]
    try:
        dom = subprocess.run(cmd, capture_output=True, text=True,
                             timeout=args.timeout).stdout
    except subprocess.TimeoutExpired:
        print("ERROR: Chrome 超时")
        return 3
    m = re.search(r'<div id="testout"[^>]*>(.*?)</div>', dom, re.S)
    if not m:
        print("ERROR: 页面未产出 testout（脚本可能未执行或 HTML 结构异常）")
        return 3
    body = html.unescape(m.group(1)).strip()
    if not body:
        print("TEST: (无输出) 检查 --js 是否写入了 log()")
        return 1
    for line in body.splitlines():
        print("TEST:", line)
    return 1 if "JSERROR=" in body or "ERR=" in body else 0


if __name__ == "__main__":
    sys.exit(main())
