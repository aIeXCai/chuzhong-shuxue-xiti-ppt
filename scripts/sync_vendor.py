# -*- coding: utf-8 -*-
"""把 math-photo-to-offline-html 的规范与样例同步进本 skill 的 vendor 目录。

背景：单文件离线交互页的规范来自 skill `math-photo-to-offline-html`。
它的 `scripts/check_offline_html.py` 与本 skill 的 `scripts/check_offline_html.py`
是同一份文件；`SKILL.md` 与官方验收样例（含 height:min(68vh,690px) 封顶、
render(state) 单点更新、innerHTML 模板拼 SVG）需要 vendor 到
`assets/vendor/math-photo-offline-html/`，这样交互页任何时候都能按原规范还原。

用法::

    python3 scripts/sync_vendor.py --check    # 只比对，不写文件；有漂移返回 1
    python3 scripts/sync_vendor.py            # 从源 skill 重新拷贝并更新 SYNC.json

源路径默认 `~/.workbuddy/skills/math-photo-to-offline-html`，可用 `--src` 覆盖。
"""
import argparse
import hashlib
import json
import os
import shutil
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
VENDOR = os.path.join(ROOT, "assets", "vendor", "math-photo-offline-html")
DEFAULT_SRC = os.path.expanduser("~/.workbuddy/skills/math-photo-to-offline-html")

# vendor 文件名 -> 源 skill 内的相对路径
FILES = {
    "SKILL.md": "SKILL.md",
    "example.html": os.path.join("examples", "九年级二次函数压轴题-离线交互课件.html"),
    "check_offline_html.py": os.path.join("scripts", "check_offline_html.py"),
}


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def main():
    ap = argparse.ArgumentParser(description="同步/校验 math-photo-to-offline-html 的 vendor 副本")
    ap.add_argument("--check", action="store_true", help="只校验，不写文件")
    ap.add_argument("--src", default=DEFAULT_SRC, help="math-photo-to-offline-html 源目录")
    args = ap.parse_args()

    if not os.path.isdir(args.src):
        print("源 skill 不存在：%s" % args.src)
        return 2

    problems = []
    manifest = {"source": args.src, "synced_at": time.strftime("%Y-%m-%d"),
                "files": {}}
    for name, rel in FILES.items():
        src = os.path.join(args.src, rel)
        dst = os.path.join(VENDOR, name)
        if not os.path.isfile(src):
            problems.append("源文件缺失 %s" % src)
            print("MISSING 源  %s" % src)
            continue
        src_sha = sha256(src)
        manifest["files"][name] = {"src": rel, "sha256": src_sha,
                                   "bytes": os.path.getsize(src)}
        if args.check:
            if not os.path.isfile(dst):
                problems.append("vendor 缺失 %s" % dst)
                print("MISSING vendor  %s" % name)
            elif sha256(dst) != src_sha:
                problems.append("vendor 与源不一致 %s" % name)
                print("DRIFT   %s（源 %s / vendor %s）" % (name, src_sha[:12], sha256(dst)[:12]))
            else:
                print("OK      %s  %s" % (name, src_sha[:12]))
        else:
            os.makedirs(VENDOR, exist_ok=True)
            shutil.copyfile(src, dst)
            print("SYNC    %s  %s" % (name, src_sha[:12]))

    if not args.check:
        manifest["source"] = "~/.workbuddy/skills/math-photo-to-offline-html"
        with open(os.path.join(VENDOR, "SYNC.json"), "w", encoding="utf-8") as f:
            json.dump(manifest, f, ensure_ascii=False, indent=2)
        print("SYNC.json 已更新")

    # 顺带核对本 skill scripts/ 里的检查脚本是否仍与源一致
    local = os.path.join(HERE, "check_offline_html.py")
    src_chk = os.path.join(args.src, FILES["check_offline_html.py"])
    if os.path.isfile(local) and os.path.isfile(src_chk):
        if sha256(local) != sha256(src_chk):
            problems.append("scripts/check_offline_html.py 与源不一致（应保持一致）")
            print("DRIFT   scripts/check_offline_html.py 与源不同")
        else:
            print("OK      scripts/check_offline_html.py 与源一致")

    if problems and args.check:
        print("结果：%d 项需要同步（运行 sync_vendor.py 修正）" % len(problems))
        return 1
    print("结果：vendor 就绪")
    return 0


if __name__ == "__main__":
    sys.exit(main())
