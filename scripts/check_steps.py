#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""检查每一步“文字 + 辅助图层”是否同步。

用法::

    python3 check_steps.py build/inventory.json

规则：对每个 `s{页}_{步号}`，对象里必须同时出现
- kind == "sp" 且 text 非空（文字），以及
- kind == "pic"（辅助图叠加层）。
单边缺失打印明细并返回 1。
"""
import json
import re
import sys
from collections import defaultdict

STEP_RE = re.compile(r"^s(\d+)_(\d+)$")


def main(path):
    inv = json.load(open(path, encoding="utf-8"))
    bad = 0
    total = 0
    for row in inv:
        slide = row["slide"]
        groups = defaultdict(list)
        for o in row["objects"]:
            m = STEP_RE.match(o["name"])
            if m and int(m.group(1)) == slide:
                groups[int(m.group(2))].append(o)
        for k in sorted(groups):
            total += 1
            items = groups[k]
            has_text = any(o["kind"] == "sp" and o["text"].strip() for o in items)
            has_pic = any(o["kind"] == "pic" for o in items)
            if not (has_text and has_pic):
                bad += 1
                miss = []
                if not has_text:
                    miss.append("文字")
                if not has_pic:
                    miss.append("图层")
                print(f"[不同步] slide {slide} step {k}: 缺{'、'.join(miss)}")
    if bad:
        print(f"结果：{bad}/{total} 步不同步（每一步都应有文字 sp 与图层 pic）")
        return 1
    print(f"结果：{total} 步全部同步（每步均有文字 + 辅助图层）")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("用法: check_steps.py build/inventory.json")
    raise SystemExit(main(sys.argv[1]))
