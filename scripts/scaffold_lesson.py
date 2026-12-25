#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""新建一个数学习题讲评课件工程目录。

用法::

    python3 scaffold_lesson.py ../我的讲评课 --title "九上期末模拟卷讲评"

生成::

    我的讲评课/
      build_ppt.py          极简风 PPT 骨架（5 页示例：封面→题→题干页→第(1)问→第(2)问）
      make_plan.py          由 build/inventory.json 生成 build/plan.json 的点击计划
      omml.py               PPT 原生公式（`$...$`）生成器副本
      expect.json           审计声明（每页点击数 + 关键文本首现步次）
      assets/figs/p*.png    示例分层辅助图；替换成真实题目辅助图
      assets/orig/          原卷配图（从 docx 的 word/media 抽取）
      build/ dist/ html/    中间产物 / 成品 / 离线交互 HTML
"""
import argparse
import shutil
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parent.parent
TPL = SKILL_DIR / "assets" / "templates"
TK = SKILL_DIR / "scripts"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("target", help="工程目录（不存在则创建）")
    ap.add_argument("--title", default="习题讲评", help="课件大标题")
    args = ap.parse_args()

    root = Path(args.target).resolve()
    if root.exists() and any(root.iterdir()):
        raise SystemExit(f"目标目录已存在且非空：{root}")
    for rel in ("assets/figs", "assets/orig", "build", "dist", "html"):
        (root / rel).mkdir(parents=True, exist_ok=True)

    (root / "build_ppt.py").write_text(
        (TPL / "build_ppt_template.py").read_text(encoding="utf-8").replace("«TITLE»", args.title),
        encoding="utf-8")
    (root / "make_plan.py").write_text(
        (TPL / "make_plan_template.py").read_text(encoding="utf-8"), encoding="utf-8")
    (root / "expect.json").write_text(
        (TPL / "expect_template.json").read_text(encoding="utf-8"), encoding="utf-8")
    # 复制 OMML 生成器，工程内 `$...$` 公式不依赖外部路径
    shutil.copyfile(TK / "omml.py", root / "omml.py")
    for f in (TPL / "figs").glob("*.png"):
        shutil.copyfile(f, root / "assets" / "figs" / f.name)

    print(f"已创建：{root}")
    print("""
下一步：
1) 改 build_ppt.py：题型内容、页数 TOTAL、每页 s{页}_{步} 文本与 fig_layers 图层。
2) 用 fig_kit.py 生成辅助图到 assets/figs/{stem}_k.png（k=0 底图，k>=1 透明层）。
3) 同步改 make_plan.py 的 CUES 与 expect.json（先跑 inventory 抄实际文字；公式片段不进 inventory 文本，键选中文短语）。
4) 构建与审计（PY 需带 python-pptx）：
   PY=<python3>; ST=~/.workbuddy/skills/lazyteach/scripts
   $PY build_ppt.py
   $PY $ST/classroom.py build/base.pptx --report build/inventory.json
   $PY make_plan.py                       # 会校验每步文字+图层同步与 CUES 覆盖
   $PY $ST/classroom.py build/base.pptx --plan build/plan.json --build dist/课件.pptx --report build/check.json
   $PY $ST/classroom.py dist/课件.pptx --plan expect.json --report build/audit.json
5) 近似渲染目检：$PY <skill>/scripts/pptx_preview.py dist/课件.pptx /tmp/prev
   按步检查：加 --step K（只显示 ≤K 步；如 --step 2）
   交互页从 <skill>/assets/templates/interactive_skeleton.html 复制到 html/。
""")


if __name__ == "__main__":
    main()
