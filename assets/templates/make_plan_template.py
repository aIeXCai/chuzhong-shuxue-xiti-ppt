# -*- coding: utf-8 -*-
"""由 build/inventory.json 生成 build/plan.json：每步单击对应一组 s{页}_{步} 对象。

- 先跑：classroom.py build/base.pptx --report build/inventory.json
- 在下面 CUES 里按页写教师话术（每步一句，写发问/追问/预期回答）。
- 脚本会检查：每页步号连续、每步同时有文字(sp)与图层(pic)、CUES 覆盖全部步。
"""
import json
import sys

inv = json.load(open("build/inventory.json", encoding="utf-8"))
by_slide = {x["slide"]: x for x in inv}

# 示例（正式制作请清空后按本套课件重写；不要保留示例句）：
# CUES = {
#     2: ["第一次单击的教师话术…", "第二次单击的教师话术…"],
#     4: ["…", "…", "…", "…"],
# }
CUES = {}


def main():
    if not CUES:
        raise SystemExit(
            "CUES 为空：请先按 build/inventory.json 的步号填写每页每步的教师话术。")

    plan = {}
    for slide, cues in sorted(CUES.items()):
        slide = int(slide)
        row = by_slide.get(slide)
        if row is None:
            raise SystemExit(f"CUES 里的 slide {slide} 不在 inventory 中")
        objs = row["objects"]
        all_steps = sorted({
            int(o["name"].split("_")[1])
            for o in objs
            if o["name"].startswith(f"s{slide}_")
            and o["name"].split("_")[1].isdigit()
        })
        if len(cues) != len(all_steps):
            raise SystemExit(
                f"slide {slide}: CUES {len(cues)} 条，但对象步号 {all_steps} "
                f"共 {len(all_steps)} 步")
        steps = []
        for k, cue in enumerate(cues, 1):
            objs_k = [o for o in objs if o["name"] == f"s{slide}_{k}"]
            if not objs_k:
                raise SystemExit(f"slide {slide} step {k}: no objects")
            ids = [o["id"] for o in objs_k]
            kinds = {o["kind"] for o in objs_k}
            if not ({"sp"} <= kinds and {"pic"} <= kinds):
                raise SystemExit(
                    f"slide {slide} step {k}: 未做到文字+图层同步（现有 kinds={sorted(kinds)}）；"
                    "每一步应同时有文字(sp)与辅助图叠加层(pic)")
            steps.append({"ids": ids, "cue": cue})
        plan[str(slide)] = {"steps": steps}

    # 有动画对象的页（step 对象）必须全部写进 CUES，防止漏页
    for slide, row in by_slide.items():
        has_step = any(o["name"].startswith(f"s{slide}_") for o in row["objects"])
        if has_step and str(slide) not in plan:
            raise SystemExit(f"slide {slide} 有逐步对象但 CUES 未配置")

    json.dump(plan, open("build/plan.json", "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    print("steps per slide:", {k: len(v["steps"]) for k, v in plan.items()})
    print("total clicks:", sum(len(v["steps"]) for v in plan.values()))


if __name__ == "__main__":
    main()
