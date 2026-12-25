---
name: chuzhong-shuxue-xiti-ppt
description: 把初中数学习题、试卷、模拟卷或错题做成极简风讲评课 PPTX（原生可编辑、公式可编辑）：封面后直接逐题讲，解答题先给题干页（只放题干＋重点圈画＋原图），之后每个小问一页、页顶只放本问题干，单击逐步揭晓解析，每步同步配分层辅助图；几何用 ∵/∴ 规范书写，复杂动点/折叠/最值题可另配单文件离线交互 HTML。适用于“把这份卷子做成讲评 PPT”“讲评课件加辅助线图/函数图像”“数学习题课课件”“错题讲评”等请求；没有现成卷子时也能按年级/范围组卷（有题库优先从题库抽题，无题库才自编并标注）再出讲评课件；交互页按 math-photo-to-offline-html 的规范生成（其规范文档/样例/检查脚本已 vendor 进本 skill）；是 lazyteach 与 math-photo-to-offline-html 的进阶组合。
license: MIT
metadata:
  version: "1.5.0"
agent_created: true
---

# 初中数学习题讲评 PPT

把一份数学卷/习题变成能直接上课的讲评课件：**题干先出 → 学生先说 → 单击揭晓一步 → 图与式同步跟上**。产出原生可编辑 PPTX（公式为 PowerPoint 原生 OMML，上下分数可编辑）；遇到复杂几何动点题再补 1 个单文件离线交互 HTML。

用户本次要求优先。本 skill 继承并组合 `lazyteach`（渐进式披露、单击动画、备注、审计）与 `math-photo-to-offline-html`（单文件离线交互页），把“核题、版式、辅助图、公式、命名协议、审计、交付”固化成一套可复测流程。`math-photo-to-offline-html` 的规范文档、官方验收样例与检查脚本已 vendor 到 `assets/vendor/math-photo-offline-html/`（交互页一律按它的规范生成，`scripts/sync_vendor.py` 可重新同步/校验）。

## 何时用 / 不用

- 用：整卷讲评、专题讲评、错题讲评、把模拟卷/作业做成课件、给已有讲评课件补解析辅助图、给动点题做交互演示。
- 不用：只答疑或只要讲解方案；大型视觉定制类学科课件（回到 `lazyteach`）；只写 Word 讲义/模拟卷（可只取 `references/omml-docx.md` 与 `scripts/omml.py`）。

## 九条原则（必须同时满足）

1. **先核题再动版（开场必问）**：动手前先用 `AskUserQuestion` 问清模式——① 基于已有试卷生成讲解 PPT；② 直接生成习题＋PPT。选 ② 再问“有没有题库/题目来源”：有则只从题库抽题；没有才自动组卷，每题标注「自编」并独立验算、不超纲、先给用户确认卷子。已有试卷时题目全部取自用户给定资料（试卷资料夹/原卷/答题情况），逐题标来源；任何模式都不改设问、分值，先独立算答案、给分点、易错点；学生版与教师版数据一致。
2. **渐进式披露**：首屏只放思考所需材料（题干、原图、选项）；每次单击 = 学生能说出的一个推理动作；标题、提示框、图例、备注都不得提前泄题；做对的题整页跳过。
3. **解析必配图**：解析页默认配分层辅助图，随单击逐层出现、与同一步文字同步；覆盖辅助线画法、函数草图、作图/变换痕迹、中间量标注、最终结果图。
4. **极简可读**：默认黑白灰＋一红，一页只讲一件事；封面只留标题与时间，**不写题量统计、流程箭头或“建议 N 分钟”**；**删掉全卷地图/答案速查页**，封面后直接进第 1 题；解答题**题干页只放题干＋重点圈画＋原图**，不放读题提示、给分点或解析（这些挪讲稿备注）。
5. **公式要像数学**：正文数学式写 `$...$`（如 `$\frac{3}{2}$`、`$x^2-3x-4=0$`、`$\sqrt{21}$`），由 `build_ppt.py` 转成原生 OMML 上下分数/根号/上下标；**禁止把分数写成 `3/2` 行内斜杠**（除非题源原文如此且无法排版）。
6. **题干分层、几何有格式**：解答题/多问题先给一页题干页（完整题干＋圈重点＋原图）；之后**每个小问一页**，页顶用 `subq_strip()` 只放本问的题干，**不再每页重复整段题干**（整段题干条会被 OMML 行高撑开、压住解析）。几何证明一律用 `∵ … ∴ …`、理由放括号，**不用 ①②③ / 1234 / → 引导推理**。
7. **动点配交互**：复杂的动点/最值/折叠/参数联动题，1 题 1 个单文件离线 HTML；坐标方向、字母位置与学生原卷图一致；数值由公式实时算出。
8. **可编辑交付**：PPTX 文字、图片、线条、公式可改；辅助图按层命名；覆盖交付先备份原文件；附 `使用说明.md`。
9. **如实验收**：结构审计、按步渲染、真实放映/真机断网分开报告；未测就说未测；每项检查留记录。

## 工作流

详细命令与检查表见 `references/workflow.md`，先读它。

**第 0 步 · 开场必问（必须实际调用 `AskUserQuestion`，不可替用户默认）**

- **问 1**：“这次做哪一种？”
  - **A 基于已有试卷生成讲解 PPT**：用户已提供卷子/题库文件/错题 → 进下面第 1 步核题；
  - **B 直接生成习题＋PPT**：用户没现成卷子 → 问 2。
- **问 2（仅选 B）**：“有没有可用的题库/题目来源？”
  - **有题库** → 只从题库/资料夹抽题拼卷，逐题标来源；
  - **没有题库** → 自动生成题目（按用户给的年级、知识范围、题型、题量、难度、分值、时长组卷）；每题标「自编」，先给用户确认卷子再进讲评课件。
- **两种模式都要确认**：年级与知识边界、题量/分值/时长、全卷讲评还是只讲错题、是否配交互 HTML、是否要 Word 讲义（师/生版）。

> 用户已在首条消息中明确给出“已有卷子”或“直接出题 + 是否有题库”的答案时，可不再重复问，但要在动手前用一句话复述所选模式与来源约束。

1. **定范围与节奏**：年级、卷面结构、分值、时长、必讲/可跳过；默认骨架：封面 → 题目（选择/填空每题 1 页；解答题按“题干页 → 每个小问一页”分页），**最后一道题讲完即结束**。封面后直接进入第 1 题；**不设题源地图/答案速查页，也不设小结/总结页**（收束语、课后任务写进讲稿备注；用户明确要求时才加）。
2. **核题建表**：抄题（原卷 docx 抽 `word/media` 配图，保持原图编号对应）→ 逐题复核答案/给分/易错 → 写 `expect.json`（每页点击数、关键答案首现步次；键选中文动作短语，见 pitfalls）。
3. **排分镜**：选择/填空每题 1 页（题干＋圈画＋图＋逐步解析）；解答题 1 页题干页＋每个小问 1 页；每一步写“学生发问 → 预期回答 → 图/式变化”；页数多不是问题，过程清楚优先。
4. **做辅助图**：用 `scripts/fig_kit.py` 画分层 PNG：`assets/figs/{stem}_0.png` 不透明底图，`{stem}_k.png`（k≥1）透明叠加层；图内坐标/点标签不用白底 bbox；规则见 `references/aux-figures.md`。
5. **搭 PPT**：从 `assets/templates/build_ppt_template.py` 起步（`scaffold_lesson.py` 建工程）；`steps_col` 的行与 `fig_layers` 的叠加层都用 `s{页码}_{步号}` 命名，同一击多行用 `"same": True`；续页用 `subq_strip`（只放本问题干）；重点圈画写 `{{…}}`；几何用 `∵/∴`；分数公式写 `$...$`。
6. **加动画并审计**：`classroom.py --report` → `make_plan.py`（自动校验同步）→ `classroom.py --plan --build` → `classroom.py --plan expect.json`，返回码必须为 0，`issues` 为空；`scripts/check_steps.py build/inventory.json` 返回 0。
7. **判断交互 HTML**：只对“拖一下就能看清为什么”的动点/折叠/范围/最值题做；先读 vendor 的 `assets/vendor/math-photo-offline-html/SKILL.md`（规范）与 `references/interactive-html.md`（本 skill 约定），用 `interactive_skeleton.html` 起步。
8. **验收交付**：先跑交付门禁 `scripts/preflight.py <dist/*.pptx>`（字号 / 步数 / 预览溢出 / 文本框实际重叠，返回码必须为 0；改了 `omml.py`/`pptx_preview.py`/模板估算函数后先跑 `scripts/selftest.py` 17 项全过）→ `scripts/pptx_preview.py` 逐页近似渲染目检（`--step K` 查每一步中间态；按 96dpi 真实字号渲染，页面 `data-overflow` 列出比分配框高的文本框）→ 放大检查辅助图标签遮挡/底色 → 交付到用户讲义目录 → 写 `使用说明.md`、记日志、推送摘要。

## 脚本速查

```
scripts/
  fig_kit.py           matplotlib 分层几何辅助图工具（canvas/save/line/poly/dot/lab/.../compose）
  pptx_preview.py      PPTX → HTML 近似渲染（--step K 按步；按 96dpi 真实字号、读取 OMML 字号/斜体/颜色/运算符间距；页面 data-overflow 报告超框文本框；配合无头 Chrome）
  check_steps.py       审计每步是否同时有文字 sp 与辅助图 pic
  preflight.py         交付前门禁：字号合法性 + 步数同步 + 预览溢出 + 文本框实际重叠（返回码 0 才可交付；--no-render 只跑静态）
  selftest.py          回归自检（17 项）：锁住公式字号单位/预览度量/行宽模型；改 omml·预览·模板后先跑
  html_probe.py        无头 Chrome 注入合成事件实测 HTML 读数（拖动/滑块/按钮）
  check_offline_html.py 单文件 HTML 离线静态检查（7 项；与 math-photo 源 skill 同一份）
  sync_vendor.py       同步/校验 math-photo-to-offline-html 的 vendor 副本（--check 只比对）
  omml.py              迷你 LaTeX → Word/PPT 原生公式 OMML（含 pptx_math_element）
  docx_preview.py      DOCX（含 OMML）→ HTML 近似渲染
  scaffold_lesson.py   新建讲评工程（复制模板与 omml.py、建目录）
assets/templates/
  build_ppt_template.py / make_plan_template.py / expect_template.json / interactive_skeleton.html / figs/*.png / figs_gen.py（重生成模板配图）
assets/vendor/math-photo-offline-html/
  SKILL.md / example.html / check_offline_html.py / SYNC.json（math-photo 原规范与验收样例，勿手改；用 sync_vendor.py 同步）
references/
  workflow.md  slide-design.md  aux-figures.md  interactive-html.md  omml-docx.md  pitfalls.md
```

**解释器**：先探测再固定变量——`PY` 需有 `pptx`+`docx`（建 PPT）；`MPY` 需有 `matplotlib`（画辅助图），例如 `/opt/miniconda3/bin/python3`。不要默认 `python3` 都有。

## 关键约定（写代码前先对齐）

- **命名协议**：每步出现的文本、辅助图叠加层命名 `s{页码}_{步号}`；常显底图 `fig{页码}base` 不入动画；静态元素随意，但不要占用 `s数字_数字`。
- **同一步多行**：`steps_col` 的 dict 加 `"same": True` 沿用上一步号。
- **辅助图分层**：同一 stem 所有层同画布、同 `xlim/ylim`、同宽度、同 DPI；保存不要用 `bbox_inches="tight"`。
- **数学公式**：`$...$` 内写 `\frac{a}{b}`、`\sqrt{x}`、`x^2`、`\angle`、`\triangle`、`\perp`、`\because`、`\therefore` 等；公式不进 `inventory.json` 文本，`expect.json` 的键选同句中文短语。**公式字号**：pptx 里 `m:r` 的 `a:rPr@sz` 单位是 1/100 磅（`scripts/omml.py` 已按 `size*100` 写；写成 `size*2` 会得到 26=0.26pt 非法值，PowerPoint/WPS 回退 18pt，公式被放大 1.38 倍而挤行重叠）。**行宽估算**：模板 `n_lines()` 把 `$...$` 段按 `_math_w()` 的 OMML 实际宽度（字母 0.6em、二元/关系符含间距约 1.1~1.2em、分式/根号单独算）计入并留 4% 余量，不再按等宽字符粗估；改版式后以 `warnings: none` + 预览无错位为准。
- **几何格式**：证明/推理列用 `∵ … ∴ …`，理由括号内；不用 ①②③/1234/→；辅助线写在第一行。代数步骤同理，用“∴ / ，得 / 即”连接，不写 ①②③ 步骤号、不用 →。
- **题干分层**：题干页只放完整题干＋`{{…}}` 圈重点＋原图；续页顶部 `subq_strip(s, "<本问题干>", label="第 (1) 问")`，固定占用 y=1.36–2.38，正文/配图从 2.48 起排；**不要把整段题干贴到每页**；每个小问一页。
- **重点圈画**：`{{…}}` 在 `T()` 里渲染为红色加粗，可包公式（`{{$AB=AC$}}`）；只圈条件/关键词，不圈结论，不整段刷红。
- **字形**：matplotlib 用 `Hiragino Sans GB`（Mac）或 `Microsoft YaHei`；普通文本不要写 `− ½ ✓ ✗ ▱`（`fig_kit.lab` 已自动替换 `−/½/①/✓/✗`），数学符号放进 `$...$`。
- **标注底色**：函数曲线/几何图上的点标签不要 `bbox=True`（白底会盖住曲线），移到空白处或图外。
- **HTML**：单文件内联；JS 注释只写 `/* */`；不用 `createElementNS`；坐标方向与原卷一致；提供 `#参数=值&show=1` 深链；**图形必须封顶**（`#fig{width:100%;height:min(68vh,640px)}` + `.stage{max-width:820px}`，不能只写 `height:auto`）；播放用 `requestAnimationFrame` 按真实时间折算（不用 `setInterval`）；推导面板用 ∵/∴、不写 ①②③/→。
- **备注**：`build_ppt.py` 里只写教师视角的发问/预期回答/易错点；带编号的“第N次单击”由 `classroom.py` 自动生成，不要手写。

## 验收红线（未过不交付）

- `classroom.py --plan expect.json` 返回 0 且 `issues` 为空；首屏无 `s{页}_*` 对象；提示框/标题/图例不泄题。
- `make_plan.py` 与 `scripts/check_steps.py build/inventory.json` 返回 0：每一步“文字＋辅助图层”同步。
- `expect.json` 的 `first` 文本抄自 `build/inventory.json` 的实际文字，唯一匹配且首现步次正确；不含公式片段。
- 封面极简；**无答案速查页、无小结/总结页**（讲完最后一题即止）；解答题题干页只有题干＋圈画＋原图；续页只有本问题干条、与正文不重叠（`subq_strip` 返回 2.48 起排）；解答步骤无 ①②③ 编号/→ 箭头、用 ∵/∴。
- 每张辅助图合成终态后放大看过：标签不压线、不被曲线/圆弧遮挡、**无白底标签盖曲线**、无缺字形、不被裁边。
- 逐页用（修正后的）`pptx_preview.py` 看真实字号效果：题干/选项/步骤不出现异常折行（如单字或半个词落到下一行、`D` 单独一行）、解析行之间不压字；页面 `data-overflow` 里明显高出分配框（>0.1in）的文本框要改版式，轻微超出（≤0.1in 且下方间距足够）可接受。
- 交付门禁 `scripts/preflight.py <dist/*.pptx>` 总评 PASS、返回码 0（FAIL=0；轻微 WARN ≤0.1in 可接受但须确认下方间距够）；改过 `omml.py` / `pptx_preview.py` / 模板估算函数后先跑 `scripts/selftest.py` 全过再重建。
- `build_ppt.py` 打印 `warnings: none`（steps_col/note/subq_strip 不越界）；题干页标题不提前写解法（如不写“证 SSS”“三线合一”），否则 `expect.json` 首现步次会变 0。
- 每份 HTML：`check_offline_html.py` 7 项全过；`html_probe.py` 至少测 2 个位置读数正确（含折叠/播放按钮、一个命中状态）；复制到交付目录后再测一次；1280×720 与 1440×900 各截一次图确认图形封顶、不超一屏；推导面板无 ①②③。
- `scripts/sync_vendor.py --check` 返回 0（vendor 与 math-photo 源 skill 一致）。
- 交付前备份旧文件；说明里写清未验证项（如“未在真实 PowerPoint/WPS 放映”“未做真机断网/触屏”）。

按需加载：版式 `references/slide-design.md`、辅助图 `references/aux-figures.md`、交互 `references/interactive-html.md`、公式讲义 `references/omml-docx.md`、踩坑 `references/pitfalls.md`。
