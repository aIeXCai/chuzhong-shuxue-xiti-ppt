# 端到端流程与命令清单

按顺序执行。每一步有明确产物，前一步没过不要进入下一步。

```bash
SK=~/.workbuddy/skills/chuzhong-shuxue-xiti-ppt
ST=~/.workbuddy/skills/lazyteach/scripts
PY=$(command -v python3)       # 需能 import pptx, docx, lxml, PIL
MPY=$(command -v python3)      # 需能 import matplotlib（本机常为 /opt/miniconda3/bin/python3）
CHROME="/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
```

先探测：`$PY -c "import pptx,docx"`、`$MPY -c "import matplotlib"`，不通就换解释器。

## 0　开场必问（先分支，再动工）

**每次运行都必须先用 `AskUserQuestion` 问清路线，不得替用户默认。**

```
第 1 问：这次做哪一种？
├─ A 基于已有试卷生成讲解 PPT ──→ 用用户提供的卷子/资料夹/错题，逐题标来源，进第 1 步
└─ B 直接生成习题＋PPT ──→ 第 2 问：有没有题库/题目来源？
      ├─ 有题库 ──→ 只从题库/资料夹抽题拼卷，逐题标来源
      └─ 没有题库 ──→ 按用户给的年级、范围、题型、题量、难度、分值、时长自动组卷
```

- 第 2 问之后补齐：年级与知识边界（如“九上期末”，不超纲）、讲评范围（全卷 / 只讲错题）、是否配交互 HTML、是否要师/生版 Word 讲义。
- **模式 B（无题库·自编）**：
  - 每题在卷面/解析里明确标「自编（按 XX 范围）」；**不得编造年份/地区来源**冒充真题。
  - 自编后逐题独立验算：答案唯一、分类讨论不漏解、给分点拆得开、选择题错误项有明确陷阱。
  - 先把题目清单（题号、题型、考点、分值、答案）给用户确认，再写 `expect.json` 进 PPT 流程；用户说“直接做”则一次做完。
- **模式 A / B 有题库**：**只从用户指定资料夹/原卷/题库出题**，不改原题设问与分值（需改分值就注明）；逐题记来源（年份·地区·题号或“专题卷·第N题”），先抽原卷 `word/media` 配图。
- 学科网连接器（xkw）只返回资源标题与详情页链接，**不返回题目正文、不提供下载**；需要真题正文时按 skill 的检索规则走公开页面/资料夹，不能把“连接器搜不到正文”说成“题目不存在”（见 `pitfalls.md` 第 26 条）。
- 用户首条消息已经把模式/题库说清时，不必重复问，但动手前一句话复述所选路线与来源约束。

## 1　核题建表（先算后讲）

1. 抄题干、选项/小问、配图；抽原卷图片：

   ```bash
   unzip -l 卷.docx | grep word/media          # 找图
   # 用 python zipfile 读 word/document.xml 与 rels 对齐，图片按出现顺序抽到 assets/orig/
   ```

2. 独立复核每题：答案、每种解法、易错点、分类讨论是否漏解、给分点拆法（如 6 分：辅助线 1｜全等 3｜等角 1｜结论 1）。
3. 统一术语与顺序（如“四边形 CDEF”按顶点顺序写）；学生版与教师版文字一致。
4. 定分值合计、题号、页面数 `TOTAL`；**不设题源地图/答案速查页**，封面后直接第 1 题。解答题＝1 页题干页＋每小问 1 页；续页顶部只放本问题干条（`subq_strip`），不再整段回看题干。
5. 自编题（模式 B 且无题库）：题干配图若原卷没有，用 `scripts/fig_kit.py` 画题干底图存 `assets/orig/`，风格与辅助图一致；卷面/解析逐题标「自编」。

## 2　建工程

```bash
$PY "$SK/scripts/scaffold_lesson.py" <工程目录> --title "<试卷/专题名>讲评"
cd <工程目录>
```

生成 `build_ppt.py / make_plan.py / expect.json / omml.py / assets/figs / assets/orig / build / dist / html`，并附带示例辅助图与 5 页骨架（封面→选择题→解答题干页→第 (1) 问页→第 (2) 问页，不含小结页）。

## 3　排分镜（页面配方）

每页一行：`上页留下的问题｜首屏内容｜每次单击新增什么及依据｜学生可能的误解｜醒目结论｜下页问题`。

| 卷面部分 | 页数 | 页面内容 |
| --- | --- | --- |
| 封面 | 1 | 只留标题 + 时间/场次一行；**不写“共 N 题/建议 N 分钟/流程箭头”** |
| 选择/填空 | 每题 1 页 | 左：题干（`{{…}}` 圈关键条件）＋选项＋图＋提示框；右：`steps_col` 逐次揭晓；末行红字结论，配一行灰字易错点 |
| 解答题题干页 | 每题 1 页 | **只放**原图＋完整题干＋`{{…}}` 重点圈画；提示/给分点/解析放备注 |
| 解答题小问页 | 每小问 1 页 | 顶部 `subq_strip(s, "<本问题干>", label="第 (k) 问")` 只放本问题干＋细线；正文与右图从 2.48 起；标题写目标不写解法 |
| 结尾 | 0 页 | **不设小结/总结页**：最后一道题讲完即止，收束语与作业写进备注；用户明确要求才加 |

分镜粒度：一次单击只推进一个推理动作；一行挤了就拆页或加一页。
**禁止**恢复“全卷地图/答案速查”页与“小结/总结”页（除非用户明确要求）；禁止写 AI 味流程句（“对答案 → 错题展开 → …”）；禁止在解答步骤前加 ①②③④ 编号。

## 4　做辅助图

见 `references/aux-figures.md`。产物 `assets/figs/{stem}_0..n.png`；`stem` 用 `p{所在页号}`，一页两张图用 `p{页号}A / p{页号}B`。
- 所有层同一 `canvas(XL,YL,W)`；`fig_kit.lab` 自动清理 `−/½/①/✓` 等缺字形；普通文本不要写这些字符。
- 函数曲线/几何点标签**不要 `bbox=True`**（白底会遮曲线），移到空白处或图外。

## 5　写 build_ppt.py + make_plan.py

- 文字里数学式写 `$...$`：`$\frac{3}{2}$`、`$\sqrt{21}$`、`$x^2-3x-4=0$`、`$\angle BFC=50^\circ$`；`T()` 自动转原生 OMML。不要写行内 `3/2` 当分数。
- `build_ppt.py` 里 `fig_layers(s, 页号, x, y, w, "p12", [1,2,3,4,5,6])`：底图常显，`[1..6]` 每一层命名 `s12_k`。
- 解析文字 `steps_col(s, x, y, w, "s12_", [...])` 第 k 行也命名 `s12_k`，与同层图同步。
- 同题续页：`yb = subq_strip(s, "<本问题干原文>", label="第 (k) 问")`，正文/配图从返回的 `yb`（固定 2.48）起；**不要贴整段题干**；每个小问一页。
- 重点圈画：题干里写 `{{…}}` → 红色加粗（可包公式）；只圈条件/关键词。
- 几何证明列用 `∵ … ∴ …`、理由括号；不要 ①②③/1234/→ 引导。
- 提示框 `note()`、题干 `qtext()`、`subq_strip()`、`steps_col()` 越界会打印 `warnings`，须为 `none`。
- `make_plan.py` 的 `CUES` 每步一条教师话术（发问/追问/预期回答）；**模板默认为空，必须按本套课件重写**；脚本会校验步号覆盖与每步文字+图层同步。

## 6　构建、审计

```bash
$PY build_ppt.py
$PY "$ST/classroom.py" build/base.pptx --report build/inventory.json
$PY make_plan.py
$PY "$SK/scripts/check_steps.py" build/inventory.json
rm -f "dist/<文件名>.pptx"        # --build 拒绝覆盖已有输出
$PY "$ST/classroom.py" build/base.pptx --plan build/plan.json \
    --build "dist/<文件名>.pptx" --report build/check.json
$PY "$ST/classroom.py" "dist/<文件名>.pptx" --plan expect.json --report build/audit.json
echo rc=$?                         # 必须为 0
```

`expect.json` 写法（JSON，键为页码字符串）：

```json
{
  "1": {"clicks": 0},
  "2": {"clicks": 4, "first": {"BC=3": 1, "三线合一": 2, "选 B": 4}},
  "3": {"clicks": 0},
  "4": {"clicks": 4, "first": {"连接 AD": 1, "SSS": 2}},
  "5": {"clicks": 0}
}
```

- 必须覆盖全部页面；静态页写 `{"clicks": 0}`。
- `first` 的键是 `inventory.json` 里实际 `text` 的可辨识子串（去空白比对）；首屏文字写 `0`。
- **公式不进 inventory 文本**：键不要写纯公式（如 `$\frac{3}{2}$`），选同一行的中文短语/动作词。
- 避免单字母/数字/题号（如 `"D"` 会撞选项 `D．`，`"3"` 到处都有）；选唯一动作短语（如 `"选 B"`）。
- 审计报错定位：
  - `first seen 0, expected 1` → 首屏某静态对象（提示框/标题/图例）提前写了该文字 → 改写为提问句或移入 `s{页}_{步}`。
  - `first seen N, expected M` → 前面步骤文字已含该结论，或步号错位（检查同名对象或 `same`）。
  - `clicks` 不符 → 某步没有对象、`same: True` 误加/漏加，或 `make_plan.py` 的 CUES 条数不对。

## 7　版式目检（近似渲染）

```bash
# 先过交付门禁：字号合法性 / 步数同步 / 预览溢出 / 文本框实际重叠；返回码必须 0
$PY "$SK/scripts/preflight.py" "dist/<文件名>.pptx"
$PY "$SK/scripts/pptx_preview.py" "dist/<文件名>.pptx" /tmp/prev
# 按步查中间态：只显示步号 <=K 的文字与图层
$PY "$SK/scripts/pptx_preview.py" "dist/<文件名>.pptx" /tmp/prev_step2 --step 2
cd /tmp/prev
for i in $(seq -w 1 23); do
  "$CHROME" --headless=new --no-sandbox --disable-gpu --hide-scrollbars \
    --window-size=1280,720 --screenshot=/tmp/prev/s$i.png "file:///tmp/prev/slide_$i.html" >/dev/null 2>&1
done
```

- **先跑门禁 `preflight.py`**：一条命令顺序核对 ①所有 `a:rPr@sz` 在 6–96pt、公式 run 有 sz 且不被放大 ②`check_steps` 步数同步（`dist/` 的课件自动找 `../build/inventory.json`，否则 `--inventory`）③每页 Chrome 实测 `data-overflow`（超分配高度 >0.1in 判 FAIL，4px–0.1in 只记 WARN）④用实测排版高度查文本框互相压字/越出页面。总评 PASS、返回码 0 才可交付；`--no-render` 只跑静态两项。
- **回归自检 `selftest.py`**：改过 `omml.py`（公式字号单位）、`pptx_preview.py`（pt→px 度量）或模板行宽估算函数后，先跑 `$PY "$SK/scripts/selftest.py"`，17 项全过再重建课件。
- 用 PIL 拼图看整体，再放大可疑页看：题干页无提示/给分点；小问页题干条与正文不重叠；标签遮挡、白底遮挡曲线、换行、红字压底线。
- 预览按 96dpi 真实字号渲染（`pt→px ×4/3`），并读取公式 `a:rPr@sz`、斜体、颜色、粗体与运算符间距——所以预览里的折行基本等同 PowerPoint/WPS 实际折行；解析行压字、选项/结论异常折行都要在这一步改掉（缩字号、改宽度、在语义处手动 `\n`、缩短措辞）。
- `pptx_preview` 会把 `$...$` 渲染成上下分数/根号/上下标；`--step K` 只保留 `s{页}_{≤K}` 对象。
- 页面 HTML 的 `data-overflow` 属性列出「实际排版高度 > 分配高度 + 4px」的文本框（如 `s6_3:38->75`），可用 `Chrome --headless --dump-dom | grep data-overflow` 批量查；明显超出（>0.1in）必须改版式。
- 常见修法：缩图宽、缩字号/行距、`gap` 调小、提示框下移到 ≤6.95、同一步提示加 `"same": True`、去掉标签 `bbox=True`、拆页。
- 若解析与下一条重叠：先确认 `omml.py` 是 `size*100` 版本（不是 `size*2`）、`n_lines()` 用的是 `_math_w` 版（不是旧的 `_flat` 版），再调版式。

## 8　交互 HTML（按需）

触发标准、模板、验证见 `references/interactive-html.md`。命名 `第{题号}题_{主题}_离线交互.html`，放在工程 `html/`，交付时与 PPTX 同目录。

## 9　交付与收尾

```bash
DEST="<用户讲义目录>/<日期>_<主题>"
mkdir -p "$DEST"
[ -f "$DEST/<旧文件>.pptx" ] && cp "$DEST/<旧文件>.pptx" "<工程>/dist_backup/<旧文件>.pptx"
cp "dist/<文件名>.pptx" "$DEST/"
cp html/*.html "$DEST/"
```

- 交付前过门禁：`$PY "$SK/scripts/preflight.py" "dist/<文件名>.pptx"` 返回 0（FAIL=0）才复制到交付目录。
- 写 `使用说明.md`：文件表、页面结构/讲评节奏、辅助图清单、交互操作与深链、已做的核验范围与未验证项。
- 交付前确认旧文件未被外部修改；覆盖保留原文件名。
- 记日志到 `<工作区>/.workbuddy/memory/YYYY-MM-DD.md`（工程、页数/点击数、辅助图、核验结果）。
- 推送摘要到企业微信（如已配置）：`wecom-cli message aibot send --chat-id <id> --msg-type markdown --markdown '{"content":"..."}'`。
- `present_files` 展示 PPTX、HTML、使用说明；最终回复写清交付路径、结构、核验范围与未验证项。
