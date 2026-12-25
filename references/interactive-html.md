# 复杂几何动点题：离线交互 HTML

配套原则：**只给“拖一下就能看清为什么”的题做**。典型触发：动点在定线段/对角线上运动求最值（将军饮马）、折叠后落点何时落在某线段上、两条切线/角度随参数联动、面积或线段和随参数变化。一次讲评课 1–3 个足够，不要每题都做。

模板：`assets/templates/interactive_skeleton.html`（线段动点最小值的完整可运行骨架，含拖拽、滑块、播放、复位、推导折叠、深链）。

## 规范来源（vendor · 与 math-photo 原 skill 一致）

交互页的规范来自 skill `math-photo-to-offline-html`，其规范文档、官方验收样例与检查脚本已 vendor 到本 skill：
- `assets/vendor/math-photo-offline-html/SKILL.md`（8 条硬约束 + 验证清单，**写交互页前先读**）
- `assets/vendor/math-photo-offline-html/example.html`（官方验收样例：`render(state)` 单点更新、`svg{height:min(68vh,690px)}` 封顶、`innerHTML` 模板拼 SVG、深链、打印样式）
- `assets/vendor/math-photo-offline-html/check_offline_html.py`（与 `scripts/check_offline_html.py` 同一份）

冲突时以 vendor 的 `SKILL.md` 为准，其次本文件，最后才是骨架。源 skill 更新后跑 `python3 scripts/sync_vendor.py` 重新同步，`--check` 只校验（有漂移返回 1）。

## 硬约束（单文件离线）

- 单个 `.html`：内联 `<style>`、`<script>`、SVG；无外链字体/图片/CDN；无 `fetch`/`XMLHttpRequest`/`WebSocket`/`iframe`/`@import`。
- JS 注释只用 `/* */`；`//` 会被 `check_offline_html.py` 的 URL 正则误判。
- 不用 `createElementNS("http://www.w3.org/2000/svg"...)`（该字符串会命中 URL 正则）：静态写 SVG 骨架，JS 里只 `setAttribute` 更新属性。
- 坐标方向、点名位置必须**与原卷图一致**（学生对着卷子看）。例如原卷 A 左上、B 左下，就不要画成 A 左上、B 右下。改方向时同步改 `HSTAR`、鼠标反算与标签偏移。
- 页面宽度按投影/笔记本 1280×720 起；正文与读数 ≥ 15–17px，图形 `viewBox` 用 720×560 / 720×640 / 720×400。
- **图形必须封顶**：只写 `width:100%;height:auto` 会被宽屏撑到一屏以上（1440 宽窗口实测 SVG 会到约 1036×806）。照 official 样例写 `#fig{width:100%;height:min(68vh,690px)}`，并给 `.stage` 加 `max-width`（如 820px）；`height:min(68vh, 640px)` 是 720×560 画布的常用值。改完在 1280×720 与 1440×900 各截一次图，确认图形与右侧面板都在一屏内。

## 页面必备元素

1. 精简题干（1–2 行，保留关键条件与问句）。
2. SVG 图形：固定点、动点（明显的红/蓝圆点，`cursor:grab`）、派生线、标注、当前值。
3. 读数面板：当前参数（如 AP、PB）、派生量（AB、r、CF+EF、PB/BF）、状态文字（是否命中最小/特殊位置，命中时变色加粗）。
4. 控件：拖拽（pointer events，支持触屏 `touch-action:none`）、`<input type="range">`、播放/暂停、复位；本题原题条件按钮（如“回到原题：PA＝6，∠APB＝60°”）。
5. “显示推导”折叠面板（默认隐藏，里面写 2–4 步公式推导，与图形读数对应）。
6. 底部一句操作提示；图例说明颜色含义。

## 模型写法

- 单一状态对象 `var st = { x: 3 };`，所有位置、数值都在 `render()` 里由 `st` 重算；**禁止把答案写死成固定文本**。
- SVG 坐标转换集中在一个函数：`function X(u) { return X0 + (u / L) * (X1 - X0); }`；不要到处散落比例数。
- 鼠标反算：`fig.createSVGPoint()` + `matrixTransform(fig.getScreenCTM().inverse())` → 映射回参数并 clamp 到定义域（端点排除则 clamp 开区间）。
- 关键几何对象用公式算：中点/交点/对称点/圆心/切线长（如 `r = PA·tan(∠APB/2)`、`AB = 2·PA·sin(∠APB/2)`、折叠对称点用向量投影）。
- 播放用 `requestAnimationFrame`，速度按 `ts - lastTs` 真实时间折算（不要 `setInterval`：后台标签页会漂移/堆积）；切换时同步按钮文字；任何手动拖动先 `stopPlay()`。
- 推导面板（`#steps`）用 **∵ / ∴** 书写、不写 ①②③ 序号，也不用 `→` 引导（与 PPT 版式统一）；HTML 里不能用 LaTeX，公式写成文本分式（如 `r＝AO/2`、`√21`、`≈6.315`），涉及的坐标要与图形一致（如 `C(√3，−3)`）。
- 深链（便于备课定位/无头测试）：

  ```js
  /* #x=1.236&show=1 或 #apb=60&pa=6&show=1 */
  function applyHash() { ... }   // 解析 location.hash，设置初值；show=1 展开推导
  ```

- 状态判定用容差（如 `Math.abs(x - TARGET) < 0.03`），命中时 `stateEl.className = 'state ok'`。

## 验证（必做）

```bash
SK=~/.workbuddy/skills/chuzhong-shuxue-xiti-ppt
python3 "$SK/scripts/check_offline_html.py" 第11题_xxx_离线交互.html   # 7 项全过

# 1) 深链直接打开，读两个位置
python3 "$SK/scripts/html_probe.py" 第11题_xxx_离线交互.html --hash "apb=60&pa=6" \
  --js "log('AB', text('vAb')); log('r', text('vR')); log('state', cls('state'));"
python3 "$SK/scripts/html_probe.py" 第11题_xxx_离线交互.html --hash "apb=120&pa=9" \
  --js "log('AB', text('vAb')); log('r', text('vR'));"

# 2) 合成事件：拖动 / 滑块 / 按钮 / 折叠
python3 "$SK/scripts/html_probe.py" 第7题_xxx_离线交互.html \
  --js "drag(300,450,264,486); log('sum', text('vSum')); click('toggle'); log('steps', cls('steps'));"

# 3) 复制到交付目录后再测一次（验证无相对路径依赖）
```

- `html_probe.py` 可用 JS：`log(k,v)`、`text(id)`、`cls(id)`、`attr(id,a)`、`fire(type,x,y)`（SVG 用户坐标）、`drag(x1,y1,x2,y2)`、`setRange(id,val)`、`click(id)`。
- 至少核对：两个不同参数位置的派生量互异且与手算一致；命中位置状态变为 `ok`；折叠按钮有效；原题条件按钮/复位回到预期值。
- 期望值先手算：如 `PA=6、∠APB=60° → AB=6、r=2√3≈3.464`；`t=0.80 → CF+EF=√17≈4.123`；`x=√5−1≈1.236 → 距离 0.000`。
- 在交付目录（含中文路径）再跑一次 `html_probe.py`（脚本内部用 `as_uri()` 处理编码）。
- 未做真机断网、真实触屏要如实说明；`check_offline_html` 通过 ≠ 浏览器实测，必须两者都做。

## 命名与交付

- 文件名：`第{题号}题_{主题}_离线交互.html`（如 `第7题_将军饮马_离线交互.html`、`第12题(3)_黄金矩形折叠_离线交互.html`）。
- PPT 题干页灰字：`配套交互：<文件名>（<一句操作>）`；如有多份交互，清单写在题干页灰字或讲稿备注，不单独做小结页。
- `使用说明.md` 写：双击打开、拖哪里/拉哪个滑块、哪个按钮回到原题、深链示例。
