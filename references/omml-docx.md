# Word 讲义 / 模拟卷：原生公式（OMML）与版式核验

适用于配套的教师版/学生版 Word 讲义、考前模拟卷、错题卷。用户明确要求过：根号、分式、幂、上下标、不等式尽量用**公式**，不要用 `√((k−1)²)` 这类 Unicode 拼接（投影/打印看不清）。

## OMML 工作流（`scripts/omml.py`）

在段落文字里用 `$...$` 包住迷你 LaTeX，按 `$` 切段：偶数段写普通 run，奇数段转 OMML 追加到 `p._p`。

```python
from omml import omml_element

def add_rich(p, text, size=10.5, bold=False, color=None, east="宋体", ascii_f="Times New Roman"):
    """按 $...$ 分段；普通文字走 run，公式走 omml_element。表格 cell_text 也走这里。"""
    if "$" not in text:
        r = p.add_run(text); set_run(r, size, bold, color, east, ascii_f); return
    for k, seg in enumerate(text.split("$")):
        if not seg:
            continue
        if k % 2 == 0:
            r = p.add_run(seg); set_run(r, size, bold, color, east, ascii_f)
        else:
            p._p.append(omml_element(seg, size=size, bold=bold, color=color))
```

支持的迷你 LaTeX：

- 上下标 `x^{2}`、`x_{1}`、`x_{1}^{2}`；`\sqrt{...}`（或 `sqrt{...}`）、`\frac{...}{...}`（或 `frac{...}{...}`）。
- `\text{中文/直立文字}`；`\left( \right)` 可写但仅忽略命令（圆括号仍照常配对并成一个整体，可整体加平方）。
- 符号命令：`\cdot \times \div \pm \neq \leq \geq \approx \pi \Delta \alpha \beta \theta \infty \to \Rightarrow \because \therefore \in \angle \triangle \odot \perp \parallel \cong \sim \degree`。
- `-` 自动转数学减号 `−`；`'` 转 `′`。

注意：

- 不支持矩阵、分段函数、积分等；复杂式拆成多个 `$...$` 段或纯文字。
- Python 字符串里反斜杠要写 `\\frac`、`\\sqrt`；推荐直接写无命令轻量式 `frac{...}{...}`、`sqrt{...}`，或原始字符串 `r"\frac{...}{...}"`。
- 缺命令会抛 `ValueError`，生成脚本会直接失败——这是好事，别吞异常。
- 不要漏 `$`：`text.split("$")` 奇数段数说明有未配对 `$`，构建后 grep 原文本即可发现。

## 文档结构（教师版 / 学生版）

- 学生版：干净试卷（标题、说明、题目、选项/小问、配图、答题空/作答区），无答案。
- 教师版：表 1 双向细目表（题号、题型、分值、来源、考点、学情对照、难度）→ 答案速查 → 逐题【来源】【答案】【详解】【给分】【学情提醒】→ 使用建议 → 表 2 错题归因表。
- 题目来源逐题标注（如 `2023·广州10`）；题干与设问不改；分值合计＝卷面总分；学生版与教师版题干文字一致。
- 配图从原卷抽（`word/media`），不要自己重画替代原图（除非原图缺失）。

## 核验（本机无 LibreOffice、WPS 无头不可用）

```bash
PY=...   # 需 python-docx、lxml
# 1) 结构：公式数量、zip 完整、python-docx 重开保存
$PY - <<'EOF'
import zipfile, re
from docx import Document
z = zipfile.ZipFile("讲义.docx"); assert z.testzip() is None
xml = z.read("word/document.xml").decode("utf-8")
print("oMath:", len(re.findall(r"<m:oMath[ >]", xml)))
Document("讲义.docx").save("/tmp/reopen.docx")   # 能保存即结构可用
EOF

# 2) 近似渲染 + 截图目检
$PY "$SK/scripts/docx_preview.py" "讲义.docx" /tmp/doc.html
"$CHROME" --headless=new --no-sandbox --disable-gpu --no-pdf-header-footer \
  --print-to-pdf=/tmp/doc.pdf "file:///tmp/doc.html"
pdftoppm -png -r 110 /tmp/doc.pdf /tmp/doc_page
```

- 看 pages：第 1 题根号横线是否连续、分式是否溢出、上下标是否错位、选项是否换行难读。
- 预览是近似渲染（`docx_preview.py` 把 `m:oMath` 转成 HTML/CSS），**不能替代 Word 实开**；交付说明里写“公式为原生 OMML，已计数并近似渲染核验；建议 Word/WPS 打开确认分页”。
- 常见坑：`pandoc docx→md` 会丢公式图片与 OMML 效果，不能用来核公式；LibreOffice 未装、WPS `--headless` 在本机返回 -5，别硬等。
