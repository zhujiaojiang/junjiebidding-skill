# 投标核验脚本（check/）

配合 `skills/bidding/5.组装交付.md` 的 **F-01 终检四查** 使用。用途是把"人工逐字逐页核"变成可重复跑、可留证据的检查。

全部只读源文件，不修改被检查的对象。

## 环境

- Python：`python`（建议使用 Python 3.10+）
- 依赖：`python-docx`、`PyMuPDF`（`pip install python-docx pymupdf`）
- `export_pdf.py` 需要 `pywin32`（调用 Word COM），且本机装了 Word 或 WPS。
- 中文输出前先设 `PYTHONIOENCODING=utf-8`，否则控制台会乱码。

```bash
PY="python"
```

## 脚本

| 脚本 | 作用 | 用法 |
|---|---|---|
| `export_pdf.py` | Word 只读导出 PDF（不改源文件），拿真实分页 | `export_pdf.py <docx> <out.pdf>` |
| `extract.py` | 按文档顺序导出段落 + 表格 + 页眉页脚 + 批注 + 修订 + 域代码 | `extract.py dump <docx> <out.txt>`<br>`extract.py zip <docx> <out.txt>` |
| `page_map.py` | 取每个段落的**真实 Word 页码**（`Range.Information(3)`），比解析 PDF 文本准 | `page_map.py <docx> <out.txt>` |
| `page_summary.py` | 按 PDF 页输出首行摘要，快速定位章节 | `page_summary.py <pdf>` |
| `render_pages.py` | 把 PDF 指定页渲染成 PNG，供看图核验 | `render_pages.py <pdf> <outdir> "3,7-12" [dpi]` |
| `crop.py` | 裁剪放大局部（看印章、签字、日期栏、小字） | `crop.py in.png out.png x0 y0 x1 y1 scale`<br>`crop.py in.png out.png --zoom N` |
| `compare_forms.py` | 招标模板固定文本 vs 响应正文，逐字比对 | `compare_forms.py <招标dump.txt> <响应dump.txt> [清单.txt]` |

## 典型终检流程

```bash
# 1. 导出两份全文（含表格）
$PY extract.py dump 招标.docx 招标_全文.txt
$PY extract.py dump 响应.docx 响应_全文.txt

# 2. 模板固定文本逐字比对（三查·格式）
$PY compare_forms.py 招标_全文.txt 响应_全文.txt

# 3. 导出 PDF 并取真实页码（二查/三查）
$PY export_pdf.py 响应.docx 响应.pdf
$PY page_map.py 响应.docx 段落页码.txt

# 4. 渲染可疑页逐页看图（签字、盖章、日期栏、社保章）
$PY render_pages.py 响应.pdf 渲染 "7,8,71-82" 140

# 5. 局部放大
$PY crop.py 渲染/p071.png 渲染/z.png 240 700 480 830 3
```

## 使用要点

- **页码以 `page_map.py` 为准**，不要用 PDF 文本解析推断——两者常有 ±1 页偏差。
- **签字、盖章、日期栏必须看图**：文本层没有的东西，图片上有；被水印遮挡的，从 PDF 内嵌原图里取。
- `compare_forms.py` 的 DIFF 只说明"不完全一致"，可能是填写值差异（正常）也可能是改了模板措辞（不正常），要人工判。
- 渲染图输出到任务的临时目录或项目里的 `06_终检/`，不要散放在根目录。
