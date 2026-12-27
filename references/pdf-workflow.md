# PDF 原生无损处理、印章水印、文本表格提取与校验工作流

本指南供 `academic-document-master` 在执行 **PDF 页面级编辑、加密压缩、中文水印页眉页脚、文本/表格提取与页面预览渲染** 时按需加载。交互式表单填写与扫描件/混合型 PDF OCR 详见 [reformat-and-ocr.md](./reformat-and-ocr.md)。

---

## 1. 第一步必做：逐页结构探测（`inspect`）

对任何现有 PDF 执行操作前，先运行一次 `inspect`：

```powershell
uv run --no-project --with pymupdf python "<skill_dir>/scripts/document_ops.py" pdf inspect "<input.pdf>"
```

检查返回 JSON 中的核心指标：
- `pdf_type`：`born-digital`（原生文字层）、`scanned-image-only`（纯扫描件）、`hybrid-text-and-scan`（混合型，**直接提取文本会漏掉扫描页！**）、`vector-only`（转曲矢量无字层）或 `blank`。
- `ocr_needed_pages`：需要视觉识读或 OCR 的精确 1-based 页码列表。
- `bookmarks_count`、`internal_links_count`、`doc_form_fields_count`、`form_fields_count`：确认文档包含的交互结构，后续操作必须保护。
- `page_rotations`：确认是否存在 `90deg` / `180deg` / `270deg` 旋转页。

---

## 2. 结构无损页面与文件操作（保留书签、内部链接与 AcroForm）

设 `<entry>` 为 `<skill_dir>/scripts/document_ops.py`：

```powershell
# 合并多个 PDF（自动保留各文档原有书签树、偏移内部链接，并对重名 AcroForm 表单字段自动命名空间隔离 doc2_*）
uv run --no-project --with pypdf python "<entry>" pdf merge "<merged.pdf>" "<part1.pdf>" "<part2.pdf>" --add-bookmarks

# 拆分 / 按页码范围提取（省略 --output 时在目标目录自动递增 _extract.pdf, _extract_v2.pdf）
uv run --no-project --with pypdf python "<entry>" pdf split "<in.pdf>" "<out_dir>" --pages "1-3,5,8-end"

# 页面重排 / 删页 / 重复页（即使是 "3,1,1,3" 重复页，也会自动克隆内部链接并对重复页表单域做无冲突重命名 dup2_*）
uv run --no-project --with pypdf python "<entry>" pdf reorder "<in.pdf>" --pages "3,1,2,4-end"

# 顺时针旋转页面（完整克隆 Catalog 结构树，100% 保留书签与表单）
uv run --no-project --with pypdf python "<entry>" pdf rotate "<in.pdf>" --angle 90 --pages "2-4"

# 视觉朝向安全裁剪（自动按阅读方向去除白边，或通过 --box left,top,right,bottom 按毫米精确裁剪，兼容 0/90/180/270 度旋转页）
uv run --no-project --with pymupdf python "<entry>" pdf crop "<in.pdf>" --margin-mm 6

# 流压缩与高分辨率扫描图降采样（自动检测 PyMuPDF 版本并如实报告像素变化）
uv run --no-project --with pymupdf python "<entry>" pdf compress "<in.pdf>" --image-dpi 150 --quality 75

# AES-256 加密与解密
uv run --no-project --with pymupdf python "<entry>" pdf encrypt "<in.pdf>" --user-pw "secret"
uv run --no-project --with pymupdf python "<entry>" pdf decrypt "<encrypted.pdf>" --password "secret"
```

---

## 3. 旋转安全的中文水印、页眉、页脚与页码（`stamp`）

`stamp` 在视觉阅读坐标系中绘制并自动嵌入子集化系统级中文字体（微软雅黑/黑体/宋体/PingFang/NotoSansCJK），长页眉自动折行并自适应缩字号（超限无法容纳时显式报错拒绝截断）：

```powershell
uv run --no-project --with pymupdf python "<entry>" pdf stamp "<in.pdf>" `
  --watermark "内部学术资料" `
  --header "大学物理实验报告" `
  --page-numbers `
  --page-num-format "第 {n} 页 / 共 {total} 页"
```

---

## 4. 安全文本/表格提取与页面预览渲染

```powershell
# 提取带页码标记的 Markdown 文本（带源文件防覆盖保护）
uv run --no-project --with pymupdf python "<entry>" pdf extract-text "<in.pdf>" --out "<extracted.md>"

# 提取结构化表格为 JSON
uv run --no-project --with pdfplumber python "<entry>" pdf extract-tables "<in.pdf>" --out "<tables.json>"

# 渲染预览 PNG（不传 --pages 时默认安全渲染前 min(5, 总页数) 页，绝不在短文档上越界崩溃）
uv run --no-project --with pymupdf python "<entry>" pdf render "<in.pdf>" "<png_dir>" --dpi 150
```

---

## 5. 操作感知的取证级校验（每次修改 PDF 后必跑）

```powershell
# 支持模式: lossless, rotate, reorder, split, merge, stamp, crop, compress, forms, reformat
uv run --no-project --with pymupdf python "<entry>" pdf verify "<orig.pdf>" "<rot.pdf>" --mode rotate --angle 90 --pages "2-4"
uv run --no-project --with pymupdf python "<entry>" pdf verify "<part1.pdf>" "<merged.pdf>" --mode merge --extra-originals "<part2.pdf>"
uv run --no-project --with pymupdf python "<entry>" pdf check-layout "<out.pdf>"
```
