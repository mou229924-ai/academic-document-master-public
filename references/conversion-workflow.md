# Word 与 PDF 双向转换、现有 PDF 重新排版及双格式同源生成工作流

本指南涵盖跨格式转换与双格式同源交付的四大标准工作流，底层由 `scripts/workflows/conversion_pipeline.py` 与 `scripts/workflows/dual_source_generator.py` 驱动。

---

## 1. PDF 转 Word 工作流（`convert pdf-to-word`）

标准执行链路：
**识别 PDF 类型 → 判断是否需要 OCR → 提取或转换为原始 DOCX → 检查 Word 文档结构 → 自动拆分“标题与正文合并”异常 → 执行学术排版 → 双重内容完整性验证**。

```powershell
uv run --no-project --with pymupdf --with pdf2docx --with python-docx `
  python "<skill_dir>/scripts/document_ops.py" convert pdf-to-word "<input.pdf>"
```

关键处理细节：
- **标题与正文合并自动拆分**：`pdf2docx` 转换紧凑排版的学术 PDF 时，极易将章节标题与首段正文通过软回车 `<w:br/>` 或同段不同字号 Run 合并进同一个 `<w:p>`。流水线内置 `split_merged_heading_body_paragraphs` 在 XML 节点级将其无损拆分为标准 `Heading 1/2/3`（含 `outlineLvl` 与 `keepNext`）与独立正文段，并通过 `--allow-paragraph-splits` 验证**字符与数值 100% 零丢失**。
- **扫描件与混合型 PDF 分级处理**：
  - 若 `inspect` 发现 `scanned-image-only` 或 `vector-only` 且无离线 OCR，流水线自动将页面渲染为高清 PNG 保存在 `<stem>_ocr_pages/` 并返回 `NEEDS_REVIEW`（短文档直接结合多模态视觉按页转录；长文档经用户授权后调用 `MinerU`/`Docling`），绝不产出空白 `.docx` 伪装成功。
  - 若为 `hybrid-text-and-scan`，自动转换原生文字页并将缺失的 `ocr_needed_pages` 渲染为 PNG 提示补充复核。

---

## 2. Word 转 PDF 工作流（`convert word-to-pdf`）

标准执行链路：
**检查 Word 结构 → 在隔离工作副本刷新目录及交叉引用 → 调用本机 Word 原生引擎导出 PDF → 检查 PDF 几何版式与第五层跨格式一致性 → 渲染关键页面 PNG**。

```powershell
uv run --no-project --with pymupdf `
  python "<skill_dir>/scripts/document_ops.py" convert word-to-pdf "<input.docx>" --render-dir "<preview_pngs>"
```

关键处理细节：
- **源 Word 零改动**：域与目录刷新在临时隔离副本上执行，源 `.docx` 的 SHA-256 保持 100% 不变。
- **无残留 COM 进程管理**：Windows 端统一调用 `scripts/word/word_com_ops.ps1`，在函数出栈后执行双轮 GC 回收 RCW，仅追踪 `-Embedding` 自动化实例，彻底解决 Word 16/365 插件滞留引发误回滚或僵尸进程问题。
- **无 Word 环境降级**：在未安装 Microsoft Word 的 Linux 或受限沙箱环境中，明确返回 `NEEDS_REVIEW` 及降级建议，绝不静默跳过。

---

## 3. 现有 PDF 重新排版工作流（`convert pdf-reformat`）

**严禁**在现有 PDF 上直接原地修改正文字体、行距或页边距。必须选择以下两条正规重排路径之一：

### 路径 A：中文论文 / 实验报告 / 通用文档重排（Word 桥接闭环）
```powershell
uv run --no-project --with pymupdf --with pdf2docx --with python-docx `
  python "<skill_dir>/scripts/document_ops.py" convert pdf-reformat "<input.pdf>" --render-dir "<preview_pngs>"
```
流水线自动串联 `pdf-to-word`（含粘连标题拆分、双字体、2字符首行缩进、三线表重构）→ `word-to-pdf`（强制开启 `-SourcePdfPath` 硬件级防覆盖源 PDF）→ `pdf verify --mode reformat`（与源 PDF 核对非空字符留存率、章节先后顺序、全部数值集合、数学符号计数、末段完整性与空白页）→ `check-layout`。

### 路径 B：复杂数学/物理公式密集型讲义或试卷重排（Typst 闭环）
1. 使用 `pdf extract-text` + `pdf extract-tables`（扫描页结合 `pdf render` 视觉识读）提取全部文本、表格与公式。
2. 按照 [typst-recipes.md](./typst-recipes.md) 重构为结构化 `.typ` 源码。
3. 运行 `typst auto-repair "<new.typ>" --render-dir "<preview_pngs>"` 及 `pdf verify "<orig.pdf>" "<new.pdf>" --mode reformat`。

---

## 4. 同时生成 Word 和 PDF（`dual-generate` 同源生成工作流）

**严禁**分别独立编写两份不同来源的 Word 与 PDF，避免出现公式漏项、数值不一致或章节错位！

### 方式一：结构化 JSON 规范同源编译（推荐用于含公式的实验报告、复习资料、讲义）
参考 `<skill_dir>/assets/dual_source_sample_schema.json` 编写单一结构化数据源，一键生成**含真正 Word 原生 OMML 公式（`<m:oMath>`）的 `.docx`** 与 **Typst 出版级 `.pdf`**（或通过 `--pdf-engine word` 由 Word 原生导出 PDF），并自动执行第五层跨格式一致性核验：

```powershell
uv run --no-project --with python-docx --with pymupdf --with typst `
  python "<skill_dir>/scripts/document_ops.py" dual-generate --spec "<content_spec.json>" --out-dir "<out_dir>"
```

### 方式二：以经过验证的可编辑 Word 文档为唯一母版
```powershell
uv run --no-project --with python-docx --with pymupdf `
  python "<skill_dir>/scripts/document_ops.py" dual-generate --from-docx "<master.docx>" --out-dir "<out_dir>"
```
