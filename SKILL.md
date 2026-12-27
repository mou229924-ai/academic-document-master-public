---
name: academic-document-master
description: >-
  Unified, deterministic academic document engineering system for Word (.docx), PDF (.pdf),
  and Typst (.typ) across Windows, macOS, and Linux: structural inspection, Chinese/English
  dual-font academic formatting, official school/journal template adaptation with equation/Zotero
  citation/revision protection, lossless PDF page/form/watermark/OCR workflows, STEM formula-heavy
  Typst authoring, bidirectional Word-PDF conversion & reformatting, single-source dual-format
  (Word + PDF) generation, 5-layer forensic quality control, and 3-round idempotent auto-repair.
---

# Academic Document Master（统一学术文档排版、跨格式转换与五层质检规范）

面向学术论文、学位论文、实验报告与理工科讲义/试卷的一体化、确定性处理系统。统一通过 `<skill_dir>/scripts/document_ops.py` 调度 Word（`python-docx` + 原生 Word COM/AppleScript）、PDF（`pypdf` + `pymupdf` + `pdfplumber` + `pdf2docx`）与 Typst 引擎，并在交付前强制执行统一的**五层质量检查与自动修复闭环**。

## 一、核心执行铁律（Hard Guardrails）

1. **源文件与已有成果原子级防覆盖**：
   - **绝对禁止覆盖任何输入源文件、模板文件（`.dotx`/`.docx`）或转换前的源 PDF**（底层由 `common/file_guard.py` 通过规范化路径 + `os.path.samefile` 强制拦截）。
   - 未指定输出路径时自动递增（`_v2`、`_v3`...）；显式指定已存在的输出路径默认报错拒绝，**仅在用户明确要求覆盖时才允许传 `--overwrite`**。
2. **先探测、后执行（One-Shot Inspect First）**：
   - 处理任何已有 `.docx` 或 `.pdf` 前，**仅运行一次** `document_ops.py inspect "<input>"` 获取文档类型（Strict/Transitional OOXML、受保护公式/引文/修订，或 PDF 的 `born-digital` / `scanned-image-only` / `hybrid-text-and-scan` / `AcroForm` 字段分布）。**严禁**手动解压 `.docx` 检索原始 XML，也**严禁**对已有 PDF 原地强改字形坐标做重排。
3. **学术对象无损保护**：
   - Word 处理中**严禁**对含公式（`m:oMath` / `w:object`）、文献引用域（Zotero/EndNote/NoteExpress/Mendeley）、上下标（`w:vertAlign`）、批注修订或超链接的段落直接赋值 `paragraph.text = ...`，且**严禁**删除含 `<w:sectPr>` 分节符的空段。
   - PDF 页面操作（`merge`/`split`/`reorder`/`rotate`）默认完整保留书签大纲、内部跳转链接与 `/AcroForm` 交互表单（除非用户明确要求 `--flatten`，否则严禁压平表单）。
4. **按需读取参考规范（节省上下文 Token）**：
   - **仅根据下方路由表读取当前任务对应的 `references/*.md`**，不要一次性加载全部参考文档。
5. **诚实状态聚合与用户授权边界**：
   - 常规分析、非破坏性排版与新文件生成直接自动执行，避免频繁打断用户；仅在涉及 `--overwrite`、`--flatten` 或首次联网下载重型 OCR 权重（`MinerU`/`Docling`）时征求用户确认。
   - 最终状态严格统一为 `PASS`、`WARN`、`NEEDS_REVIEW`、`FAIL`。**任一必要检查层返回 `FAIL` 或 `NEEDS_REVIEW` 时，严禁将整体任务汇报为完全成功**，且严禁为通过检查而删减正文、篡改实验数据或凭空捏造物理公式释义。

---

## 二、智能任务识别与按需加载路由表

可通过 `uv run --no-project python "<skill_dir>/scripts/document_ops.py" route --query "<用户请求>" --inputs "<文件>"` 自动判定，或直接对照下表执行：

| 用户典型需求场景 | 选定模块与主工作流 | 按需读取的参考规范（仅读对应项） |
| :--- | :--- | :--- |
| **1. Word 论文 / 实验报告重新排版**<br>（中英双字体、标题字号行距、2字符缩进、三线表、页眉页码） | `document_ops.py word inspect` → `word format`（或单次 `python-docx` 脚本）→ 可选 `word native --action UpdateFields` → `qa` | [word-workflow.md](./references/word-workflow.md)<br>[academic-formatting-spec.md](./references/academic-formatting-spec.md) |
| **2. 按学校/期刊官方模板修改论文，保留 Zotero/修订** | `word inspect` → `word native --action CopyTemplateStyles` + 样式映射 → `UpdateFields` → `word verify` | [word-workflow.md](./references/word-workflow.md)<br>[academic-formatting-spec.md](./references/academic-formatting-spec.md) |
| **3. 调整现有 PDF 的字体、行距、页边距或三线表** | `convert pdf-reformat`（PDF 探测 → 转 DOCX 拆分粘连标题并排版 → Word 原生导出新 PDF → 与源 PDF 取证对比） | [conversion-workflow.md](./references/conversion-workflow.md)<br>[reformat-and-ocr.md](./references/reformat-and-ocr.md) |
| **4. 编写理工科复习资料、试卷、公式密集讲义输出 PDF** | 编写 `.typ` → `typst auto-repair "<doc.typ>" --render-dir "<pngs>"`（编译 + STEM 审计 + 版式检查 + 预览） | [typst-recipes.md](./references/typst-recipes.md)<br>[quality-control.md](./references/quality-control.md) |
| **5. 同时生成 Word 和 PDF（双格式同源交付）** | `dual-generate --spec "<spec.json>"`（同源生成原生 OMML 公式 DOCX + Typst/Word PDF + 第五层跨格式一致性核验） | [conversion-workflow.md](./references/conversion-workflow.md)<br>[quality-control.md](./references/quality-control.md) |
| **6. PDF 拆分/合并/旋转/裁剪/中文水印/提取/表单填写** | `pdf inspect` → `pdf <merge\|split\|reorder\|rotate\|crop\|stamp\|forms-fill\|...>` → `pdf verify` | [pdf-workflow.md](./references/pdf-workflow.md)<br>（表单/扫描件加读 [reformat-and-ocr.md](./references/reformat-and-ocr.md)） |
| **7. PDF 转 Word / Word 导出 PDF** | `convert pdf-to-word "<in.pdf>"` 或 `convert word-to-pdf "<in.docx>" --render-dir "<pngs>"` | [conversion-workflow.md](./references/conversion-workflow.md) |
| **8. 检查文档/复习资料是否遗漏公式物理量定义或排版错误** | `qa "<doc>" --layers 1,2,3,4`（或 `pdf check-stem` / `pdf check-layout`） | [quality-control.md](./references/quality-control.md) |

---

## 三、常用统一命令速查（相对 `<skill_dir>`）

设 `<entry>` 为 `<skill_dir>/scripts/document_ops.py`：

```powershell
# 0. 环境能力与依赖降级体检 / 智能路由判定（零外部依赖）
uv run --no-project python "<entry>" env
uv run --no-project python "<entry>" route --query "帮我生成实验报告，同时输出 Word 和 PDF"

# 1. 一键结构探测（自动识别 .docx / .pdf / .typ）
uv run --no-project --with pymupdf python "<entry>" inspect "<input_file>"

# 2. Word 学术排版、原生域/模板处理与取证校验
uv run --no-project --with python-docx python "<entry>" word format "<paper.docx>"
uv run --no-project python "<entry>" word native --action UpdateFields --input "<paper_formatted.docx>" --in-place
uv run --no-project python "<entry>" word verify "<paper.docx>" "<paper_formatted.docx>" --format json

# 3. PDF 原生操作与 Typst 理工科排版编译
uv run --no-project --with pypdf python "<entry>" pdf split "<in.pdf>" "<out_dir>" --pages "1-3,5"
uv run --no-project --with pymupdf python "<entry>" pdf stamp "<in.pdf>" --watermark "内部审阅" --page-numbers
uv run --no-project --with typst --with pymupdf python "<entry>" typst auto-repair "<handout.typ>" --render-dir "<png_dir>"

# 4. Word <-> PDF 双向转换、PDF 重新排版与双格式同源生成
uv run --no-project --with pymupdf --with pdf2docx --with python-docx python "<entry>" convert pdf-to-word "<in.pdf>"
uv run --no-project --with pymupdf python "<entry>" convert word-to-pdf "<in.docx>" --render-dir "<png_dir>"
uv run --no-project --with pymupdf --with pdf2docx --with python-docx python "<entry>" convert pdf-reformat "<in.pdf>"
uv run --no-project --with python-docx --with pymupdf --with typst python "<entry>" dual-generate --spec "<spec.json>"

# 5. 统一五层质量检查与三轮幂等自动修复闭环
uv run --no-project --with pymupdf python "<entry>" qa "<target_doc>" --original "<orig_doc>" --paired-pdf "<out.pdf>"
uv run --no-project --with python-docx --with pymupdf --with typst python "<entry>" auto-repair "<doc>" --max-rounds 3
```

*(Git Bash / macOS 用户处理 Word 亦可直接运行 `bash "<skill_dir>/scripts/word/word_ops.sh" <inspect|format|verify|word> ...`)*

---

## 四、统一质量控制与交付汇报标准

所有生成、排版或转换任务在交付前**必须**通过对应的五层质量检查（详见 [quality-control.md](./references/quality-control.md)）：
1. **第一层（文件完整性）**：非空、可正常打开、零损坏引用、源文件哈希 100% 未变。
2. **第二层（内容完整性）**：零漏段、零同长度数字篡改、零公式/上下标/图表/引文/脚注丢失、页序与章节顺序正确。
3. **第三层（视觉版式）**：零文字重叠越界、零图片/表格/公式溢出边距、零标题孤行、三线表三根横线与跨页表头齐全、零标题与正文错误粘连。
4. **第四层（理工科学术内容）**：首次出现的物理量均给出中文名、物理意义与单位（如 $k_B$、$C_{V,m}$、$C_{p,m}$、$p_{\text{ext}}$、$\gamma$），明确公式适用条件、矢标量区分与正方向规定；程序无法确定语义的项标记 `NEEDS_REVIEW`。
5. **第五层（跨格式一致性）**：双格式交付时，Word 与 PDF 的章节、正文、数值、公式、表格单元格、图注与参考文献完全一致；PDF 交付前对关键页面执行 `render` 预览检查。

### 最终向用户的交付汇报格式
1. **输出文件路径**及原文件/模板未受修改的确认。
2. **执行的操作摘要**（应用的排版规范、保护的公式/引文/表单/书签对象、自动修复轮次与动作）。
3. **五层质量检查结论**（明确列出 `PASS` / `WARN` / `NEEDS_REVIEW` / `FAIL` 状态，以及任何需人工复核的条目或未安装 Word 原生刷新时的 `Ctrl+A` -> `F9` 提示）。
