# Word 学术文档分析、规范排版与模板适配工作流

本指南供 `academic-document-master` 在执行 **Word (`.docx`) 论文、学位论文与实验报告处理** 时按需加载。OOXML 严格顺序表与底层代码片段详见 [academic-formatting-spec.md](./academic-formatting-spec.md)。

---

## 1. 标准四步执行流程（低工具调用预算）

### 第一步：零依赖只读结构探测（仅运行 1 次）

```powershell
# Windows PowerShell
uv run --no-project python "<skill_dir>/scripts/document_ops.py" word inspect "<input.docx>" --format json

# Git Bash / macOS
bash "<skill_dir>/scripts/word/word_ops.sh" inspect "<input.docx>"
```

重点读取以下字段：
- `ooxml_conformance`：`transitional` 可直接用 `python-docx`；若为 `strict`，须先通过 `word native --action ConvertToTransitional` 转为副本，或全程走桌面版 Word 原生处理。
- `recommended_route` 与 `protected_elements`：核查是否存在 OMML 公式（`omml_total_nodes`）、MathType/OLE（`ole_objects`）、Zotero/EndNote 引用域（`body_fields` 与 `note_fields`）、修订记录（`track_revisions_enabled` / `tracked_*`）、多级自动编号（`active_multilevel_numbering`）及分节符空段（`section_break_paragraphs`）。
- `layout_anomalies`：核查是否存在 `merged_heading_body_paragraphs`（标题正文粘连）、`oversized_drawings`（超宽图片）、`oversized_tables` 或未设 `keepNext` 的标题。

---

### 第二步：引擎路由选择

| 文档特征 | 首选处理路径 | 说明 |
| :--- | :--- | :--- |
| **常规 Transitional `.docx`**（调字体、标题、行距、缩进、三线表） | `document_ops.py word format`（或单次幂等 `python-docx` 脚本）+ 可选 `UpdateFields` | 速度快、严格遵循 ISO/IEC 29500 XSD 顺序、跨平台一致。 |
| **含修订模式、密集 Zotero/EndNote 引文（≥5处）或复杂多级自动编号** | 优先本机桌面版 Word 原生引擎（`word_com_ops.ps1` / VBA / AppleScript），或仅在 `python-docx` 中修改 `styles.xml` 与不触碰引文的 `pPr`/`rPr` 后交由 Word 刷新 | 防止破坏 Word 域缓存、修订链与复杂编号计数器。 |
| **学校/期刊提供官方 `.dotx` / `.docx` 模板** | Windows 执行 `word native --action CopyTemplateStyles --input "<in.docx>" --template "<tpl.dotx>"`，随后将段落 `pStyle` 映射至模板样式名 | 由 Word 原生引擎接管样式继承树，保证 100% 契合学校模板规范。 |
| **Strict OOXML 文档** | 先执行 `word native --action ConvertToTransitional` 生成 Transitional 副本后再排版 | `python-docx` 仅支持 Transitional 命名空间。 |

---

### 第三步：单次排版与原生域刷新

1. **标准基线排版 / 自定义 JSON 规范排版**：
   ```powershell
   uv run --no-project --with python-docx python "<skill_dir>/scripts/document_ops.py" word format "<input.docx>" --spec "<custom_spec.json>"
   ```
   - 若为高度定制化的学校规范（如特殊封面、奇偶页不同页眉、摘要罗马数字页码 + 正文阿拉伯数字重启页码），可参考 [academic-formatting-spec.md](./academic-formatting-spec.md) 编写单个完整的幂等 Python 脚本，通过 `bash "<skill_dir>/scripts/word/word_ops.sh" run-docx "<script.py>"` 一次性运行。
2. **刷新目录（TOC）、图表目录（TOF）、交叉引用（`REF`/`PAGEREF`）与题注序号（`SEQ`）**：
   ```powershell
   uv run --no-project python "<skill_dir>/scripts/document_ops.py" word native --action UpdateFields --input "<formatted.docx>" --in-place
   ```
   - Windows COM 若检测到断链引用（如 `错误! 未找到引用源。`），将返回退出码 `3` 并在 `field_update_errors` 中精确定位错误域代码。
   - macOS AppleScript 无法返回整数错误索引，刷新后必须运行第四步取证校验并在 Word 中目视核对。

---

### 第四步：取证级完整性与五层质检

```powershell
# 1. Word 修改前后 18 项取证对比（校验文字、数值、表格矩阵、公式指纹、图片/图表/OLE 哈希与锚点、引文、脚注、书签、修订、隐藏文字）
uv run --no-project python "<skill_dir>/scripts/document_ops.py" word verify "<input.docx>" "<formatted.docx>" --format json

# 2. 综合五层质量检查（含版式异常与理工科公式物理量审计）
uv run --no-project --with pymupdf python "<skill_dir>/scripts/document_ops.py" qa "<formatted.docx>" --original "<input.docx>"
```
