# Academic Document Master

面向论文、实验报告和理工科讲义的文档编辑 Skill。可以整理 Word 的标题、正文和三线表，拆分或重排 PDF，也可以用一份数据同时生成带可编辑公式的 Word 文档和 PDF，再核对两份成品。

[快速试用](#快速试用) · [安装为 Skill](#安装为-skill) · [常用命令](#常用命令) · [质量检查](#质量检查) · [常见问题](#常见问题)

## 快速试用

准备 Python 3.10 或更高版本、`uv` 和中文字体。以下示例在仓库根目录运行，用仓库自带的[实验报告示例](assets/dual_source_sample_schema.json)生成文件，无需安装桌面版 Word。首次运行时，`uv` 可能需要联网下载依赖。

```powershell
uv run --no-project --with python-docx --with pymupdf --with typst python scripts/document_ops.py dual-generate --spec assets/dual_source_sample_schema.json --out-dir demo
```

首次运行成功后，`demo/` 中会生成以下文件。

| 文件 | 用途 |
| --- | --- |
| `dual_source_sample_schema_dual.docx` | 在 Word 中编辑正文、表格及原生公式 |
| `dual_source_sample_schema_dual.pdf` | 查看 Typst 排出的版面，供阅读和打印 |
| `dual_source_sample_schema_dual.typ` | 查看或调整生成 PDF 的 Typst 源码 |

在终端输出中查看 `status` 和 `qa_summary`。想换成自己的内容，可以先复制示例 JSON，修改 `sections` 中的段落、公式和表格，再把 `--spec` 指向副本。示例数据和参考文献仅供演示。

## 安装为 Skill

把整个 `academic-document-master` 文件夹放入助手的技能目录，保留 [SKILL.md](SKILL.md)、`agents/`、`assets/`、`references/` 和 `scripts/` 的相对位置。如果从 GitHub 下载 ZIP，先将解压出来的顶层目录改名为 `academic-document-master`。

| 使用范围 | 目录示例 |
| --- | --- |
| 单个项目（支持项目级技能的助手） | `.agents/skills/academic-document-master/` |
| Codex 个人技能目录 | `~/.codex/skills/academic-document-master/` |
| Claude Code 个人技能目录 | `~/.claude/skills/academic-document-master/` |

也可以直接调用 [命令行入口](scripts/document_ops.py)，无需先安装到助手中。

### 在对话里使用

把文件交给助手，说明要改的内容和需要保留的部分。

> 帮我排版《大学物理实验报告.docx》。正文宋体小四，英文用 Times New Roman，行距 1.5 倍。保留封面表和公式，把实验数据表改成三线表，另存一份并核对所有读数。

> 按《学位论文模板.dotx》调整《毕业论文.docx》。保留 Zotero 引用、脚注、交叉引用和公式，更新目录，列出需要我复核的地方。

> 从《教材合集.pdf》抽出第 1–5 页和第 12–18 页，合成一份新 PDF，检查书签与页内链接。

> 整理一份单摆实验报告，写清公式中各物理量的含义、单位和适用条件。同时输出 Word 和 PDF，核对公式编号及数据表。

## 常用命令

以下 PowerShell 示例均从仓库根目录运行。请把文档名换成自己的文件路径。先设定脚本路径，检查当前环境。`--probe-uv-cache` 还会检查本机离线缓存。

```powershell
$ops = "scripts/document_ops.py"
uv run --no-project python $ops env --probe-uv-cache
```

### Word 排版与原稿比对

```powershell
uv run --no-project python $ops inspect "论文原稿.docx"
uv run --no-project --with python-docx python $ops word format "论文原稿.docx" --skip-tables 1
uv run --no-project python $ops word verify "论文原稿.docx" "论文原稿_formatted.docx"
```

示例假定第 1 张表是封面表，所以用 `--skip-tables 1` 跳过。表格从 1 开始编号，可用 `--skip-tables "1,3"` 指定多张表。输出文件重名时，按实际生成的文件名执行 `verify`。

### 更新目录、交叉引用并导出 PDF

这组命令需要桌面版 Microsoft Word。Windows 通过 PowerShell 和 COM 调用 Word，macOS 使用 AppleScript。`CopyTemplateStyles` 目前仅支持 Windows。Linux 环境可以使用上面的 JSON 和 Typst 流程生成双格式文件。

```powershell
uv run --no-project python $ops word native --action UpdateFields --input "论文原稿_formatted.docx" --output "论文原稿_updated.docx"
uv run --no-project --with pymupdf python $ops convert word-to-pdf "论文原稿_updated.docx" --render-dir "预览图"
```

已有 Word 母稿时，也可一次完成排版、原生导出和配对检查。

```powershell
uv run --no-project --with python-docx --with pymupdf python $ops dual-generate --from-docx "论文原稿.docx" --out-dir "交付稿"
```

### PDF 抽页、转 Word 与重排

```powershell
uv run --no-project --with pymupdf python $ops inspect "教材合集.pdf"
uv run --no-project --with pypdf --with pymupdf python $ops pdf split "教材合集.pdf" "选页" --pages "1-5,12-18"
uv run --no-project --with pymupdf --with pdfplumber --with pdf2docx --with python-docx python $ops convert pdf-to-word "课程报告.pdf"
```

如需修改 PDF 正文字体或行距，可以把最后一条命令的 `pdf-to-word` 改成 `pdf-reformat`。这个流程会重建可编辑文档，再调用桌面 Word 导出 PDF。复杂分栏、扫描页、跨页表格和图片公式需要逐页核对。

### Typst 编译与修复

```powershell
uv run --no-project --with typst --with pymupdf python $ops typst build "复习讲义.typ"
uv run --no-project --with typst --with pymupdf --with python-docx python $ops auto-repair "复习讲义.typ" --max-rounds 3
```

自动修复最多尝试指定的轮数。若报告列出 `undefined_symbols`，请根据原文补全符号含义及单位，再重新检查。

## 质量检查

检查分为五层，依次核对文件能否打开、内容是否完整、版面是否异常、理工科公式和符号说明，以及 Word 与 PDF 是否一致。

用 `--original` 指定修改前的原稿，用 `--paired-pdf` 指定与当前 Word 文档配套的 PDF。单独提交一个文件时，默认会把第五层标记为 `not_applicable`。

```powershell
uv run --no-project --with pymupdf python $ops qa "论文排版稿.docx" --original "论文原稿.docx" --paired-pdf "论文排版稿.pdf" --layers "1,2,3,4,5"
```

| 质检状态 | 默认退出码 | 如何处理 |
| --- | --- | --- |
| `PASS` | 0 | 已执行的项目通过。提交前再核对关键公式、数据及结论 |
| `WARN` | 0 | 阅读警告，确认版式或内容提示是否影响交付 |
| `NEEDS_REVIEW` | 1 | 按提示人工复核，例如核对扫描页转录结果 |
| `FAIL` | 1 | 查看失败层和 `errors`，定位问题后再检查 |

参数错误、文件缺失或触发防覆盖保护时，命令也可能返回退出码 2。需要逐页保留 PDF 时，请在 `qa` 中指定原稿并加 `--pdf-verify-mode lossless`。

**人工复核重点**包括公式中的加减号、重复变量的上标、读数相似的相邻列，以及多组试样与各自结论的对应关系。自动检查在这些场景中可能漏报或误报。

## 常见问题

**为什么出现 `OutputGuardError`？**

先检查输出路径是否与源文件、模板或配置文件相同。建议另存新文件。已有输出确需替换时才使用 `--overwrite`。`word native --in-place` 会直接保存到指定输入文件，只对工作副本使用。

**扫描 PDF 为什么只输出了预览图？**

没有可用的识别引擎时，程序可能返回 `NEEDS_REVIEW`。查看 `ocr_needed_pages`、`ocr_rendered_pngs` 和 `unrendered_ocr_pages`，分别确认哪些页面需要识别、哪些已经生成预览、哪些还没处理。

**如何运行回归测试？**

```powershell
uv run --no-project --with python-docx --with pypdf --with pymupdf --with pdfplumber --with typst --with pdf2docx python scripts/tests/regression_test.py
```

测试套件包含 18 项。没有可用的 Windows 桌面 Word 时，可以在命令末尾加 `--skip-word-com`。跳过的测试会标记为 `UNVERIFIED`。

## 参考文档

[排版规范](references/academic-formatting-spec.md) · [Word 操作](references/word-workflow.md) · [PDF 操作](references/pdf-workflow.md) · [转换与同源生成](references/conversion-workflow.md) · [重排与 OCR](references/reformat-and-ocr.md) · [Typst 示例](references/typst-recipes.md) · [质量检查](references/quality-control.md)

