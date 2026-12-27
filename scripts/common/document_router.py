#!/usr/bin/env python3
"""智能任务分发与需求识别引擎（Intelligent Document Router）。

根据用户的自然语言请求（`query`）以及提供的输入文件/模板路径（`inputs`、`template`），
自动完成：
1. 任务意图分类与目标模块匹配（覆盖论文排版、模板适配与引用保护、PDF 版式重排、Typst 理工科讲义生成、
   双格式同源生成、PDF 原生页面编辑/表单/提取、理工科公式定义与五层质量检查、Word<->PDF 双向转换）。
2. 按需推荐最小参考文档集合（`references_to_load`），大幅降低 Agent 上下文 Token 消耗。
3. 明确用户授权门禁（`confirmation_gates`）：常规只读分析、非破坏性生成与新文件排版直接自动执行（`auto_execute: true`）；
   仅在涉及覆盖已有文件（`--overwrite`）、不可逆表单压平（`--flatten`）、重型 OCR 模型权重首次联网下载等场景提示确认。
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from status_and_log import STATUS_PASS, emit_json, ensure_utf8_stdio


# 意图关键词词典
KW_DUAL_OUTPUT = (
    "同时输出 word 和 pdf", "同时输出word和pdf", "同时生成 word 和 pdf", "同时生成word和pdf",
    "word 和 pdf 两份", "word和pdf两份", "word 和 pdf 两个", "word和pdf两个",
    "双格式", "同源生成", "docx 和 pdf", "docx和pdf",
    "既要 word 又要 pdf", "同时导出 word 和 pdf",
)
KW_STEM_AUDIT = (
    "遗漏的公式", "公式定义", "符号定义", "物理量", "量纲", "适用条件",
    "检查公式", "公式检查", "check-stem", "理工科检查", "符号说明", "单位检查", "单位问题",
)
KW_QA_AUDIT = (
    "质量检查", "完整性检查", "排版检查", "检查版式", "重叠", "越界", "漏字", "核对内容", "一致性检查",
)
KW_AUDIT_VERBS = (
    "检查", "核查", "审查", "检测", "核对", "校验", "审计", "有没有遗漏", "是否遗漏", "有无遗漏", "check-stem", "check-layout",
)
KW_PDF_NATIVE_OPS = (
    "拆成", "拆分", "拆出", "提取页", "抽页", "抽取", "切分", "分割",
    "合并", "旋转", "重排页", "调整页序", "裁剪", "白边",
    "压缩", "加密", "解密", "水印", "印章", "加页码", "页码", "提取文本", "提取表格",
    "填表", "填写表单", "表单", "渲染图片", "转图片", "截图预览",
)
KW_LAYOUT_REFORMAT = (
    "重新排版", "重新规范", "调整格式", "规范格式", "字体", "行距", "字号", "页边距", "缩进", "三线表", "排版",
)
KW_TEMPLATE_CITE = (
    "模板", "zotero", "endnote", "noteexpress", "mendeley", "文献引用", "引用域", ".dotx",
)
KW_AUTHOR_VERBS = (
    "整理", "编写", "生成", "起草", "制作", "出题", "撰写", "写一份", "编一份",
)
KW_AUTHOR_DOC_NOUNS = (
    "复习资料", "讲义", "试卷", "参考答案",
)
KW_STEM_SUBJECTS = (
    "物理", "力学", "高数", "高等数学", "线性代数", "概率", "统计", "电工", "电路",
    "热力学", "电磁学", "量子", "微积分", "方程", "公式", "定理", "推导",
)


def _contains_any(text: str, keywords: tuple[str, ...]) -> list[str]:
    low = text.lower()
    return [kw for kw in keywords if kw.lower() in low]


def route_request(
    query: str,
    inputs: list[str] | None = None,
    template: str | None = None,
) -> dict[str, Any]:
    """解析自然语言需求与输入文件特征，返回结构化执行方案。"""
    q = (query or "").strip()
    q_low = q.lower()
    in_paths = [Path(p) for p in (inputs or []) if p]
    exts = {p.suffix.lower() for p in in_paths if p.suffix}

    # 也从自然语言文本中辅助识别用户提及的文件类型与目标输出格式
    mentions_pdf_input = (".pdf" in exts) or bool(re.search(r"这份\s*pdf|该\s*pdf|现有\s*pdf|\.pdf\b", q_low))
    mentions_docx_input = bool(exts & {".docx", ".doc", ".docm"}) or bool(
        re.search(r"这篇论文|这份论文|word\s*文档|\.docx\b", q_low)
    )
    mentions_typ_input = (".typ" in exts) or (".typ" in q_low) or ("typst" in q_low)
    has_template = bool(template) or bool(exts & {".dotx", ".dotm"}) or bool(_contains_any(q_low, KW_TEMPLATE_CITE))

    wants_both_word_and_pdf = bool(_contains_any(q_low, KW_DUAL_OUTPUT)) or (
        ("word" in q_low or "docx" in q_low)
        and "pdf" in q_low
        and any(w in q_low for w in ("同时", "两个格式", "两种格式", "两个版本", "两份", "一并输出", "和 pdf", "与 pdf"))
        and not any(w in q_low for w in ("转成", "转为", "转换为", "导出为"))
    )
    wants_pdf_to_word = (
        bool(re.search(r"pdf\s*(?:转成?|转为|转换为|提取为)[^，。；,.]{0,14}?(?:word|docx)", q_low))
        or (
            mentions_pdf_input
            and bool(re.search(r"(?:转成?|转为|转换为|提取为)[^，。；,.]{0,14}?(?:word|docx)", q_low))
        )
        or (mentions_pdf_input and any(w in q_low for w in ("转 word", "转word", "转 docx", "转docx", "可编辑 word", "可编辑的 word")))
    ) and not wants_both_word_and_pdf
    wants_word_to_pdf = (
        (
            bool(re.search(r"(?:word|docx|论文)\s*(?:转成?|转为|转换为|导出为?)[^，。；,.]{0,10}?pdf", q_low))
            or (
                mentions_docx_input
                and not mentions_pdf_input
                and bool(re.search(r"(?:转成?|转为|转换为|导出为?)[^，。；,.]{0,10}?pdf", q_low))
            )
        )
        and not wants_both_word_and_pdf
        and not has_template
    )
    has_author_intent = bool(_contains_any(q_low, KW_AUTHOR_VERBS)) and (
        bool(_contains_any(q_low, KW_AUTHOR_DOC_NOUNS))
        or bool(_contains_any(q_low, KW_STEM_SUBJECTS))
        or ("pdf" in q_low and not mentions_pdf_input)
    )

    confirmation_gates: list[str] = []
    if any(w in q_low for w in ("覆盖原", "直接修改原", "替换原文件", "overwrite")):
        confirmation_gates.append("源文件硬件防覆盖开启：严禁覆盖输入原件；若需替换已有历史输出文件，须确认用户明确授权 `--overwrite`。")
    if any(w in q_low for w in ("压平", "flatten", "不可编辑表单")):
        confirmation_gates.append("表单压平 (`--flatten`) 属于不可逆操作，执行前须确认用户已明确要求固化表单域。")
    if any(w in q_low for w in ("mineru", "docling", "批量ocr")):
        confirmation_gates.append("首次运行重型 OCR (MinerU/Docling) 需下载数百 MB 模型权重，若本地未缓存须先征得用户同意。")

    # 路由优先级判定：先根据输入文件类型与核心产出目标（生成/转换/模板/重排/原生操作）确定主流程，再处理纯质检请求
    # 1. 双格式同源生成（Word + PDF 同时生成）
    if wants_both_word_and_pdf:
        route_id = "dual_source_generation"
        module = "workflows/dual_source_generator.py"
        summary = "Word 与 PDF 双格式同源生成工作流（单一验证源 -> 同时生成原生公式 DOCX 与出版级 PDF + 第五层跨格式一致性检查）"
        refs = [
            "references/conversion-workflow.md",
            "references/academic-formatting-spec.md",
            "references/typst-recipes.md",
            "references/quality-control.md",
        ]
        commands = [
            'uv run --no-project --with python-docx --with pymupdf --with typst python scripts/document_ops.py dual-generate --spec "<content_spec.json>" --out-dir "<out_dir>"',
            'uv run --no-project --with pymupdf python scripts/document_ops.py qa "<out.docx>" --paired-pdf "<out.pdf>"',
        ]

    # 2. 按照学校/期刊官方模板修改论文，或含 Zotero/EndNote 文献引用保护的 Word 处理（含附带完整性检查要求）
    elif has_template and not mentions_pdf_input:
        route_id = "word_template_and_citation_safe"
        module = "word/word_com_ops.ps1 + word/format_docx.py"
        summary = "Word 原生模板适配与文献引用保护模块（复制官方模板样式、完整保护 Zotero/EndNote/OMML/OLE/脚注修订、刷新目录域并取证校验）"
        refs = [
            "references/word-workflow.md",
            "references/academic-formatting-spec.md",
            "references/quality-control.md",
        ]
        commands = [
            'uv run --no-project python scripts/document_ops.py word inspect "<input.docx>" --format json',
            'powershell.exe -NoProfile -ExecutionPolicy Bypass -File scripts/word/word_com_ops.ps1 -Action CopyTemplateStyles -InputPath "<input.docx>" -TemplatePath "<template.dotx>"',
            'uv run --no-project python scripts/document_ops.py word verify "<input.docx>" "<styled.docx>"',
        ]

    # 3. 显式 PDF 转 Word 跨格式工作流
    elif wants_pdf_to_word:
        route_id = "pdf_to_word_conversion"
        module = "workflows/conversion_pipeline.py"
        summary = "PDF 转 Word 全流程模块（PDF 类型与 OCR 判定 -> pdf2docx 转换 -> 标题与正文合并自动拆分修复 -> 学术排版 -> 内容完整性校验）"
        refs = [
            "references/conversion-workflow.md",
            "references/reformat-and-ocr.md",
            "references/academic-formatting-spec.md",
            "references/quality-control.md",
        ]
        commands = [
            'uv run --no-project --with pymupdf --with pdf2docx --with python-docx python scripts/document_ops.py convert pdf-to-word "<input.pdf>"',
        ]

    # 4. 显式 Word 转 PDF 跨格式工作流
    elif wants_word_to_pdf:
        route_id = "word_to_pdf_conversion"
        module = "workflows/conversion_pipeline.py"
        summary = "Word 转 PDF 原生导出工作流（Word 结构检查 -> 更新目录与交叉引用 -> Word 原生引擎导出 -> 版式检查与关键页渲染预览）"
        refs = [
            "references/conversion-workflow.md",
            "references/word-workflow.md",
            "references/quality-control.md",
        ]
        commands = [
            'uv run --no-project --with pymupdf python scripts/document_ops.py convert word-to-pdf "<input.docx>"',
        ]

    # 5. 现有 PDF 修改字体 / 行距 / 页边距 / 重新排版
    elif mentions_pdf_input and _contains_any(q_low, KW_LAYOUT_REFORMAT) and not _contains_any(q_low, KW_PDF_NATIVE_OPS):
        route_id = "pdf_layout_reformat"
        module = "workflows/conversion_pipeline.py"
        summary = "现有 PDF 重排与 Word/Typst 转换模块（禁止原地硬改 PDF 字形坐标；经可编辑 DOCX/Typst 重排后导出新 PDF 并与原 PDF 逐项比对）"
        refs = [
            "references/conversion-workflow.md",
            "references/reformat-and-ocr.md",
            "references/academic-formatting-spec.md",
            "references/quality-control.md",
        ]
        commands = [
            'uv run --no-project --with pymupdf --with pdf2docx --with python-docx python scripts/document_ops.py convert pdf-reformat "<input.pdf>"',
        ]

    # 6. PDF 原生结构操作（拆分、合并、旋转、重排、裁剪、水印、表单、提取、OCR）
    elif mentions_pdf_input and (_contains_any(q_low, KW_PDF_NATIVE_OPS) or "ocr" in q_low or "扫描" in q_low):
        route_id = "pdf_native_operations"
        module = "pdf/pdf_ops.py"
        summary = "PDF 原生无损处理模块（保留书签、内部链接与交互式 AcroForm 表单，执行后运行操作感知的取证校验）"
        needs_ocr_or_form = any(w in q_low for w in ("表单", "填表", "扫描", "ocr"))
        refs = ["references/pdf-workflow.md"]
        if needs_ocr_or_form:
            refs.append("references/reformat-and-ocr.md")
        refs.append("references/quality-control.md")
        commands = [
            'uv run --no-project --with pymupdf python scripts/document_ops.py pdf inspect "<input.pdf>"',
            'uv run --no-project --with pypdf --with pymupdf python scripts/document_ops.py pdf <subcommand> ...',
            'uv run --no-project --with pymupdf python scripts/document_ops.py pdf verify "<orig.pdf>" "<out.pdf>" --mode <mode>',
        ]

    # 7. 纯理工科公式定义 / 学术内容专项检查 或 综合质量检查（仅当核心动作为检查而非编写/重新排版时进入）
    elif (
        not has_author_intent
        and not _contains_any(q_low, KW_LAYOUT_REFORMAT)
        and (_contains_any(q_low, KW_STEM_AUDIT) or _contains_any(q_low, KW_QA_AUDIT))
    ):
        route_id = "stem_and_quality_audit"
        module = "workflows/quality_control.py"
        summary = "理工科学术内容与五层质量检查模块（符号首次定义、单位量纲、适用条件、正方向规定及版式完整性核查）"
        refs = ["references/quality-control.md"]
        commands = [
            'uv run --no-project --with pymupdf python scripts/document_ops.py qa "<input_doc>" --layers 1,2,3,4',
            'uv run --no-project --with pymupdf python scripts/document_ops.py pdf check-stem "<input_doc>"',
        ]

    # 8. 从零编写理工科复习资料 / 试卷 / 公式密集讲义并输出 PDF，或编辑编译 .typ 源码 -> 优先 Typst 学术排版模块
    elif (mentions_typ_input and not _contains_any(q_low, KW_AUDIT_VERBS)) or (
        has_author_intent
        and ("pdf" in q_low or not mentions_docx_input)
        and not has_template
    ):
        route_id = "typst_academic_typesetting"
        module = "pdf/pdf_ops.py (typst-build / auto-fix)"
        summary = "Typst 理工科学术排版模块（出版级中文与数学物理公式排版、跨页重复表头三线表、编译 + STEM 公式审计 + 版式自动修复闭环）"
        refs = [
            "references/typst-recipes.md",
            "references/quality-control.md",
        ]
        commands = [
            'uv run --no-project --with typst --with pymupdf python scripts/document_ops.py auto-repair "<handout.typ>" --render-dir "<preview_pngs>"',
        ]

    # 9. 默认常规论文 / 实验报告 Word 学术排版
    else:
        route_id = "word_academic_formatting"
        module = "word/format_docx.py + word/verify_docx.py"
        summary = "Word 学术排版模块（一键结构探测 -> 中英双字体/标题层级/首行缩进/学术三线表规范化 -> 可选原生域刷新 -> 取证完整性校验）"
        refs = [
            "references/word-workflow.md",
            "references/academic-formatting-spec.md",
            "references/quality-control.md",
        ]
        commands = [
            'uv run --no-project python scripts/document_ops.py word inspect "<input.docx>" --format json',
            'uv run --no-project --with python-docx python scripts/document_ops.py word format "<input.docx>"',
            'uv run --no-project python scripts/document_ops.py word verify "<input.docx>" "<formatted.docx>"',
        ]

    return {
        "status": STATUS_PASS,
        "query": q,
        "inputs": [str(p) for p in in_paths],
        "template": template,
        "route_id": route_id,
        "selected_module": module,
        "summary": summary,
        "auto_execute": len(confirmation_gates) == 0,
        "confirmation_gates": confirmation_gates,
        "references_to_load": refs,
        "recommended_commands": commands,
    }


def main() -> int:
    ensure_utf8_stdio()
    ap = argparse.ArgumentParser(description="academic-document-master 智能任务识别与模块分发器")
    ap.add_argument("--query", required=True, help="用户的自然语言请求描述")
    ap.add_argument("--inputs", nargs="*", default=None, help="可选输入文件路径列表")
    ap.add_argument("--template", default=None, help="可选学校/期刊模板路径 (.docx/.dotx)")
    args = ap.parse_args()
    emit_json(route_request(args.query, inputs=args.inputs, template=args.template))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
