#!/usr/bin/env python3
"""academic-document-master 统一五层质量控制系统与三轮幂等自动修复闭环引擎。

五层质量检查体系（5-Layer Quality Control）：
- 第一层（Layer 1 - 文件完整性）：文件存在与可读性、损坏检测、非空校验、源文件防覆盖哈希校验、内部图片/字体/媒体关联完整性。
- 第二层（Layer 2 - 内容完整性）：正文遗漏、同长度数值替换、公式/符号/单位异常变化、乱码/缺字/连续重复段落、图表题注参考文献留存、页序与章节顺序一致性。
- 第三层（Layer 3 - 视觉排版检查）：文字重叠越界、图片与表格超出页边距、公式溢出、标题孤行风险、异常空白页与大留白、页眉页脚冲突、三线表缺线与跨页断框、字体缺失及“标题与正文错误合并为同一段落”。
- 第四层（Layer 4 - 理工科学术内容检查）：物理量首次出现释义（中文名+物理意义+单位，内置 k_B / C_{V,m} / C_{p,m} / p_ext / γ 等标准常量提示）、上下标合法性、适用条件、矢标量区分、正方向规定、符号统一性及量纲核查（严格区分确定性程序检查与 NEEDS_REVIEW 人工复核）。
- 第五层（Layer 5 - 跨格式一致性检查）：Word (.docx) 与 PDF (.pdf) 配对核对正文与标题层级、数值与单位、公式符号、表格全部单元格数据、图片与图注、参考文献及页眉页脚。

自动修复闭环（Auto-Repair Closed Loop）：
- 默认最多执行 3 轮（`--max-rounds 3`），每轮记录修复动作与剩余问题。
- 所有自动修复均具备严格幂等性，连续两轮无改善立即停止，绝不通过删除正常正文、篡改实验数据或凭空捏造物理定义来伪造通过。
- 任一必要检查层未通过时，总状态严格聚合为 `FAIL` 或 `NEEDS_REVIEW`，绝不误报 `PASS`。
"""

from __future__ import annotations

import argparse
from collections import Counter
import difflib
import io
import json
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
COMMON_DIR = SCRIPT_DIR.parent / "common"
WORD_DIR = SCRIPT_DIR.parent / "word"
PDF_DIR = SCRIPT_DIR.parent / "pdf"
for _d in (SCRIPT_DIR, COMMON_DIR, WORD_DIR, PDF_DIR):
    if str(_d) not in sys.path:
        sys.path.insert(0, str(_d))

from file_guard import (
    OutputGuardError,
    paths_refer_to_same_file,
    sha256_file,
    staged_output_file,
)
from format_docx import format_docx_document
from inspect_docx import analyze_docx
import pdf_qa
from status_and_log import (
    EXIT_CHECK_FAILED,
    EXIT_USAGE_OR_GUARD,
    STATUS_FAIL,
    STATUS_NEEDS_REVIEW,
    STATUS_PASS,
    STATUS_WARN,
    aggregate_statuses,
    emit_json,
    ensure_utf8_stdio,
    make_log_entry,
    normalize_status,
    status_to_exit_code,
)
from verify_docx import compare as compare_docx_snapshots, snapshot_docx

_MINUS_NORM_TABLE = str.maketrans({"\u2212": "-", "\uff0d": "-"})
_MATH_ITALIC_ADJ_DIGIT_RE = re.compile(
    r"([\U0001d400-\U0001d7ff])(\d)|(\d)([\U0001d400-\U0001d7ff])"
)
NUMBER_RE = re.compile(r"(?<![A-Za-z0-9_])[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?")
EXPLICIT_PAGE_LINE_RE = re.compile(
    r"^(?:第\s*\d+\s*页(?:\s*/\s*共\s*\d+\s*页)?|page\s*\d+(?:\s*(?:of|/)\s*\d+)?|-\s*\d+\s*-)$",
    re.IGNORECASE,
)
STANDALONE_PAGE_LINE_RE = re.compile(
    r"^(?:第\s*\d+\s*页(?:\s*/\s*共\s*\d+\s*页)?|page\s*\d+(?:\s*(?:of|/)\s*\d+)?|-\s*\d+\s*-|\d{1,3})$",
    re.IGNORECASE,
)


def _normalize_math_runs_before_nfkc(s: str) -> str:
    """在 NFKC 规约前，将 PDF 数学斜体符号（如 𝑥2、2𝑥）与紧邻数字以空格分离，避免上标/乘数与变量粘连漏检。"""
    return _MATH_ITALIC_ADJ_DIGIT_RE.sub(
        lambda m: f"{m.group(1)} {m.group(2)}" if m.group(1) else f"{m.group(3)} {m.group(4)}",
        s,
    )


def _norm_nw(s: str) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", s)).translate(_MINUS_NORM_TABLE)


def _extract_clean_numbers(
    text: str,
    extra_ignore_lines: set[str] | None = None,
    *,
    keep_bare_digits: bool = False,
) -> list[str]:
    pre_s = _normalize_math_runs_before_nfkc(text)
    norm_text = unicodedata.normalize("NFKC", pre_s).translate(_MINUS_NORM_TABLE)
    page_re = EXPLICIT_PAGE_LINE_RE if keep_bare_digits else STANDALONE_PAGE_LINE_RE
    kept: list[str] = []
    for ln in norm_text.splitlines():
        st = ln.strip()
        if not st:
            continue
        if page_re.match(st) or "........" in st or "……" in st:
            continue
        if extra_ignore_lines and _norm_nw(st) in extra_ignore_lines:
            continue
        kept.append(st)
    return NUMBER_RE.findall("\n".join(kept))


def _check_typst_syntax_and_compile(target: Path, code: str) -> list[str]:
    """检查 Typst 源码括号/引号/注释配对完整性，并在已安装 typst 编译器时执行内存级编译语法校验。"""
    errs: list[str] = []
    stack: list[tuple[str, int]] = []
    pairs = {"(": ")", "[": "]", "{": "}"}
    closing = {")": "(", "]": "[", "}": "{"}
    i = 0
    n = len(code)
    line_no = 1
    in_str = False
    str_line = 1
    block_comment_depth = 0
    comment_line = 1

    while i < n:
        ch = code[i]
        nxt = code[i + 1] if i + 1 < n else ""
        if ch == "\n":
            line_no += 1
            i += 1
            continue
        if in_str:
            if ch == "\\" and i + 1 < n:
                if code[i + 1] == "\n":
                    line_no += 1
                i += 2
                continue
            if ch == '"':
                in_str = False
            i += 1
            continue
        if block_comment_depth > 0:
            if ch == "/" and nxt == "*":
                block_comment_depth += 1
                i += 2
                continue
            if ch == "*" and nxt == "/":
                block_comment_depth -= 1
                i += 2
                continue
            i += 1
            continue
        if ch == "/" and nxt == "/":
            while i < n and code[i] != "\n":
                i += 1
            continue
        if ch == "/" and nxt == "*":
            block_comment_depth = 1
            comment_line = line_no
            i += 2
            continue
        if ch == '"':
            in_str = True
            str_line = line_no
            i += 1
            continue
        if ch == "\\" and i + 1 < n:
            i += 2
            continue
        if ch in pairs:
            stack.append((ch, line_no))
        elif ch in closing:
            if not stack or stack[-1][0] != closing[ch]:
                errs.append(f"Typst 语法损坏：第 {line_no} 行遇到未匹配的闭合括号 '{ch}'。")
                break
            stack.pop()
        i += 1

    if in_str:
        errs.append(f"Typst 语法损坏：第 {str_line} 行存在未闭合的双引号字符串。")
    if block_comment_depth > 0:
        errs.append(f"Typst 语法损坏：第 {comment_line} 行存在未闭合的块注释 '/*'。")
    if stack:
        op_ch, op_ln = stack[-1]
        errs.append(f"Typst 语法损坏：第 {op_ln} 行存在未闭合的括号 '{op_ch}'。")

    if not errs:
        try:
            import typst

            font_paths = [p for p in (r"C:\Windows\Fonts", "/System/Library/Fonts", "/usr/share/fonts") if Path(p).is_dir()]
            typst.compile(str(target), font_paths=font_paths or None)
        except ImportError:
            pass
        except Exception as exc:
            errs.append(f"Typst 编译检查未通过: {exc}")

    return errs


# ---------------------------------------------------------------------------
# Layer 1: 文件完整性检查
# ---------------------------------------------------------------------------

def check_layer1_file_integrity(
    target: Path,
    *,
    original: Path | None = None,
    expected_original_sha256: str | None = None,
) -> dict[str, Any]:
    """第一层：检查文件存在、非空、未损坏、未覆盖源文件及内部媒体/图片/字体资源完整。"""
    errors: list[str] = []
    warnings: list[str] = []
    ext = target.suffix.lower()

    if not target.exists() or not target.is_file():
        return {"status": STATUS_FAIL, "errors": [f"输出文件不存在或不是普通文件: {target}"], "warnings": []}

    size_bytes = target.stat().st_size
    if size_bytes <= 0:
        return {"status": STATUS_FAIL, "errors": [f"输出文件为空 (0 字节): {target}"], "warnings": []}

    if original is not None:
        if paths_refer_to_same_file(target, original):
            errors.append(f"源文件防覆盖违规：输出路径 '{target}' 与源文件 '{original}' 指向同一物理文件！")
        if expected_original_sha256 and original.is_file():
            cur_sha = sha256_file(original)
            if cur_sha != expected_original_sha256:
                errors.append("源文件完整性违规：源文件的 SHA-256 在处理前后发生了变化！")

    resources_summary: dict[str, Any] = {"size_bytes": size_bytes}

    if ext == ".docx":
        if not zipfile.is_zipfile(target):
            errors.append("DOCX 文件损坏：不是合法的 ZIP/OOXML 归档。")
        else:
            snap = snapshot_docx(target)
            if snap.get("invalid_package") or snap.get("package_errors"):
                errors.append(f"DOCX 包核心关系缺失或损坏: {snap.get('package_errors')}")
            if snap.get("xml_errors"):
                errors.append(f"DOCX 内部 XML 语法损坏: {snap['xml_errors']}")
            if snap.get("broken_media_refs"):
                errors.append(f"DOCX 内嵌图片/图表/OLE 媒体资源缺失或为 0 字节: {snap['broken_media_refs']}")
            if snap.get("broken_hf_refs"):
                errors.append(f"DOCX 页眉/页脚关系目标缺失: {snap['broken_hf_refs']}")
            if not snap.get("invalid_package"):
                resources_summary["images"] = snap["invariants"]["valid_image_refs"]
                resources_summary["charts"] = snap["invariants"]["valid_chart_refs"]
                resources_summary["ole_objects"] = snap["invariants"]["valid_ole_refs"]
                resources_summary["media_files"] = snap["invariants"]["referenced_media_files"]

    elif ext == ".pdf":
        with open(target, "rb") as fh:
            hdr = fh.read(1024)
        if b"%PDF-" not in hdr:
            errors.append("PDF 文件头损坏：缺少 %PDF- 标识。")
        else:
            try:
                import pymupdf

                doc = pymupdf.open(target)
                try:
                    if doc.needs_pass:
                        warnings.append("PDF 受密码保护，跳过内部页面流解包检查。")
                    else:
                        if doc.page_count <= 0:
                            errors.append("PDF 页数为 0。")
                        resources_summary["pages"] = doc.page_count
                        bad_imgs = 0
                        total_imgs = 0
                        for idx in range(doc.page_count):
                            pg = doc.load_page(idx)
                            for im in pg.get_images(full=False):
                                total_imgs += 1
                                try:
                                    ex = doc.extract_image(int(im[0]))
                                    if not ex or not ex.get("image"):
                                        bad_imgs += 1
                                except Exception:
                                    bad_imgs += 1
                        resources_summary["image_refs"] = total_imgs
                        if bad_imgs > 0:
                            errors.append(f"PDF 内部有 {bad_imgs} 个内嵌图像流损坏或无法提取。")
                finally:
                    doc.close()
            except Exception as exc:
                errors.append(f"PDF 无法正常打开或已损坏: {exc}")

    elif ext == ".typ":
        try:
            code = target.read_text(encoding="utf-8")
            missing_assets: list[str] = []
            for m_img in re.finditer(r'#image\(\s*"([^"]+)"', code):
                img_p = (target.parent / m_img.group(1)).resolve()
                if not img_p.is_file() or img_p.stat().st_size == 0:
                    missing_assets.append(m_img.group(1))
            if missing_assets:
                errors.append(f"Typst 源码引用的外部图片资源缺失或为空: {missing_assets}")
            syn_errs = _check_typst_syntax_and_compile(target, code)
            errors.extend(syn_errs)
            resources_summary["chars"] = len(code)
        except UnicodeDecodeError as exc:
            errors.append(f"Typst 文件非合法 UTF-8 编码: {exc}")

    else:
        errors.append(f"不支持的文件类型: {ext}（仅支持 .docx / .pdf / .typ）")

    status = STATUS_FAIL if errors else (STATUS_WARN if warnings else STATUS_PASS)
    return {
        "status": status,
        "file": str(target),
        "resources": resources_summary,
        "errors": errors,
        "warnings": warnings,
    }


# ---------------------------------------------------------------------------
# Layer 2: 内容完整性检查
# ---------------------------------------------------------------------------

def _audit_single_document_text_hygiene(paragraphs: list[str]) -> tuple[list[str], list[str]]:
    """对单文档文本流检测乱码替换符（\ufffd）与异常连续重复段落。"""
    errors: list[str] = []
    warnings: list[str] = []
    joined = "\n".join(paragraphs)
    if "\ufffd" in joined:
        cnt = joined.count("\ufffd")
        errors.append(f"检测到 {cnt} 处编码乱码/缺字替换符 (U+FFFD '')。")

    dup_samples: list[str] = []
    prev_norm = ""
    for p in paragraphs:
        s = p.strip()
        nw = _norm_nw(s)
        if len(nw) >= 18 and nw == prev_norm:
            dup_samples.append(s[:45])
        if nw:
            prev_norm = nw
    if dup_samples:
        errors.append(f"检测到 {len(dup_samples)} 处异常连续重复段落: {dup_samples[:3]}")
    return errors, warnings


def check_layer2_content_integrity(
    target: Path,
    *,
    original: Path | None = None,
    pdf_verify_mode: str = "auto",
    allow_text_changes: bool = False,
    allow_paragraph_splits: bool = False,
    allow_number_changes: bool = False,
) -> dict[str, Any]:
    """第二层：检查正文遗漏、数值/公式/符号变化、乱码/重复段落、图表引用留存及页序章节顺序。"""
    ext = target.suffix.lower()
    errors: list[str] = []
    warnings: list[str] = []
    needs_review: list[str] = []

    if ext == ".docx":
        snap_t = snapshot_docx(target)
        if snap_t.get("invalid_package"):
            return {"status": STATUS_FAIL, "errors": ["目标 DOCX 包结构无效，无法提取正文。"], "warnings": [], "needs_review": []}
        hyg_err, hyg_warn = _audit_single_document_text_hygiene(snap_t["_non_field_paragraphs"])
        errors.extend(hyg_err)
        warnings.extend(hyg_warn)
        if snap_t["metrics"]["non_field_char_count"] == 0 and snap_t["invariants"]["tables"] == 0 and snap_t["invariants"]["valid_image_refs"] == 0:
            errors.append("DOCX 文档无任何有效正文、表格或图片内容。")

        if original is not None and original.suffix.lower() == ".docx":
            snap_o = snapshot_docx(original)
            cmp_st, cmp_errs, cmp_warns = compare_docx_snapshots(
                snap_o,
                snap_t,
                allow_text_changes=allow_text_changes,
                allow_paragraph_splits=allow_paragraph_splits,
                allow_number_changes=allow_number_changes,
            )
            errors.extend(cmp_errs)
            warnings.extend(cmp_warns)

    elif ext == ".pdf":
        import pymupdf

        doc = pymupdf.open(target)
        paras: list[str] = []
        try:
            if not doc.needs_pass:
                for i in range(doc.page_count):
                    for blk in doc.load_page(i).get_text("blocks"):
                        if len(blk) >= 7 and blk[6] == 0 and str(blk[4]).strip():
                            paras.append(str(blk[4]).strip())
        finally:
            doc.close()
        hyg_err, hyg_warn = _audit_single_document_text_hygiene(paras)
        errors.extend(hyg_err)
        warnings.extend(hyg_warn)

        if original is not None and original.suffix.lower() == ".pdf":
            v_ns = argparse.Namespace(
                original=str(original),
                modified=str(target),
                mode=pdf_verify_mode,
                pages=None,
                angle=0,
                extra_originals=None,
                expect_same_pages=False,
                allow_flattened=False,
                allow_review=True,
            )
            buf = io.StringIO()
            with redirect_stdout(buf):
                pdf_qa.cmd_verify(v_ns)
            v_rep = json.loads(buf.getvalue())
            errors.extend(v_rep.get("issues", []))
            if v_rep.get("reason") and normalize_status(v_rep.get("status")) == STATUS_FAIL:
                errors.append(str(v_rep["reason"]))
            elif normalize_status(v_rep.get("status")) == STATUS_FAIL and not v_rep.get("issues"):
                errors.append("PDF 底层取证对比未通过。")
            needs_review.extend(v_rep.get("needs_review", []))
            warnings.extend(v_rep.get("warnings", []))

    elif ext == ".typ":
        txt = target.read_text(encoding="utf-8")
        paras = [p.strip() for p in re.split(r"\n{2,}", txt) if p.strip() and not p.lstrip().startswith(("#", "//"))]
        hyg_err, hyg_warn = _audit_single_document_text_hygiene(paras)
        errors.extend(hyg_err)
        warnings.extend(hyg_warn)

        if original is not None and original.suffix.lower() == ".typ":
            orig_txt = original.read_text(encoding="utf-8")

            def _strip_typ_comments_and_set(src_s: str) -> str:
                no_blk = re.sub(r"/\*[\s\S]*?\*/", "", src_s)
                kept_lns = []
                for ln in no_blk.splitlines():
                    clean_ln = re.sub(r"//.*$", "", ln).strip()
                    if not clean_ln or clean_ln.startswith(("#set ", "#show ")):
                        continue
                    kept_lns.append(clean_ln)
                return "\n".join(kept_lns)

            orig_clean = _strip_typ_comments_and_set(orig_txt)
            tgt_clean = _strip_typ_comments_and_set(txt)
            orig_nums = _extract_clean_numbers(orig_clean)
            tgt_nums = _extract_clean_numbers(tgt_clean)
            if orig_nums != tgt_nums and not allow_number_changes:
                errors.append(
                    f"Typst 数值内容发生变化 ({len(orig_nums)} -> {len(tgt_nums)} 个数值): "
                    f"原稿={orig_nums[:8]} vs 当前={tgt_nums[:8]}"
                )
            if _norm_nw(orig_clean) != _norm_nw(tgt_clean):
                msg = "Typst 源码正文/公式内容相对于原稿发生了修改。"
                if allow_text_changes:
                    warnings.append(msg)
                else:
                    errors.append(msg + "（如系授权改写请传 --allow-text-changes）")

    if errors:
        st = STATUS_FAIL
    elif needs_review:
        st = STATUS_NEEDS_REVIEW
    elif warnings:
        st = STATUS_WARN
    else:
        st = STATUS_PASS

    return {
        "status": st,
        "compared_against_original": str(original) if original else None,
        "errors": errors,
        "needs_review": needs_review,
        "warnings": warnings,
    }


# ---------------------------------------------------------------------------
# Layer 3: 视觉排版检查
# ---------------------------------------------------------------------------

def check_layer3_visual_layout(target: Path) -> dict[str, Any]:
    """第三层：针对 PDF 几何坐标或 Word OOXML 版式属性检查越界、重叠、孤行、三线表缺线、图片溢出及标题正文粘连。"""
    ext = target.suffix.lower()
    if ext == ".pdf":
        rep = pdf_qa.analyze_pdf_layout(target)
        rep["status"] = normalize_status(rep["status"])
        return rep

    if ext == ".docx":
        info = analyze_docx(target)
        la = info["layout_anomalies"]
        errors: list[str] = []
        warnings: list[str] = []

        if la["merged_heading_body_paragraphs"]:
            errors.append(
                f"检测到 {len(la['merged_heading_body_paragraphs'])} 处标题与正文被错误合并为同一段落: {la['merged_heading_body_paragraphs'][:3]}"
            )
        if la["oversized_drawings"]:
            errors.append(
                f"检测到 {len(la['oversized_drawings'])} 张图片超出页面版心边距: {la['oversized_drawings'][:3]}"
            )
        if la["oversized_tables"]:
            errors.append(
                f"检测到 {len(la['oversized_tables'])} 个表格宽度超出页面版心边距: {la['oversized_tables'][:3]}"
            )

        # 检查数据表是否满足学术三线表与跨页表头规范
        bad_tables: list[str] = []
        for t in info["tables"]:
            if t["role_hint"] == "data-table":
                if t["border_kind"] == "top-bottom-only":
                    bad_tables.append(f"Table {t['index']}: 三线表缺少表头底部分隔栏目线")
                elif t["border_kind"] not in ("three-line",):
                    warnings.append(f"Table {t['index']}: 当前边框类型为 `{t['border_kind']}`（非标准学术三线表）")
                if t["rows"] >= 6 and t["header_rows_marked"] == 0:
                    warnings.append(f"Table {t['index']} ({t['rows']} 行): 未设置跨页重复表头 (w:tblHeader)")
        if bad_tables:
            errors.append("; ".join(bad_tables))

        if la["headings_missing_keep_next"]:
            warnings.append(
                f"有 {len(la['headings_missing_keep_next'])} 个标题未开启 `keepNext`（与下段同页），存在页底标题孤行风险。"
            )
        if info["counts"]["consecutive_empty_spacers"] >= 4:
            warnings.append(
                f"存在 {info['counts']['consecutive_empty_spacers']} 处连续空段落留白，建议改用段前/段后间距。"
            )

        status = STATUS_FAIL if errors else (STATUS_WARN if warnings else STATUS_PASS)
        return {
            "status": status,
            "file": str(target),
            "layout_anomalies": la,
            "errors": errors,
            "warnings": warnings,
        }

    if ext == ".typ":
        code = target.read_text(encoding="utf-8")
        errors = []
        warnings = []
        if "stroke: (x, y) =>" in code and "table.hline" in code:
            errors.append("Typst 表格同时混用了单元格 stroke 回调与 table.hline，在 Typst 0.15+ 中会导致三线表丢失 0.6pt 表头分隔线。")
        if "#show heading" in code and "sticky: true" not in code:
            warnings.append("Typst 标题未设置 `set block(sticky: true)`，可能产生页底标题孤行。")
        st = STATUS_FAIL if errors else (STATUS_WARN if warnings else STATUS_PASS)
        return {"status": st, "file": str(target), "errors": errors, "warnings": warnings}

    return {"status": STATUS_PASS, "note": f"跳过不支持第三层版式检查的文件格式: {ext}"}


# ---------------------------------------------------------------------------
# Layer 4: 理工科学术内容检查
# ---------------------------------------------------------------------------

def check_layer4_stem_academic(target: Path) -> dict[str, Any]:
    """第四层：理工科公式符号首次释义、单位量纲、上下标语法、适用条件、矢标量区分与符号一致性检查。"""
    rep = pdf_qa.analyze_stem_content(target)
    if rep["equations_scanned"] == 0:
        return {
            "status": STATUS_PASS,
            "equations_scanned": 0,
            "note": "文档未包含数学/物理公式，第四层理工科检查自动豁免通过。",
            "detail": rep,
        }
    rep["status"] = normalize_status(rep["status"])
    return rep


# ---------------------------------------------------------------------------
# Layer 5: Word (.docx) <-> PDF (.pdf) 跨格式一致性检查
# ---------------------------------------------------------------------------

def _extract_docx_omml_equation_records(docx_path: Path) -> list[dict[str, Any]]:
    """按文档顺序提取 DOCX 中每个原生 `<m:oMath>` 公式的分子->分母有序数值序列与变量序列，用于跨格式逐式核对。"""
    m_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    def _lname(tag: str) -> str:
        return tag.rsplit("}", 1)[-1] if "}" in tag else tag

    def _walk_omml(el: ET.Element) -> str:
        ln = _lname(el.tag)
        if ln == "t" and el.tag.startswith(f"{{{m_ns}}}"):
            return el.text or ""
        if ln == "f":
            num = el.find(f"{{{m_ns}}}num")
            den = el.find(f"{{{m_ns}}}den")
            return f" ( {_walk_omml(num) if num is not None else ''} ) / ( {_walk_omml(den) if den is not None else ''} ) "
        if ln.endswith("Pr"):
            return ""
        return " ".join(_walk_omml(c) for c in el)

    records: list[dict[str, Any]] = []
    with zipfile.ZipFile(docx_path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            return records
        root = ET.fromstring(zf.read("word/document.xml"))
        body = root.find(f"{{{w_ns}}}body")
        if body is None:
            return records

        for child in body:
            cln = _lname(child.tag)
            if cln == "p":
                for om in child.findall(f".//{{{m_ns}}}oMath"):
                    expr = unicodedata.normalize("NFKC", _walk_omml(om)).translate(_MINUS_NORM_TABLE)
                    nums = NUMBER_RE.findall(expr)
                    records.append({"number": None, "expr": expr.strip(), "numbers": nums})
            elif cln == "tbl":
                rows = child.findall(f"{{{w_ns}}}tr")
                if len(rows) == 1:
                    cells = rows[0].findall(f"{{{w_ns}}}tc")
                    oms = rows[0].findall(f".//{{{m_ns}}}oMath")
def _extract_docx_omml_equation_records(docx_path: Path) -> list[dict[str, Any]]:
    """按文档顺序提取 DOCX 中每个原生 `<m:oMath>` 公式的有序数值序列、分式 `(分子, 分母)` 结构与上标 `(底数, 上标)` 结构。"""
    m_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    def _lname(tag: str) -> str:
        return tag.rsplit("}", 1)[-1] if "}" in tag else tag

    def _walk_omml(el: ET.Element) -> str:
        ln = _lname(el.tag)
        if ln == "t" and el.tag.startswith(f"{{{m_ns}}}"):
            return el.text or ""
        if ln == "f":
            num = el.find(f"{{{m_ns}}}num")
            den = el.find(f"{{{m_ns}}}den")
            return f" ( {_walk_omml(num) if num is not None else ''} ) / ( {_walk_omml(den) if den is not None else ''} ) "
        if ln.endswith("Pr"):
            return ""
        return " ".join(_walk_omml(c) for c in el)

    def _plain_omml_nw(el: ET.Element | None) -> str:
        if el is None:
            return ""
        parts: list[str] = []

        def _collect(node: ET.Element) -> None:
            ln = _lname(node.tag)
            if ln.endswith("Pr"):
                return
            if ln == "t" and node.tag.startswith(f"{{{m_ns}}}"):
                if node.text:
                    parts.append(node.text)
                return
            for ch in node:
                _collect(ch)

        _collect(el)
        raw_nw = _norm_nw("".join(parts))
        while len(raw_nw) >= 2 and raw_nw[0] == "(" and raw_nw[-1] == ")":
            depth = 0
            balanced = True
            for i_c, ch_c in enumerate(raw_nw):
                if ch_c == "(":
                    depth += 1
                elif ch_c == ")":
                    depth -= 1
                    if depth == 0 and i_c < len(raw_nw) - 1:
                        balanced = False
                        break
            if balanced and depth == 0:
                raw_nw = raw_nw[1:-1]
            else:
                break
        return raw_nw

    def _collect_struct(om: ET.Element) -> tuple[list[tuple[str, str]], list[tuple[str, str]]]:
        fracs: list[tuple[str, str]] = []
        sups: list[tuple[str, str]] = []

        def _visit(node: ET.Element) -> None:
            ln = _lname(node.tag)
            if ln.endswith("Pr"):
                return
            if ln == "f":
                num_s = _plain_omml_nw(node.find(f"{{{m_ns}}}num"))
                den_s = _plain_omml_nw(node.find(f"{{{m_ns}}}den"))
                if num_s or den_s:
                    fracs.append((num_s, den_s))
            elif ln in ("sSup", "sSubSup"):
                base_s = _plain_omml_nw(node.find(f"{{{m_ns}}}e"))
                sup_s = _plain_omml_nw(node.find(f"{{{m_ns}}}sup"))
                if base_s and sup_s:
                    sups.append((base_s, sup_s))
            for ch in node:
                _visit(ch)

        _visit(om)
        return fracs, sups

    records: list[dict[str, Any]] = []
    with zipfile.ZipFile(docx_path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            return records
        root = ET.fromstring(zf.read("word/document.xml"))
        body = root.find(f"{{{w_ns}}}body")
        if body is None:
            return records

        for child in body:
            cln = _lname(child.tag)
            if cln == "p":
                for om in child.findall(f".//{{{m_ns}}}oMath"):
                    expr = unicodedata.normalize("NFKC", _walk_omml(om)).translate(_MINUS_NORM_TABLE)
                    nums = NUMBER_RE.findall(expr)
                    fracs, sups = _collect_struct(om)
                    records.append({
                        "number": None,
                        "expr": expr.strip(),
                        "plain_nw": _plain_omml_nw(om),
                        "numbers": nums,
                        "fractions": fracs,
                        "superscripts": sups,
                    })
            elif cln == "tbl":
                rows = child.findall(f"{{{w_ns}}}tr")
                if len(rows) == 1:
                    cells = rows[0].findall(f"{{{w_ns}}}tc")
                    oms = rows[0].findall(f".//{{{m_ns}}}oMath")
                    if oms:
                        eq_num = None
                        if len(cells) == 2:
                            c2_txt = "".join(t.text or "" for t in cells[1].iter(f"{{{w_ns}}}t")).strip()
                            if re.fullmatch(r"\(\d+(?:\.\d+)*\)", c2_txt):
                                eq_num = c2_txt
                        for om in oms:
                            expr = unicodedata.normalize("NFKC", _walk_omml(om)).translate(_MINUS_NORM_TABLE)
                            nums = NUMBER_RE.findall(expr)
                            fracs, sups = _collect_struct(om)
                            records.append({
                                "number": eq_num,
                                "expr": expr.strip(),
                                "plain_nw": _plain_omml_nw(om),
                                "numbers": nums,
                                "fractions": fracs,
                                "superscripts": sups,
                            })
    return records


def _extract_pdf_visual_lines(
    pdoc: Any,
    hf_ignore_nw: set[str],
    title_header_nw: str | None = None,
) -> list[dict[str, Any]]:
    """按 `(page, y_center, x0)` 视觉阅读顺序聚类 PDF 水平行，保留每个词元的 `(x0, x1, nw)` 几何区间以精确核对表格列序。"""
    visual_lines: list[dict[str, Any]] = []
    for p_idx in range(pdoc.page_count):
        pg = pdoc.load_page(p_idx)
        pg_h = float(pg.rect.height)
        words = pg.get_text("words") or []
        if not words:
            continue
        sorted_w = sorted(words, key=lambda w: (round((float(w[1]) + float(w[3])) * 0.5, 1), float(w[0])))
        clusters: list[dict[str, Any]] = []
        for w in sorted_w:
            x0, y0, x1, y1, wtxt = float(w[0]), float(w[1]), float(w[2]), float(w[3]), str(w[4]).strip()
            if not wtxt:
                continue
            yc = (y0 + y1) * 0.5
            if clusters and abs(yc - clusters[-1]["yc"]) <= 5.0:
                clusters[-1]["items"].append((x0, x1, wtxt))
                n_it = len(clusters[-1]["items"])
                clusters[-1]["yc"] = (clusters[-1]["yc"] * (n_it - 1) + yc) / n_it
            else:
                clusters.append({"page": p_idx + 1, "yc": yc, "items": [(x0, x1, wtxt)]})

        for cl in clusters:
            cl["items"].sort(key=lambda item: item[0])
            line_str = " ".join(tok for _x0, _x1, tok in cl["items"]).strip()
            if not line_str or EXPLICIT_PAGE_LINE_RE.match(line_str):
                continue
            in_hf_margin = (cl["yc"] < 65.0) or (pg_h > 150.0 and cl["yc"] > pg_h - 65.0)
            if in_hf_margin and re.fullmatch(r"\d{1,3}", line_str):
                continue
            nw = _norm_nw(line_str)
            # 过滤位于页眉区（<50pt）的重复文档主标题页眉，避免干扰正文字符计数
            if cl["yc"] < 50.0 and title_header_nw and nw == title_header_nw:
                continue
            if nw in hf_ignore_nw or "........" in line_str or "……" in line_str:
                continue
            visual_lines.append({
                "page": cl["page"],
                "yc": cl["yc"],
                "x0": min(it[0] for it in cl["items"]),
                "x1": max(it[1] for it in cl["items"]),
                "text": line_str,
                "nw": nw,
                "items": [(x0, x1, _norm_nw(tok)) for x0, x1, tok in cl["items"] if _norm_nw(tok)],
            })
    return visual_lines


def _extract_pdf_page_math_geometry(pdoc: Any) -> dict[int, dict[str, Any]]:
    """提取每页全部非空字形的基线 (`origin_y`)、字号 (`size`)、包围盒及水平分式线 (`bars`)，用于核对公式上标与分母范围。"""
    geom: dict[int, dict[str, Any]] = {}
    for p_idx in range(pdoc.page_count):
        pg = pdoc.load_page(p_idx)
        chars: list[dict[str, Any]] = []
        raw = pg.get_text("rawdict") or {}
        for blk in raw.get("blocks", []):
            if blk.get("type") != 0:
                continue
            for ln in blk.get("lines", []):
                for sp in ln.get("spans", []):
                    sz = float(sp.get("size") or 0.0)
                    for ch_obj in sp.get("chars", []):
                        raw_c = str(ch_obj.get("c") or "")
                        if not raw_c.strip():
                            continue
                        norm_c = _norm_nw(raw_c)
                        if not norm_c:
                            continue
                        bb = ch_obj.get("bbox") or (0.0, 0.0, 0.0, 0.0)
                        orig = ch_obj.get("origin") or (bb[0], bb[3])
                        chars.append({
                            "c": norm_c,
                            "size": sz,
                            "x0": float(bb[0]),
                            "y0": float(bb[1]),
                            "x1": float(bb[2]),
                            "y1": float(bb[3]),
                            "cx": 0.5 * (float(bb[0]) + float(bb[2])),
                            "cy": 0.5 * (float(bb[1]) + float(bb[3])),
                            "origin_y": float(orig[1]),
                        })
        bars: list[dict[str, float]] = []
        for dr in pg.get_drawings() or []:
            r = dr.get("rect")
            if r is None:
                continue
            w = float(r.x1) - float(r.x0)
            h = abs(float(r.y1) - float(r.y0))
            # 分式横线高度极薄 (<=2.5pt) 且宽度处于单公式范围 (2.5pt ~ 200pt)，排除整栏表格框线
            if h <= 2.5 and 2.5 <= w <= 200.0:
                bars.append({
                    "x0": float(r.x0),
                    "x1": float(r.x1),
                    "y": 0.5 * (float(r.y0) + float(r.y1)),
                    "w": w,
                })
        geom[p_idx + 1] = {
            "page_width": float(pg.rect.width),
            "chars": chars,
            "bars": bars,
        }
    return geom


def _strip_balanced_outer_parens(s: str) -> str:
    cur = s
    while len(cur) >= 2 and cur[0] == "(" and cur[-1] == ")":
        d = 0
        ok = True
        for idx, ch in enumerate(cur):
            if ch == "(":
                d += 1
            elif ch == ")":
                d -= 1
                if d == 0 and idx < len(cur) - 1:
                    ok = False
                    break
        if ok and d == 0:
            cur = cur[1:-1]
        else:
            break
    return cur


def _verify_equation_geometry_in_pdf(
    eq_rec: dict[str, Any],
    visual_lines: list[dict[str, Any]],
    page_geom: dict[int, dict[str, Any]],
    errors: list[str],
    needs_review: list[str],
) -> None:
    """结合字符基线 (`origin_y`)、字号缩放与分式横线水平覆盖范围，校验 PDF 公式与 DOCX OMML 结构一致性。"""
    exp_fracs = list(eq_rec.get("fractions") or [])
    exp_sups = list(eq_rec.get("superscripts") or [])
    if not exp_fracs and not exp_sups:
        return

    eq_no = eq_rec.get("number")
    label = f"公式 {eq_no}" if eq_no else f"公式 `{eq_rec.get('expr', '')[:28]}`"
    target_page: int | None = None
    eq_yc: float | None = None
    eq_num_x0: float = 99999.0

    if eq_no:
        eq_no_nw = _norm_nw(eq_no)
        for vl in visual_lines:
            p_w = page_geom.get(vl["page"], {}).get("page_width", 595.0)
            for ix0, _ix1, it_nw in vl["items"]:
                if eq_no_nw in it_nw and ix0 >= p_w * 0.55:
                    target_page = vl["page"]
                    eq_yc = vl["yc"]
                    eq_num_x0 = ix0
                    break
            if target_page is not None:
                break
    else:
        plain_nw = eq_rec.get("plain_nw") or ""
        lhs_probe = plain_nw.split("=", 1)[0] + "=" if "=" in plain_nw else plain_nw[:6]
        if len(lhs_probe) >= 2:
            for vl in visual_lines:
                if lhs_probe in vl["nw"]:
                    target_page = vl["page"]
                    eq_yc = vl["yc"]
                    break

    if target_page is None or eq_yc is None or target_page not in page_geom:
        needs_review.append(f"{label} 未能在 PDF 中唯一定位几何区域以核对上标/分式范围，请人工复核。")
        return

    pg_data = page_geom[target_page]
    p_w_cur = pg_data.get("page_width", 595.0)
    # 以紧邻的宽幅正文/标题行以及同页相邻公式编号行中点作为上下硬边界，防止连续行间公式互相串界
    y_top = eq_yc - 32.0
    y_bot = eq_yc + 34.0
    for vl in visual_lines:
        if vl["page"] != target_page:
            continue
        line_w = vl["x1"] - vl["x0"]
        has_other_eq_num = any(
            ix0 >= p_w_cur * 0.55 and re.fullmatch(r"\(\d+(?:\.\d+)*\)", it_nw)
            for ix0, _ix1, it_nw in vl["items"]
        )
        if has_other_eq_num and abs(vl["yc"] - eq_yc) > 14.0:
            mid_y = 0.5 * (eq_yc + vl["yc"])
            if vl["yc"] < eq_yc:
                y_top = max(y_top, mid_y)
            else:
                y_bot = min(y_bot, mid_y)
        elif line_w > 140.0 and abs(vl["yc"] - eq_yc) > 13.0:
            if vl["yc"] < eq_yc:
                y_top = max(y_top, vl["yc"] + 7.0)
            else:
                y_bot = min(y_bot, vl["yc"] - 7.0)

    band_chars = [
        c for c in pg_data["chars"]
        if y_top <= c["cy"] <= y_bot and c["x1"] < eq_num_x0 - 6.0
    ]
    band_bars = [
        b for b in pg_data["bars"]
        if y_top <= b["y"] <= y_bot and b["x1"] < eq_num_x0 - 6.0
    ]
    if not band_chars:
        needs_review.append(f"{label} 在 PDF 对应区域未提取到数学字形，请人工复核。")
        return

    # 1. 核对分式横线覆盖的分子与分母（拦截 1/2 x 与 1/(2x)、4/5 x 与 4/(5x) 等分母范围变化）
    if exp_fracs:
        if len(band_bars) != len(exp_fracs):
            needs_review.append(
                f"跨格式{label}分式横线结构不匹配（DOCX 含 {len(exp_fracs)} 个分式，PDF 检出 {len(band_bars)} 条分式线），请人工复核。"
            )
        else:
            def _ordered_region_str(region_chars: list[dict[str, Any]], inner_bars: list[dict[str, float]]) -> str:
                if not region_chars:
                    return ""
                if not inner_bars:
                    return _strip_balanced_outer_parens(
                        "".join(c["c"] for c in sorted(region_chars, key=lambda c: c["x0"]))
                    )
                # 含嵌套子分式线时，按子分式线自上而下分层、层内自左向右拼接
                cuts = sorted(b["y"] for b in inner_bars)
                layers: list[list[dict[str, Any]]] = [[] for _ in range(len(cuts) + 1)]
                for rc in region_chars:
                    placed = False
                    for k_c, cy_cut in enumerate(cuts):
                        if rc["cy"] < cy_cut:
                            layers[k_c].append(rc)
                            placed = True
                            break
                    if not placed:
                        layers[-1].append(rc)
                out_s = "".join(
                    "".join(c["c"] for c in sorted(lay, key=lambda c: c["x0"]))
                    for lay in layers
                )
                return _strip_balanced_outer_parens(out_s)

            pdf_fracs: list[tuple[str, str]] = []
            for bar in band_bars:
                bx0, bx1, by, bw = bar["x0"], bar["x1"], bar["y"], bar["w"]
                enclosing_above = [
                    ob["y"] for ob in band_bars
                    if ob is not bar and ob["y"] < by and ob["w"] >= bw - 0.5 and ob["x0"] <= bx0 + 2.0 and ob["x1"] >= bx1 - 2.0
                ]
                enclosing_below = [
                    ob["y"] for ob in band_bars
                    if ob is not bar and ob["y"] > by and ob["w"] >= bw - 0.5 and ob["x0"] <= bx0 + 2.0 and ob["x1"] >= bx1 - 2.0
                ]
                b_top = max(enclosing_above) if enclosing_above else y_top
                b_bot = min(enclosing_below) if enclosing_below else y_bot

                n_chars = [c for c in band_chars if (bx0 - 2.2) <= c["cx"] <= (bx1 + 2.2) and b_top < c["cy"] < by]
                d_chars = [c for c in band_chars if (bx0 - 2.2) <= c["cx"] <= (bx1 + 2.2) and by < c["cy"] < b_bot]
                inner_n_bars = [
                    ib for ib in band_bars
                    if ib is not bar and b_top < ib["y"] < by and ib["x0"] >= bx0 - 2.0 and ib["x1"] <= bx1 + 2.0
                ]
                inner_d_bars = [
                    ib for ib in band_bars
                    if ib is not bar and by < ib["y"] < b_bot and ib["x0"] >= bx0 - 2.0 and ib["x1"] <= bx1 + 2.0
                ]
                pdf_fracs.append((
                    _ordered_region_str(n_chars, inner_n_bars),
                    _ordered_region_str(d_chars, inner_d_bars),
                ))

            norm_exp_fracs = Counter((_strip_balanced_outer_parens(n), _strip_balanced_outer_parens(d)) for n, d in exp_fracs)
            norm_pdf_fracs = Counter(pdf_fracs)
            if norm_exp_fracs != norm_pdf_fracs:
                errors.append(
                    f"跨格式{label}分式分子/分母覆盖范围不一致: DOCX 为 {list(norm_exp_fracs.keys())}，PDF 实际排版为 {pdf_fracs}。"
                )

    # 2. 核对上标字号与基线覆盖范围（拦截 x^2+1 与 x^(2+1)、x^3+4 与 x^(3+4) 等指数范围变化）
    if exp_sups:
        sorted_chars = sorted(band_chars, key=lambda c: c["x0"])
        used_base_indices: set[int] = set()
        pdf_sups: list[tuple[str, str]] = []

        for base_nw, exp_sup_nw in exp_sups:
            base_end_idx: int | None = None
            # 在排序字形序列中定位底数词元
            for idx_c in range(len(sorted_chars)):
                if idx_c in used_base_indices:
                    continue
                acc = ""
                end_j = idx_c
                base_oy = sorted_chars[idx_c]["origin_y"]
                for j_c in range(idx_c, min(len(sorted_chars), idx_c + len(base_nw) + 2)):
                    if abs(sorted_chars[j_c]["origin_y"] - base_oy) > 4.5:
                        break
                    acc += sorted_chars[j_c]["c"]
                    if acc == base_nw:
                        end_j = j_c
                        break
                    if not base_nw.startswith(acc):
                        break
                if acc == base_nw:
                    base_end_idx = end_j
                    used_base_indices.add(idx_c)
                    break

            if base_end_idx is None:
                needs_review.append(f"跨格式{label}未能在 PDF 中定位上标底数 `{base_nw}`，请人工复核。")
                continue

            b_ch = sorted_chars[base_end_idx]
            b_sz = b_ch["size"]
            b_oy = b_ch["origin_y"]
            prev_x1 = b_ch["x1"]
            sup_chars: list[str] = []
            sup_ref_oy: float | None = None

            for k_c in range(base_end_idx + 1, len(sorted_chars)):
                cand = sorted_chars[k_c]
                if cand["x0"] < b_ch["x0"] - 0.5:
                    continue
                # 若为同时带下标的 sSubSup，跳过位于底数基线之下的下标字符
                if not sup_chars and cand["origin_y"] >= b_oy + 1.2 and cand["size"] <= b_sz * 0.90:
                    prev_x1 = max(prev_x1, cand["x1"])
                    continue
                if cand["x0"] - prev_x1 > 10.0:
                    break
                is_raised_small = (cand["size"] <= b_sz * 0.88) and (cand["origin_y"] <= b_oy - 1.5)
                if is_raised_small and (sup_ref_oy is None or abs(cand["origin_y"] - sup_ref_oy) <= 2.4):
                    if sup_ref_oy is None:
                        sup_ref_oy = cand["origin_y"]
                    sup_chars.append(cand["c"])
                    prev_x1 = cand["x1"]
                else:
                    if sup_chars:
                        break
                    # 紧邻字符既非下标也非上标，说明 PDF 中该底数并无上标
                    if cand["x0"] >= b_ch["x1"] - 0.5:
                        break

            pdf_sups.append((base_nw, _strip_balanced_outer_parens("".join(sup_chars))))

        norm_exp_sups = [(b, _strip_balanced_outer_parens(s)) for b, s in exp_sups]
        if pdf_sups and pdf_sups != norm_exp_sups:
            errors.append(
                f"跨格式{label}上标覆盖范围不一致: DOCX 为 {norm_exp_sups}，PDF 实际排版为 {pdf_sups}。"
            )


def _match_row_cells_by_x_order(
    ordered_cells: list[str],
    line_items: list[tuple[float, float, str]],
) -> list[float] | None:
    """在单条视觉水平行内按严格自左向右列序匹配全部单元格，返回每个单元格起始 x0 坐标列表。"""
    full_nw_parts: list[str] = []
    char_x0s: list[float] = []
    for x0, x1, tok_nw in line_items:
        if not tok_nw:
            continue
        m_len = len(tok_nw)
        for k, ch in enumerate(tok_nw):
            full_nw_parts.append(ch)
            frac = k / float(max(1, m_len))
            char_x0s.append(x0 + (x1 - x0) * frac)
    line_nw = "".join(full_nw_parts)
    if not line_nw:
        return None

    pos_cursor = 0
    matched_x0s: list[float] = []
    for c_tok in ordered_cells:
        idx = line_nw.find(c_tok, pos_cursor)
        if idx < 0:
            return None
        col_x = char_x0s[idx]
        if matched_x0s and col_x < matched_x0s[-1] - 1.0:
            return None
        matched_x0s.append(col_x)
        pos_cursor = idx + len(c_tok)
    return matched_x0s


def check_layer5_cross_format_consistency(docx_path: Path, pdf_path: Path) -> dict[str, Any]:
    """第五层：双向核对 Word (.docx) 与 PDF (.pdf) 在章节标题、全文词句、数值多重集、编号公式系数顺序、表格行列绑定、图片图注与参考文献上的一致性。"""
    import pymupdf

    errors: list[str] = []
    warnings: list[str] = []
    needs_review: list[str] = []

    if not docx_path.is_file():
        return {"status": STATUS_FAIL, "errors": [f"配对 DOCX 文件不存在: {docx_path}"]}
    if not pdf_path.is_file():
        return {"status": STATUS_FAIL, "errors": [f"配对 PDF 文件不存在: {pdf_path}"]}

    docx_info = analyze_docx(docx_path)
    docx_snap = snapshot_docx(docx_path)
    if docx_snap.get("invalid_package"):
        return {"status": STATUS_FAIL, "errors": [f"DOCX 包损坏，无法执行跨格式对比: {docx_path}"]}

    hf_ignore_nw: set[str] = set()
    for _slot_k, slot_paras in docx_snap["_hf_slot_prose"].items():
        for hp in slot_paras:
            nw_hp = _norm_nw(hp)
            if len(nw_hp) >= 2:
                hf_ignore_nw.add(nw_hp)

    first_doc_para_nw = ""
    for p_first in docx_snap["_non_field_paragraphs"]:
        if p_first.strip():
            first_doc_para_nw = _norm_nw(p_first.strip())
            break

    pdoc = pymupdf.open(pdf_path)
    try:
        if pdoc.needs_pass:
            return {"status": STATUS_NEEDS_REVIEW, "needs_review": ["配对 PDF 已加密，无法提取内容进行跨格式比对。"]}
        pdf_page_count = pdoc.page_count
        pdf_pages_txt = [pdoc.load_page(i).get_text("text") for i in range(pdoc.page_count)]
        pdf_img_count = sum(len(pdoc.load_page(i).get_images(full=False)) for i in range(pdoc.page_count))
        pdf_drw_count = sum(len(pdoc.load_page(i).get_drawings()) for i in range(pdoc.page_count))
        visual_lines = _extract_pdf_visual_lines(pdoc, hf_ignore_nw, title_header_nw=first_doc_para_nw or None)
        page_math_geom = _extract_pdf_page_math_geometry(pdoc)
    finally:
        pdoc.close()

    pdf_full_txt = "\n".join(pdf_pages_txt)
    pdf_nw = _norm_nw(pdf_full_txt)
    # 剔除页眉页脚与独立页码后的纯净正文序列（消除跨页页眉页脚打断自然段造成的假阳性，并用于双向比对）
    pdf_clean_body_txt = "\n".join(vl["text"] for vl in visual_lines)
    pdf_clean_nw = "".join(vl["nw"] for vl in visual_lines)
    pdf_reading_nw = pdf_clean_nw if pdf_clean_nw else pdf_nw

    # 1. 章节标题存在性与先后顺序一致性
    docx_headings = [h["text"].strip() for h in docx_info["headings_outline"] if h["text"].strip()]
    last_pos = -1
    missing_headings: list[str] = []
    inverted_headings: list[str] = []
    for h_txt in docx_headings:
        h_key = _norm_nw(h_txt)[:24]
        if len(h_key) < 2:
            continue
        pos = pdf_reading_nw.find(h_key)
        if pos < 0:
            stripped_num = _norm_nw(re.sub(r"^[\d.、一二三四五六七八九十第章节\s]+", "", h_txt))[:16]
            pos = pdf_reading_nw.find(stripped_num) if len(stripped_num) >= 2 else -1
        if pos < 0:
            missing_headings.append(h_txt)
        else:
            if pos < last_pos:
                inverted_headings.append(h_txt)
            last_pos = max(last_pos, pos)

    if missing_headings:
        errors.append(f"跨格式章节标题缺失（DOCX 中存在但 PDF 中未找到）: {missing_headings[:5]}")
    if inverted_headings:
        errors.append(f"跨格式章节顺序颠倒: {inverted_headings[:5]}")

    # 2. 正文段落（含 1~3 字短结论段，如“合格”/“达标”）与参考文献全文级核查
    docx_paras = [
        p.strip()
        for p in docx_snap["_non_field_paragraphs"]
        if p.strip() and "........" not in p and "……" not in p
    ]
    missing_paras: list[str] = []
    missing_refs: list[str] = []
    pdf_en_words = Counter(
        w.lower()
        for w in re.findall(r"[A-Za-z]{2,}", unicodedata.normalize("NFKC", pdf_clean_body_txt))
    )
    visual_line_nws = [vl["nw"] for vl in visual_lines]
    negation_prefixes = ("不", "未", "非", "无", "没")
    for p_txt in docx_paras:
        nw_p = _norm_nw(p_txt)
        if not nw_p:
            continue
        is_ref = bool(re.match(r"^\[\d+\]", p_txt))
        # 对短结论段（<=6 字符，如“合格”“达标”“通过”），必须独立匹配且不得被否定前缀反转（如“不合格”“未达标”）
        if len(nw_p) <= 6:
            if nw_p in visual_line_nws:
                continue
            neg_guard = r"(?<![不未非无没])" if not nw_p.startswith(negation_prefixes) else ""
            if re.search(neg_guard + re.escape(nw_p), pdf_reading_nw):
                continue
            missing_paras.append(p_txt)
            continue

        if nw_p in pdf_reading_nw or nw_p in pdf_nw:
            continue
        # 若因跨页浮动图表打断连续性，进一步核查该段所有英文单词及中文分句是否 100% 存在
        p_norm = unicodedata.normalize("NFKC", p_txt)
        p_words = [w.lower() for w in re.findall(r"[A-Za-z]{2,}", p_norm)]
        missing_w = [w for w in p_words if pdf_en_words[w] == 0]
        cjk_clauses = [_norm_nw(cl) for cl in re.split(r"[，。；：！？,.;:!?]", p_norm) if len(_norm_nw(cl)) >= 2]
        missing_cl = [cl for cl in cjk_clauses if cl not in pdf_reading_nw and cl not in pdf_nw]
        if missing_w or missing_cl or (not p_words and not cjk_clauses):
            if is_ref:
                missing_refs.append(p_txt[:70])
            else:
                missing_paras.append(p_txt[:70])

    if missing_refs:
        errors.append(f"跨格式参考文献条目丢失或不一致 ({len(missing_refs)} 条): {missing_refs[:3]}")
    if missing_paras:
        errors.append(f"跨格式正文内容缺失或关键结论表述被篡改 ({len(missing_paras)} 段): {missing_paras[:4]}")

    # 3. 双向散文词元与中文字符多重集核查（PDF <-> DOCX，同时拦截新增整句与“合格->不合格”“达标->未达标”等短结论篡改/删除）
    docx_stem_text = pdf_qa._extract_docx_stem_source(docx_path)
    docx_all_text_parts = [
        docx_stem_text,
        *docx_paras,
        *(hp for paras in docx_snap["_hf_slot_prose"].values() for hp in paras),
    ]
    docx_combined_norm = unicodedata.normalize("NFKC", "\n".join(docx_all_text_parts))
    docx_combined_nw = _norm_nw(docx_combined_norm)
    docx_alpha_stream = re.sub(r"[^a-z]+", "", docx_combined_norm.lower())
    docx_en_words = Counter(w.lower() for w in re.findall(r"[A-Za-z]{3,}", docx_combined_norm))
    pdf_body_en_words = Counter(
        w.lower()
        for w in re.findall(r"[A-Za-z]{3,}", unicodedata.normalize("NFKC", _normalize_math_runs_before_nfkc(pdf_clean_body_txt)))
    )
    extra_en_words = [
        w for w, _cnt in pdf_body_en_words.items()
        if docx_en_words[w] == 0 and w not in ("page",) and w not in docx_alpha_stream
    ]
    if extra_en_words:
        errors.append(f"跨格式文本不一致（PDF 中出现 DOCX 不存在的额外英文词句）: {extra_en_words[:8]}")

    # 中文字符级双向守恒校验（兼容多页表格跨页重复表头）
    tbl_hdr_cjk: set[str] = set()
    for tbl_rows in docx_snap["_table_cell_matrix"]:
        if len(tbl_rows) >= 2:
            for _col, _sp, c_val in tbl_rows[0]:
                tbl_hdr_cjk.update(re.findall(r"[\u4e00-\u9fff]", unicodedata.normalize("NFKC", c_val)))
    docx_body_cjk = Counter(re.findall(r"[\u4e00-\u9fff]", unicodedata.normalize("NFKC", docx_stem_text)))
    pdf_body_cjk = Counter(re.findall(r"[\u4e00-\u9fff]", unicodedata.normalize("NFKC", pdf_clean_body_txt)))
    hf_cjk_chars = set(re.findall(r"[\u4e00-\u9fff]", "".join(hf_ignore_nw))) | {"第", "页", "共"}

    lost_cjk = [
        f"{ch}(缺{cnt - pdf_body_cjk[ch]})"
        for ch, cnt in docx_body_cjk.items()
        if pdf_body_cjk[ch] < cnt and ch not in hf_cjk_chars
    ]
    if lost_cjk:
        errors.append(f"跨格式中文字符缺失 ({len(lost_cjk)} 种字): {lost_cjk[:8]}")

    added_cjk = [
        f"{ch}(多{cnt - docx_body_cjk[ch]})"
        for ch, cnt in pdf_body_cjk.items()
        if cnt > docx_body_cjk[ch]
        and ch not in hf_cjk_chars
        and not (pdf_page_count > 1 and ch in tbl_hdr_cjk and docx_body_cjk[ch] > 0)
    ]
    if added_cjk:
        errors.append(f"跨格式中文内容不一致（PDF 中出现 DOCX 未包含的额外汉字）: {added_cjk[:8]}")

    # 4. 双向数值多重集一致性（拦截缺失数值、篡改数值以及 PDF 新增数值如 998.23 kg！）
    has_toc_field = bool(
        docx_info.get("protected_elements", {}).get("body_fields", {}).get("TOC")
        or docx_info.get("protected_elements", {}).get("body_fields", {}).get("PAGEREF")
    )
    nums_docx = Counter(_extract_clean_numbers(docx_stem_text, extra_ignore_lines=hf_ignore_nw, keep_bare_digits=True))
    nums_pdf = Counter(_extract_clean_numbers(pdf_clean_body_txt, extra_ignore_lines=hf_ignore_nw, keep_bare_digits=True))
    missing_nums: list[str] = []
    for num_tok, cnt in nums_docx.items():
        if nums_pdf[num_tok] < cnt:
            missing_nums.append(f"{num_tok}(缺{cnt - nums_pdf[num_tok]})")
    if missing_nums:
        errors.append(f"跨格式数值不一致（DOCX 中的数值在 PDF 中缺失或被篡改）: {missing_nums[:10]}")

    extra_nums: list[str] = []
    for num_tok, cnt in nums_pdf.items():
        if nums_docx[num_tok] < cnt:
            # 若文档含 TOC 目录域，仅豁免可能是目录页码的小整数；带小数点的实验读数绝不豁免
            if has_toc_field and "." not in num_tok and num_tok.isdigit() and 1 <= int(num_tok) <= 500:
                continue
            extra_nums.append(f"{num_tok}(多{cnt - nums_docx[num_tok]})")
    if extra_nums:
        errors.append(f"跨格式数值不一致（PDF 中出现 DOCX 未包含的额外数值）: {extra_nums[:10]}")

    # 5. 按编号、字符基线与分式横线几何覆盖核对公式结构与数值序列（拦截 3/2 vs 2/3、x^2+1 vs x^(2+1)、1/2 x vs 1/(2x)！）
    heading_nw_set = {_norm_nw(h) for h in docx_headings if _norm_nw(h)}
    omml_eqs = _extract_docx_omml_equation_records(docx_path)
    for eq_rec in omml_eqs:
        _verify_equation_geometry_in_pdf(eq_rec, visual_lines, page_math_geom, errors, needs_review)
        eq_nums = list(eq_rec["numbers"])
        eq_no = eq_rec["number"]
        if len(eq_nums) >= 2:
            if eq_no:
                hit_indices = [idx for idx, vl in enumerate(visual_lines) if _norm_nw(eq_no) in vl["nw"]]
                if hit_indices:
                    hi = hit_indices[0]
                    win_lo = max(0, hi - 4)
                    win_hi = min(len(visual_lines), hi + 3)
                    win_lines = [
                        visual_lines[k]["text"].replace(eq_no, " ")
                        for k in range(win_lo, win_hi)
                        if visual_lines[k]["nw"] not in heading_nw_set
                    ]
                    win_txt = _normalize_math_runs_before_nfkc("\n".join(win_lines))
                    win_nums = NUMBER_RE.findall(unicodedata.normalize("NFKC", win_txt).translate(_MINUS_NORM_TABLE))
                    it = iter(win_nums)
                    if not all(n_tok in it for n_tok in eq_nums):
                        errors.append(
                            f"跨格式公式 {eq_no} 系数或分子分母顺序不一致: DOCX 公式数值序列为 {eq_nums}，PDF 对应公式区段为 {win_nums}。"
                        )
                else:
                    needs_review.append(f"未能在 PDF 中唯一定位公式编号 {eq_no} 以核对分子分母顺序，请人工复核。")

    # 6. 公式符号与数学结构跨格式核查
    math_syms_docx = pdf_qa._extract_math_symbol_counts(docx_stem_text)
    math_syms_pdf = pdf_qa._extract_math_symbol_counts(pdf_full_txt)
    lost_syms: list[str] = []
    for sym, cnt in math_syms_docx.items():
        if len(sym) == 1 and math_syms_pdf.get(sym, 0) < cnt:
            lost_syms.append(f"{sym}({cnt}->{math_syms_pdf.get(sym, 0)})")
    if lost_syms:
        errors.append(f"跨格式数学/希腊符号丢失: {lost_syms[:8]}")

    # 7. 表格按表、按行、按列 x0 坐标严格绑定核查（不受 18pt/20pt/34pt 行距影响，拦截同行两列互换或跨行互换！）
    missing_cells: list[str] = []
    swapped_rows: list[str] = []
    line_cursor = 0
    for t_idx, tbl_rows in enumerate(docx_snap["_table_cell_matrix"], start=1):
        if len(tbl_rows) == 1 and len(tbl_rows[0]) == 2 and not _norm_nw(tbl_rows[0][0][2]):
            continue
        row_ordered_cells_list: list[list[str]] = []
        for row in tbl_rows:
            oc: list[str] = []
            for _col, _span, cell_val in row:
                cv_nw = _norm_nw(cell_val)
                if cv_nw and (not oc or oc[-1] != cv_nw):
                    oc.append(cv_nw)
            row_ordered_cells_list.append(oc)

        for r_idx, (row, ordered_cells) in enumerate(zip(tbl_rows, row_ordered_cells_list), start=1):
            for _col, _span, cell_val in row:
                cv_nw = _norm_nw(cell_val)
                if len(cv_nw) >= 2 and cv_nw not in pdf_nw:
                    missing_cells.append(f"T{t_idx}R{r_idx}:{cell_val[:24]}")

            if len(ordered_cells) >= 2 and not missing_cells:
                next_row_cells = row_ordered_cells_list[r_idx] if r_idx < len(row_ordered_cells_list) else []
                matched_line_idx: int | None = None
                lines_consumed = 1

                for v_i in range(line_cursor, len(visual_lines)):
                    vl_cur = visual_lines[v_i]
                    x_single = _match_row_cells_by_x_order(ordered_cells, vl_cur["items"])
                    if x_single is not None:
                        matched_line_idx = v_i
                        lines_consumed = 1
                        break

                    # 若当前单行已经包含本行全部单元格文本，说明并未发生跨行折行，而是同行内部列序被对调（如 18pt/20pt 行距下的两列互换），严禁与下一行合并放行！
                    if all(c_tok in vl_cur["nw"] for c_tok in ordered_cells):
                        continue

                    # 仅当某单元格长文本确实在同行内折为上下两行，且下一视觉行并非下一数据行、同时各列 x0 坐标仍严格递增时允许折行匹配
                    if v_i + 1 < len(visual_lines) and visual_lines[v_i + 1]["page"] == vl_cur["page"]:
                        vl_nxt = visual_lines[v_i + 1]
                        if abs(vl_nxt["yc"] - vl_cur["yc"]) <= 18.0:
                            if next_row_cells and (
                                _match_row_cells_by_x_order(next_row_cells, vl_nxt["items"]) is not None
                                or all(nc in vl_nxt["nw"] for nc in next_row_cells)
                            ):
                                continue
                            combined_by_x = sorted(vl_cur["items"] + vl_nxt["items"], key=lambda it: it[0])
                            if _match_row_cells_by_x_order(ordered_cells, combined_by_x) is not None:
                                matched_line_idx = v_i
                                lines_consumed = 2
                                break

                if matched_line_idx is not None:
                    line_cursor = matched_line_idx + lines_consumed
                else:
                    row_preview = [c[:18] for _col, _sp, c in row if c.strip()][:5]
                    swapped_rows.append(f"T{t_idx}R{r_idx}({row_preview})")

    if missing_cells:
        errors.append(f"跨格式表格数据不一致或丢失 ({len(missing_cells)} 个单元格): {missing_cells[:6]}")
    if swapped_rows:
        errors.append(f"跨格式表格行内数据错位、交换或行序颠倒 ({len(swapped_rows)} 行): {swapped_rows[:5]}")

    # 8. 图片及图注数量一致性
    docx_imgs = docx_snap["invariants"]["valid_image_refs"]
    if docx_imgs > 0 and pdf_img_count < docx_imgs and pdf_drw_count == 0:
        errors.append(f"跨格式图片丢失：DOCX 含 {docx_imgs} 张图片，但 PDF 仅检出 {pdf_img_count} 张。")

    # 9. 页眉文本一致性
    for slot_key, slot_paras in docx_snap["_hf_slot_prose"].items():
        for hp in slot_paras:
            hp_clean = _norm_nw(re.sub(r"第\s*页|共\s*页|/\s*", "", hp))
            if len(hp_clean) >= 3 and hp_clean not in pdf_nw:
                warnings.append(f"DOCX 页眉/页脚文本 {hp!r} ({slot_key}) 未在 PDF 文本层检出。")

    if errors:
        st = STATUS_FAIL
    elif needs_review:
        st = STATUS_NEEDS_REVIEW
    elif warnings:
        st = STATUS_WARN
    else:
        st = STATUS_PASS

    return {
        "status": st,
        "docx_file": str(docx_path),
        "pdf_file": str(pdf_path),
        "checked_dimensions": {
            "headings_checked": len(docx_headings),
            "paragraphs_checked": len(docx_paras),
            "distinct_numbers_checked": len(nums_docx),
            "equations_checked": len(omml_eqs),
            "tables_checked": len(docx_snap["_table_cell_matrix"]),
            "docx_images": docx_imgs,
            "pdf_images": pdf_img_count,
        },
        "errors": errors,
        "needs_review": needs_review,
        "warnings": warnings,
    }


# ---------------------------------------------------------------------------
# 统一五层质检总调度入口
# ---------------------------------------------------------------------------

def parse_layers_spec(raw_layers: str | None) -> tuple[list[int], bool]:
    """严格校验 `--layers` 参数：仅允许 1~5 的整数层号，拒绝如 `--layers 6` 等非法层号。"""
    if raw_layers is None:
        return [1, 2, 3, 4, 5], False
    parts = [p.strip() for p in str(raw_layers).split(",") if p.strip()]
    if not parts:
        raise ValueError(f"`--layers` 不能为空: {raw_layers!r}")
    parsed: list[int] = []
    for tok in parts:
        if not tok.isdigit():
            raise ValueError(f"`--layers` 包含非数字层号 {tok!r}（合法范围: 1,2,3,4,5）。")
        val = int(tok)
        if val not in (1, 2, 3, 4, 5):
            raise ValueError(f"`--layers` 包含非法层号 {val}（合法范围: 1,2,3,4,5）。")
        parsed.append(val)
    return sorted(set(parsed)), True


def run_five_layer_qa(
    target_path: Path,
    *,
    original_path: Path | None = None,
    expected_original_sha256: str | None = None,
    paired_pdf_path: Path | None = None,
    paired_docx_path: Path | None = None,
    layers: list[int] | None = None,
    require_layer5_pair: bool = False,
    pdf_verify_mode: str = "auto",
    allow_text_changes: bool = False,
    allow_paragraph_splits: bool = False,
    allow_number_changes: bool = False,
) -> dict[str, Any]:
    """按请求层级执行五层质量检查，并严格按最高严重度聚合总状态。"""
    target = Path(target_path).resolve()
    orig = Path(original_path).resolve() if original_path else None
    if orig is not None and not orig.is_file():
        raise FileNotFoundError(f"指定的原始对比文件 (--original) 不存在: {orig}")
    if paired_pdf_path is not None and not Path(paired_pdf_path).resolve().is_file():
        raise FileNotFoundError(f"指定的配对 PDF 文件 (--paired-pdf) 不存在: {paired_pdf_path}")
    if paired_docx_path is not None and not Path(paired_docx_path).resolve().is_file():
        raise FileNotFoundError(f"指定的配对 Word 文件 (--paired-docx) 不存在: {paired_docx_path}")

    if layers is None:
        active_layers = [1, 2, 3, 4, 5]
    else:
        invalid = [x for x in layers if x not in (1, 2, 3, 4, 5)]
        if invalid or not layers:
            raise ValueError(f"非法的检查层列表: {layers}（仅支持 1..5）")
        active_layers = sorted(set(layers))

    layer_results: dict[str, Any] = {}
    statuses_for_agg: list[str] = []

    if 1 in active_layers:
        r1 = check_layer1_file_integrity(target, original=orig, expected_original_sha256=expected_original_sha256)
        layer_results["layer1_file_integrity"] = r1
        statuses_for_agg.append(r1["status"])
        # 若第一层文件不存在、为空或已损坏（无法作为合法容器打开），立即短路返回 FAIL，避免后续层抛出底层异常
        if r1["status"] == STATUS_FAIL:
            fatal_markers = ("不存在", "为空", "损坏", "非合法 UTF-8", "不支持的文件类型")
            if any(any(m in err for m in fatal_markers) for err in r1.get("errors", [])):
                return {
                    "status": STATUS_FAIL,
                    "target": str(target),
                    "layers_executed": [1],
                    "layers": layer_results,
                }

    if 2 in active_layers:
        try:
            r2 = check_layer2_content_integrity(
                target,
                original=orig,
                pdf_verify_mode=pdf_verify_mode,
                allow_text_changes=allow_text_changes,
                allow_paragraph_splits=allow_paragraph_splits,
                allow_number_changes=allow_number_changes,
            )
        except Exception as exc:
            r2 = {"status": STATUS_FAIL, "errors": [f"第二层内容读取失败（文件可能已损坏）: {exc}"], "warnings": [], "needs_review": []}
        layer_results["layer2_content_integrity"] = r2
        statuses_for_agg.append(r2["status"])

    if 3 in active_layers:
        try:
            r3 = check_layer3_visual_layout(target)
        except Exception as exc:
            r3 = {"status": STATUS_FAIL, "errors": [f"第三层版式分析失败（文件可能已损坏）: {exc}"], "warnings": []}
        layer_results["layer3_visual_layout"] = r3
        statuses_for_agg.append(r3["status"])

    if 4 in active_layers:
        try:
            r4 = check_layer4_stem_academic(target)
        except Exception as exc:
            r4 = {"status": STATUS_FAIL, "errors": [f"第四层学术公式扫描失败: {exc}"]}
        layer_results["layer4_stem_academic"] = r4
        statuses_for_agg.append(r4["status"])

    if 5 in active_layers:
        d_pair: Path | None = None
        p_pair: Path | None = None
        if target.suffix.lower() == ".docx" and paired_pdf_path is not None:
            d_pair, p_pair = target, Path(paired_pdf_path).resolve()
        elif target.suffix.lower() == ".pdf" and paired_docx_path is not None:
            d_pair, p_pair = Path(paired_docx_path).resolve(), target

        if d_pair is not None and p_pair is not None:
            try:
                r5 = check_layer5_cross_format_consistency(d_pair, p_pair)
            except Exception as exc:
                r5 = {"status": STATUS_FAIL, "errors": [f"第五层跨格式核对失败: {exc}"]}
            layer_results["layer5_cross_format_consistency"] = r5
            statuses_for_agg.append(r5["status"])
        elif require_layer5_pair or active_layers == [5]:
            r5_missing = {
                "status": STATUS_FAIL,
                "errors": [
                    "显式请求了第五层跨格式一致性检查，但未提供配对文件（目标为 .docx 时需传 --paired-pdf，目标为 .pdf 时需传 --paired-docx）。"
                ],
            }
            layer_results["layer5_cross_format_consistency"] = r5_missing
            statuses_for_agg.append(STATUS_FAIL)
        else:
            layer_results["layer5_cross_format_consistency"] = {
                "status": "not_applicable",
                "note": "未提供配对的 Word (.docx) 与 PDF (.pdf) 双文件，第五层跨格式一致性检查自动跳过。",
            }

    if not statuses_for_agg:
        return {
            "status": STATUS_FAIL,
            "target": str(target),
            "layers_executed": active_layers,
            "reason": "没有任何检查层实际执行，拒绝返回空通过。",
            "layers": layer_results,
        }

    overall = aggregate_statuses(statuses_for_agg)
    return {
        "status": overall,
        "target": str(target),
        "layers_executed": active_layers,
        "layers": layer_results,
    }


# ---------------------------------------------------------------------------
# 第七节：最多三轮、幂等、早停的自动修复闭环引擎（Auto-Repair Loop）
# ---------------------------------------------------------------------------

def _count_deterministic_qa_issues(qa_rep: dict[str, Any]) -> int:
    """统计五层质检报告中的确定性错误与版式警告总数，用于评估每轮修复是否取得实质改善。"""
    total = 0
    for lkey, lval in qa_rep.get("layers", {}).items():
        if not isinstance(lval, dict) or lval.get("status") == "not_applicable":
            continue
        total += len(lval.get("errors", []))
        if lkey == "layer3_visual_layout":
            total += len(lval.get("text_overlaps", []))
            total += len([b for b in lval.get("margin_bleeds", []) if b.get("severity") == "error"])
            total += len(lval.get("orphan_headings", []))
            total += len(lval.get("table_issues", []))
            total += len(lval.get("merged_heading_body", []))
            total += len(lval.get("warnings", []))
        elif lkey == "layer4_stem_academic":
            det = lval.get("deterministic_checks", {})
            total += int(det.get("undefined_symbols_count", 0))
            total += int(det.get("syntax_issues_count", 0))
            total += int(det.get("unit_issues_count", 0))
    return total


def run_auto_repair_loop(
    input_path: Path,
    *,
    output_path: str | Path | None = None,
    pdf_output_path: str | Path | None = None,
    render_dir: Path | None = None,
    max_rounds: int = 3,
    overwrite: bool = False,
) -> dict[str, Any]:
    """执行“检测 -> 分析 -> 确定性幂等修复 -> 重新生成 -> 再检测”闭环（默认最多 3 轮）。

    铁律约束：
    - 严禁修改输入源文件；
    - 严禁为通过检查而删除正常正文、篡改公式数学含义、修改实验数据或凭空捏造物理量释义；
    - 连续两轮无改善或无可用确定性修复策略时立即停止；
    - 最终任一必要检查未通过时，总状态如实返回 `FAIL` 或 `NEEDS_REVIEW`。
    """
    src = Path(input_path).resolve()
    if not src.is_file():
        raise FileNotFoundError(f"输入文件不存在: {src}")
    max_rounds = max(1, min(10, int(max_rounds)))
    src_sha = sha256_file(src)
    ext = src.suffix.lower()

    rounds_history: list[dict[str, Any]] = []
    logs: list[dict[str, Any]] = []

    if ext == ".docx":
        # 先检测原稿
        initial_qa = run_five_layer_qa(src, layers=[1, 2, 3, 4])
        prev_issues = _count_deterministic_qa_issues(initial_qa)
        logs.append(make_log_entry("INFO", "init_qa", f"初始 DOCX 质检状态={initial_qa['status']}, 问题数={prev_issues}"))

        with staged_output_file([src], output_path, suffix="repaired", ext=".docx", overwrite=overwrite, validate_kind="docx") as ctx:
            cur_work = ctx["tmp_path"]
            cur_work.write_bytes(src.read_bytes())
            no_improve_streak = 0

            for r_no in range(1, max_rounds + 1):
                qa_before = run_five_layer_qa(
                    cur_work,
                    original_path=src,
                    expected_original_sha256=src_sha,
                    layers=[1, 2, 3, 4],
                    allow_paragraph_splits=True,
                )
                cnt_before = _count_deterministic_qa_issues(qa_before)
                if qa_before["status"] == STATUS_PASS and cnt_before == 0:
                    rounds_history.append({
                        "round": r_no,
                        "fixes_applied": [],
                        "issue_count_before": cnt_before,
                        "issue_count_after": cnt_before,
                        "status": STATUS_PASS,
                        "note": "所有检查层均已通过，无需继续修复。",
                    })
                    break

                # 在工作副本上应用确定性、幂等排版与结构修复（拆分粘连标题、添加 keepNext、缩放超宽图、规范三线表与双字体）
                step_tmp = cur_work.parent / f"{cur_work.name}.r{r_no}.docx"
                try:
                    fmt_rep = format_docx_document(
                        cur_work,
                        step_tmp,
                        repair_pdf_artifacts=True,
                        overwrite=True,
                    )
                    cur_work.write_bytes(step_tmp.read_bytes())
                finally:
                    if step_tmp.exists():
                        step_tmp.unlink()

                fixes_this_round = list(fmt_rep.get("actions_log", []))
                qa_after = run_five_layer_qa(
                    cur_work,
                    original_path=src,
                    expected_original_sha256=src_sha,
                    layers=[1, 2, 3, 4],
                    allow_paragraph_splits=True,
                )
                cnt_after = _count_deterministic_qa_issues(qa_after)

                rounds_history.append({
                    "round": r_no,
                    "fixes_applied": fixes_this_round,
                    "issue_count_before": cnt_before,
                    "issue_count_after": cnt_after,
                    "status": qa_after["status"],
                })

                if cnt_after >= cnt_before:
                    no_improve_streak += 1
                else:
                    no_improve_streak = 0

                if qa_after["status"] == STATUS_PASS or not fixes_this_round or no_improve_streak >= 1:
                    # 幂等修复：若本轮未产生任何新修改或问题数未下降，立即早停避免无效重复循环
                    break

        final_out = ctx["final_path"]
        final_qa = run_five_layer_qa(
            final_out,
            original_path=src,
            expected_original_sha256=src_sha,
            layers=[1, 2, 3, 4],
            allow_paragraph_splits=True,
        )
        return {
            "status": final_qa["status"],
            "action": "auto-repair",
            "input": str(src),
            "output": str(final_out),
            "source_sha256_intact": (sha256_file(src) == src_sha),
            "max_rounds": max_rounds,
            "rounds_executed": len(rounds_history),
            "rounds_history": rounds_history,
            "final_qa": final_qa,
            "logs": logs,
        }

    if ext == ".typ":
        import typst

        font_paths = [p for p in (r"C:\Windows\Fonts", "/System/Library/Fonts", "/usr/share/fonts") if Path(p).is_dir()]
        cur_code = src.read_text(encoding="utf-8")

        try:
            with staged_output_file([src], output_path, suffix="autofixed", ext=".typ", overwrite=overwrite, validate_kind="text") as typ_ctx:
                typ_ctx["tmp_path"].write_text(cur_code, encoding="utf-8")
                with staged_output_file(
                    [src, typ_ctx["final_path"]],
                    pdf_output_path,
                    default_dir=typ_ctx["final_path"].parent,
                    default_stem=typ_ctx["final_path"].stem,
                    suffix="compiled",
                    ext=".pdf",
                    overwrite=overwrite,
                    validate_kind="pdf",
                ) as pdf_ctx:
                    no_improve_streak = 0
                    prev_cnt: int | None = None

                    for r_no in range(1, max_rounds + 1):
                        fixes_round: list[str] = []
                        if r_no == 1:
                            new_code, p1_fixes = pdf_qa._repair_typst_source_pass1(cur_code)
                            if new_code != cur_code:
                                cur_code = new_code
                                fixes_round.extend(p1_fixes)

                        cur_code = pdf_qa._compile_typst_with_unknown_subscript_recovery(
                            typ_ctx["tmp_path"], pdf_ctx["tmp_path"], cur_code, font_paths, fixes_round
                        )
                        typ_ctx["tmp_path"].write_text(cur_code, encoding="utf-8")

                        lay_rep = pdf_qa.analyze_pdf_layout(pdf_ctx["tmp_path"])
                        stm_rep = pdf_qa.analyze_stem_content(typ_ctx["tmp_path"])
                        hard_bleeds = [b for b in lay_rep["margin_bleeds"] if b["severity"] == "error"]

                        if hard_bleeds and "math.equation.where(block: true)" not in cur_code and r_no < max_rounds:
                            cur_code = "#show math.equation.where(block: true): set text(size: 0.88em)\n" + cur_code
                            typ_ctx["tmp_path"].write_text(cur_code, encoding="utf-8")
                            typst.compile(str(typ_ctx["tmp_path"]), output=str(pdf_ctx["tmp_path"]), font_paths=font_paths or None)
                            fixes_round.append("检测到行间宽公式超出页面右边界，自动注入 `0.88em` 自适应字号规则并重编译。")
                            lay_rep = pdf_qa.analyze_pdf_layout(pdf_ctx["tmp_path"])
                            stm_rep = pdf_qa.analyze_stem_content(typ_ctx["tmp_path"])

                        cur_cnt = (
                            len(lay_rep["text_overlaps"])
                            + len([b for b in lay_rep["margin_bleeds"] if b["severity"] == "error"])
                            + len(lay_rep["orphan_headings"])
                            + len(lay_rep["table_issues"])
                            + len(stm_rep["undefined_symbols"])
                            + len(stm_rep["syntax_issues"])
                        )
                        round_status = aggregate_statuses([lay_rep["status"], stm_rep["status"]])
                        rounds_history.append({
                            "round": r_no,
                            "fixes_applied": fixes_round,
                            "remaining_deterministic_issues": cur_cnt,
                            "layout_status": lay_rep["status"],
                            "stem_status": stm_rep["status"],
                            "status": round_status,
                        })

                        if prev_cnt is not None and cur_cnt >= prev_cnt:
                            no_improve_streak += 1
                        else:
                            no_improve_streak = 0
                        prev_cnt = cur_cnt

                        if round_status == STATUS_PASS or not fixes_round or no_improve_streak >= 1:
                            break
        except OutputGuardError:
            raise
        except Exception as compile_exc:
            return {
                "status": STATUS_FAIL,
                "action": "auto-repair",
                "input": str(src),
                "output_typ": None,
                "output_pdf": None,
                "reason": f"Typst 源码存在无法自动修复的语法或编译错误: {compile_exc}",
                "source_sha256_intact": (sha256_file(src) == src_sha),
                "max_rounds": max_rounds,
                "rounds_executed": len(rounds_history),
                "rounds_history": rounds_history,
            }

        final_typ = typ_ctx["final_path"]
        final_pdf = pdf_ctx["final_path"]
        previews = (
            pdf_qa._render_preview_pngs(final_pdf, Path(render_dir).resolve(), overwrite=overwrite)
            if render_dir
            else []
        )
        qa_typ = run_five_layer_qa(final_typ, layers=[1, 4])
        qa_pdf = run_five_layer_qa(final_pdf, layers=[1, 2, 3])
        final_status = aggregate_statuses([qa_typ["status"], qa_pdf["status"]])

        return {
            "status": final_status,
            "action": "auto-repair",
            "input": str(src),
            "output_typ": str(final_typ),
            "output_pdf": str(final_pdf),
            "source_sha256_intact": (sha256_file(src) == src_sha),
            "max_rounds": max_rounds,
            "rounds_executed": len(rounds_history),
            "rounds_history": rounds_history,
            "rendered_previews": previews,
            "final_qa": {
                "typst_source_qa": qa_typ,
                "compiled_pdf_qa": qa_pdf,
            },
        }

    if ext == ".pdf":
        af_ns = argparse.Namespace(
            input=str(src),
            output=str(output_path) if output_path else None,
            pdf_output=None,
            render_dir=str(render_dir) if render_dir else None,
            max_passes=max_rounds,
            overwrite=overwrite,
        )
        buf = io.StringIO()
        with redirect_stdout(buf):
            pdf_qa.cmd_auto_fix(af_ns)
        af_rep = json.loads(buf.getvalue())
        out_pdf = Path(af_rep["output_pdf"])
        final_qa = run_five_layer_qa(out_pdf, original_path=src, expected_original_sha256=src_sha, layers=[1, 2, 3, 4])
        return {
            "status": final_qa["status"],
            "action": "auto-repair",
            "input": str(src),
            "output_pdf": str(out_pdf),
            "source_sha256_intact": (sha256_file(src) == src_sha),
            "rounds_executed": 1,
            "fixes_applied": af_rep.get("fixes_applied", []),
            "rendered_previews": af_rep.get("rendered_previews", []),
            "final_qa": final_qa,
        }

    raise ValueError(f"auto-repair 仅支持 .docx、.typ 或 .pdf 文件，当前输入扩展名为: {ext}")


def main() -> int:
    ensure_utf8_stdio()
    ap = argparse.ArgumentParser(description="academic-document-master 五层质量检查与自动修复闭环 CLI")
    sub = ap.add_subparsers(dest="subcmd", required=True)

    sp_qa = sub.add_parser("check", help="对文档执行统一的五层质量检查")
    sp_qa.add_argument("target", type=Path, help="待检查的目标文件 (.docx / .pdf / .typ)")
    sp_qa.add_argument("--original", type=Path, default=None, help="可选修改前原始文件（用于第二层前后对比）")
    sp_qa.add_argument("--paired-pdf", type=Path, default=None, help="当目标为 .docx 时，提供配对的 .pdf 执行第五层跨格式一致性检查")
    sp_qa.add_argument("--paired-docx", type=Path, default=None, help="当目标为 .pdf 时，提供配对的 .docx 执行第五层跨格式一致性检查")
    sp_qa.add_argument("--layers", default=None, help="逗号分隔的检查层编号，默认 1,2,3,4,5")
    sp_qa.add_argument("--pdf-verify-mode", default="auto")
    sp_qa.add_argument("--allow-text-changes", action="store_true")
    sp_qa.add_argument("--allow-paragraph-splits", action="store_true")
    sp_qa.add_argument("--allow-number-changes", action="store_true")
    sp_qa.add_argument("--strict", action="store_true", help="将 WARN 也视为非零退出码")
    sp_qa.add_argument("--allow-review", action="store_true", help="当状态为 NEEDS_REVIEW 时返回退出码 0")

    sp_ar = sub.add_parser("auto-repair", help="执行最多 N 轮幂等自动修复闭环并复检")
    sp_ar.add_argument("input", type=Path, help="待修复的 .docx / .typ / .pdf 文件")
    sp_ar.add_argument("--output", default=None)
    sp_ar.add_argument("--pdf-output", default=None, help="输入为 .typ 时的 PDF 输出路径")
    sp_ar.add_argument("--render-dir", type=Path, default=None)
    sp_ar.add_argument("--max-rounds", type=int, default=3, help="最大自动修复轮数（默认 3）")
    sp_ar.add_argument("--overwrite", action="store_true")
    sp_ar.add_argument("--allow-review", action="store_true")

    args = ap.parse_args()
    try:
        if args.subcmd == "check":
            layer_nums, was_explicit = parse_layers_spec(args.layers)
            res = run_five_layer_qa(
                args.target,
                original_path=args.original,
                paired_pdf_path=args.paired_pdf,
                paired_docx_path=args.paired_docx,
                layers=layer_nums,
                require_layer5_pair=(was_explicit and 5 in layer_nums),
                pdf_verify_mode=args.pdf_verify_mode,
                allow_text_changes=args.allow_text_changes,
                allow_paragraph_splits=args.allow_paragraph_splits,
                allow_number_changes=args.allow_number_changes,
            )
            emit_json(res)
            return status_to_exit_code(res["status"], strict_warn=args.strict, allow_review=args.allow_review)

        res = run_auto_repair_loop(
            args.input,
            output_path=args.output,
            pdf_output_path=args.pdf_output,
            render_dir=args.render_dir,
            max_rounds=args.max_rounds,
            overwrite=args.overwrite,
        )
        emit_json(res)
        return status_to_exit_code(res["status"], allow_review=args.allow_review)
    except (OutputGuardError, FileNotFoundError, ValueError) as exc:
        emit_json({"status": STATUS_FAIL, "error_type": type(exc).__name__, "reason": str(exc)}, to_stderr=True)
        return EXIT_USAGE_OR_GUARD
    except Exception as exc:
        emit_json({"status": STATUS_FAIL, "error_type": type(exc).__name__, "reason": str(exc)}, to_stderr=True)
        return EXIT_CHECK_FAILED


if __name__ == "__main__":
    raise SystemExit(main())
