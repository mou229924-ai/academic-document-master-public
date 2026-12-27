#!/usr/bin/env python3
"""Word <-> PDF 双向跨格式转换与现有 PDF 重新排版工作流引擎。

完整实现三大跨格式闭环流水线：
1. `pdf-to-word`:
   识别 PDF 类型 -> 判断是否需要 OCR（扫描页自动渲染预览并分级引导/处理）-> 转换为可编辑 DOCX
   -> 检查 Word 文档结构 -> 自动拆分标题与正文合并异常 -> 执行学术规范排版 -> 跨格式内容完整性校验。
2. `word-to-pdf`:
   检查 Word 文档结构 -> 在工作副本刷新目录及交叉引用 -> 调用本机 Word 原生引擎导出 PDF
   -> 执行 PDF 版式与跨格式内容一致性检查 -> 渲染关键页面 PNG 供视觉复核。
3. `pdf-reformat`:
   源 PDF 结构分析 -> 转换为可编辑 DOCX 并执行学术排版 -> 调用 Word 原生引擎（启用 -SourcePdfPath 防覆盖保护）导出新 PDF
   -> 与原始 PDF 执行 `reformat` 取证对比（正文、章节顺序、数字集合、数学符号、尾段完整性）及版式检查。
"""

from __future__ import annotations

import argparse
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import warnings
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
COMMON_DIR = SCRIPT_DIR.parent / "common"
WORD_DIR = SCRIPT_DIR.parent / "word"
PDF_DIR = SCRIPT_DIR.parent / "pdf"
for _d in (SCRIPT_DIR, COMMON_DIR, WORD_DIR, PDF_DIR):
    if str(_d) not in sys.path:
        sys.path.insert(0, str(_d))

from dependency_check import check_environment
from file_guard import (
    OutputGuardError,
    allocate_output_path,
    check_dir_not_same_as_inputs,
    check_not_same_as_inputs,
    sha256_file,
    staged_output_file,
    validate_staged_artifact,
)
from format_docx import format_docx_document
from inspect_docx import analyze_docx
from status_and_log import (
    EXIT_USAGE_OR_GUARD,
    STATUS_FAIL,
    STATUS_NEEDS_REVIEW,
    STATUS_PASS,
    STATUS_WARN,
    aggregate_statuses,
    emit_json,
    ensure_utf8_stdio,
    normalize_status,
    status_to_exit_code,
)
from verify_docx import compare as compare_docx_snapshots, snapshot_docx


def _inspect_pdf_profile(pdf_path: Path) -> dict[str, Any]:
    """使用 PyMuPDF 一次性识别 PDF 类型、逐页扫描属性及需 OCR 页码列表。"""
    import pymupdf

    doc = pymupdf.open(pdf_path)
    try:
        if doc.needs_pass:
            return {"encrypted": True, "needs_password": True, "pages": 0, "pdf_type": "encrypted"}
        born_pages: list[int] = []
        ocr_pages: list[int] = []
        vec_pages: list[int] = []
        blank_pages: list[int] = []
        total_chars = 0
        for idx in range(doc.page_count):
            pg = doc.load_page(idx)
            pno = idx + 1
            txt = pg.get_text("text").strip()
            imgs = pg.get_images(full=False)
            drws = pg.get_drawings()
            wids = list(pg.widgets() or [])
            total_chars += len(txt)
            if len(txt) >= 30 or (len(txt) > 0 and len(imgs) == 0):
                born_pages.append(pno)
            elif len(imgs) > 0:
                ocr_pages.append(pno)
            elif len(drws) > 0 or len(wids) > 0:
                vec_pages.append(pno)
            else:
                blank_pages.append(pno)

        n = doc.page_count
        if n == 0 or len(blank_pages) == n:
            ptype = "blank"
        elif len(ocr_pages) == n:
            ptype = "scanned-image-only"
        elif ocr_pages and born_pages:
            ptype = "hybrid-text-and-scan"
        elif ocr_pages:
            ptype = "scanned-with-blank-or-vector"
        elif not born_pages and vec_pages:
            ptype = "vector-only"
        else:
            ptype = "born-digital"

        return {
            "encrypted": doc.is_encrypted,
            "needs_password": False,
            "pages": n,
            "pdf_type": ptype,
            "born_digital_pages": born_pages,
            "ocr_needed_pages": ocr_pages,
            "vector_only_pages": vec_pages,
            "blank_pages": blank_pages,
            "total_chars": total_chars,
        }
    finally:
        doc.close()


def _render_pdf_pages_to_dir(
    pdf_path: Path,
    out_dir: Path,
    page_numbers_1based: list[int],
    dpi: int = 160,
    *,
    guard_inputs: list[Path] | None = None,
    overwrite: bool = False,
) -> list[str]:
    """将指定 1-based 页码列表原子渲染为 PNG 图像（自动递增防覆盖重名预览文件，支持已存在的输出目录）。"""
    import pymupdf

    protected = [pdf_path, *(guard_inputs or [])]
    safe_dir = check_dir_not_same_as_inputs(out_dir, protected)
    safe_dir.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open(pdf_path)
    rendered: list[str] = []
    try:
        mat = pymupdf.Matrix(dpi / 72.0, dpi / 72.0)
        for pno in page_numbers_1based:
            if 1 <= pno <= doc.page_count:
                pix = doc.load_page(pno - 1).get_pixmap(matrix=mat, alpha=False)
                with staged_output_file(
                    protected,
                    None,
                    default_dir=safe_dir,
                    default_stem=f"{pdf_path.stem}_page_{pno:03d}",
                    suffix="",
                    ext=".png",
                    overwrite=overwrite,
                    validate_kind="png",
                ) as ctx:
                    pix.save(str(ctx["tmp_path"]))
                rendered.append(str(ctx["final_path"]))
    finally:
        doc.close()
    return rendered


def _fallback_build_docx_from_pdf_text_and_tables(pdf_path: Path, out_docx: Path) -> None:
    """当 pdf2docx 在特殊字体流/矢量页上抛出异常时的兜底重建器：结合 PyMuPDF 段落与 pdfplumber 表格生成可编辑 DOCX。"""
    import docx
    import pymupdf

    tables_by_page: dict[int, list[list[list[str]]]] = {}
    try:
        import pdfplumber

        with pdfplumber.open(pdf_path) as pl_pdf:
            for idx, pg in enumerate(pl_pdf.pages):
                raw_tbls = pg.extract_tables() or []
                cleaned = [
                    [[(c or "").strip().replace("\n", " ") for c in row] for row in tbl if row]
                    for tbl in raw_tbls
                    if tbl
                ]
                if cleaned:
                    tables_by_page[idx] = cleaned
    except ImportError:
        pass

    wdoc = docx.Document()
    pdoc = pymupdf.open(pdf_path)
    try:
        for idx in range(pdoc.page_count):
            pg = pdoc.load_page(idx)
            for blk in pg.get_text("blocks"):
                if len(blk) >= 7 and blk[6] != 0:
                    continue
                txt = str(blk[4]).strip()
                if txt:
                    # 合并同一文本块内的折行，保留标题与段落
                    lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
                    wdoc.add_paragraph("\n".join(lines))
            for tbl_rows in tables_by_page.get(idx, []):
                n_cols = max((len(r) for r in tbl_rows), default=0)
                if n_cols > 0:
                    t = wdoc.add_table(rows=len(tbl_rows), cols=n_cols)
                    for r_i, r_vals in enumerate(tbl_rows):
                        for c_i, val in enumerate(r_vals[:n_cols]):
                            t.rows[r_i].cells[c_i].text = val
    finally:
        pdoc.close()
    wdoc.save(str(out_docx))


def convert_pdf_to_word(
    input_pdf: Path,
    output_docx: str | Path | None = None,
    *,
    apply_academic_format: bool = True,
    spec_overrides: dict[str, Any] | None = None,
    ocr_render_dir: Path | None = None,
    overwrite: bool = False,
) -> dict[str, Any]:
    """工作流 1：PDF 转 Word（类型识别 -> OCR 判定 -> 转换 -> 结构检查 -> 异常拆分与学术排版 -> 完整性验证）。"""
    from quality_control import run_five_layer_qa

    src_pdf = Path(input_pdf).resolve()
    if not src_pdf.is_file():
        raise FileNotFoundError(f"输入 PDF 文件不存在: {src_pdf}")
    src_sha_before = sha256_file(src_pdf)

    # 在进入任何临时目录或 OCR 分支前，预先分配并校验永久 DOCX 输出路径（保护源 PDF 并校验 .docx 扩展名）
    target_out, _ = allocate_output_path(
        [src_pdf],
        output_docx,
        suffix="converted",
        ext=".docx",
        overwrite=overwrite,
        allowed_exts=(".docx",),
    )

    profile = _inspect_pdf_profile(src_pdf)
    if profile.get("needs_password"):
        return {
            "status": STATUS_FAIL,
            "action": "pdf-to-word",
            "reason": "输入 PDF 受密码加密保护，请先运行 decrypt 解密。",
            "pdf_profile": profile,
        }
    if profile["pdf_type"] == "blank":
        return {
            "status": STATUS_FAIL,
            "action": "pdf-to-word",
            "reason": "输入 PDF 为空白文档（无文字、无扫描图、无矢量元素）。",
            "pdf_profile": profile,
        }

    born_pages = profile["born_digital_pages"]
    ocr_pages = profile["ocr_needed_pages"]
    vec_pages = profile["vector_only_pages"]
    vec_only = profile["pdf_type"] == "vector-only"
    all_non_digital_pages = sorted(set(ocr_pages) | (set(vec_pages) if vec_only else set()))
    ocr_rendered_pngs: list[str] = []
    rendered_ocr_pages: list[int] = []
    unrendered_ocr_pages: list[int] = []
    untranscribed_ocr_pages: list[int] = list(all_non_digital_pages)
    warnings_list: list[str] = []
    needs_review_list: list[str] = []

    # 若存在扫描页或无文字层矢量页，渲染预览 PNG 并按页跟踪未转录页
    if all_non_digital_pages:
        max_preview = 15
        rendered_ocr_pages = all_non_digital_pages[:max_preview]
        unrendered_ocr_pages = all_non_digital_pages[max_preview:]
        r_dir = Path(ocr_render_dir).resolve() if ocr_render_dir else (src_pdf.parent / f"{src_pdf.stem}_ocr_pages")
        ocr_rendered_pngs = _render_pdf_pages_to_dir(
            src_pdf,
            r_dir,
            rendered_ocr_pages,
            dpi=180,
            guard_inputs=[src_pdf],
            overwrite=False,
        )

        # 当不存在任何真正的文字型正文页时（涵盖纯扫描、仅页脚页码可选中的扫描页、扫描页+空白页、纯矢量页）
        if len(born_pages) == 0:
            tesseract_exe = shutil.which("tesseract")
            if tesseract_exe and ocr_rendered_pngs:
                import docx

                # 若文档超过默认预览批次且存在本地 OCR，继续渲染剩余待识别页以保证全文转录不漏页
                ocr_target_pngs = list(ocr_rendered_pngs)
                ocr_target_pages = list(rendered_ocr_pages)
                if unrendered_ocr_pages:
                    extra_pngs = _render_pdf_pages_to_dir(
                        src_pdf,
                        r_dir,
                        unrendered_ocr_pages,
                        dpi=180,
                        guard_inputs=[src_pdf],
                        overwrite=False,
                    )
                    ocr_target_pngs.extend(extra_pngs)
                    ocr_target_pages.extend(unrendered_ocr_pages)
                    ocr_rendered_pngs = ocr_target_pngs
                    rendered_ocr_pages = ocr_target_pages
                    unrendered_ocr_pages = []

                ocr_doc = docx.Document()
                transcribed_pages: list[int] = []
                for pno, png_p in zip(ocr_target_pages, ocr_target_pngs):
                    pr = subprocess.run(
                        [tesseract_exe, png_p, "stdout", "-l", "chi_sim+eng"],
                        capture_output=True,
                        text=True,
                        encoding="utf-8",
                        errors="replace",
                    )
                    if pr.returncode != 0:
                        pr = subprocess.run(
                            [tesseract_exe, png_p, "stdout"],
                            capture_output=True,
                            text=True,
                            encoding="utf-8",
                            errors="replace",
                        )
                    txt_ocr = pr.stdout.strip()
                    if txt_ocr:
                        transcribed_pages.append(pno)
                        for para_blk in re.split(r"\n{2,}", txt_ocr):
                            if para_blk.strip():
                                ocr_doc.add_paragraph(para_blk.strip())

                if transcribed_pages:
                    untranscribed_ocr_pages = [p for p in all_non_digital_pages if p not in set(transcribed_pages)]
                    with tempfile.TemporaryDirectory(prefix="adm_ocr_") as td:
                        raw_ocr_docx = Path(td) / "raw_ocr.docx"
                        ocr_doc.save(str(raw_ocr_docx))
                        fmt_res = format_docx_document(
                            raw_ocr_docx,
                            target_out,
                            spec_overrides=spec_overrides,
                            repair_pdf_artifacts=True,
                            overwrite=overwrite,
                            extra_guard_inputs=[src_pdf],
                        )
                    committed_docx = Path(fmt_res["output"]).resolve()
                    validate_staged_artifact(committed_docx, "docx")
                    src_intact = sha256_file(src_pdf) == src_sha_before
                    if not src_intact:
                        raise RuntimeError(f"严重错误：OCR 转换后源 PDF 哈希发生变化: {src_pdf}")
                    needs_review_list.append(
                        f"输入为无正文文字层 PDF ({profile['pdf_type']})，已通过本地 Tesseract 转录 {len(transcribed_pages)} 页（页码: {transcribed_pages}）并落盘至永久 DOCX，请人工复核 OCR 识别文字与公式。"
                    )
                    if untranscribed_ocr_pages:
                        needs_review_list.append(f"仍有未识别出文本的扫描页（页码: {untranscribed_ocr_pages}），需人工补充复核。")
                    return {
                        "status": STATUS_NEEDS_REVIEW,
                        "action": "pdf-to-word",
                        "pdf_profile": profile,
                        "output_docx": str(committed_docx),
                        "ocr_rendered_pngs": ocr_rendered_pngs,
                        "rendered_ocr_pages": rendered_ocr_pages,
                        "unrendered_ocr_pages": unrendered_ocr_pages,
                        "untranscribed_ocr_pages": untranscribed_ocr_pages,
                        "needs_review": needs_review_list,
                        "source_sha256_intact": src_intact,
                    }

            # 无本地 OCR 引擎（或 OCR 未返回任何文字）时：绝不把仅含页码/空白图的假 DOCX 判为 PASS
            render_msg = (
                f"已将需 OCR 的全部 {len(rendered_ocr_pages)} 页（页码: {rendered_ocr_pages}）渲染为预览 PNG 图像（见 ocr_rendered_pngs）。"
                if not unrendered_ocr_pages
                else (
                    f"已将前 {len(rendered_ocr_pages)} 个待 OCR 页（页码: {rendered_ocr_pages}）渲染为预览 PNG 图像（见 ocr_rendered_pngs）；"
                    f"其余 {len(unrendered_ocr_pages)} 页（页码: {unrendered_ocr_pages}）尚未渲染预览。"
                )
            )
            return {
                "status": STATUS_NEEDS_REVIEW,
                "action": "pdf-to-word",
                "pdf_profile": profile,
                "output_docx": None,
                "ocr_rendered_pngs": ocr_rendered_pngs,
                "rendered_ocr_pages": rendered_ocr_pages,
                "unrendered_ocr_pages": unrendered_ocr_pages,
                "untranscribed_ocr_pages": untranscribed_ocr_pages,
                "needs_review": [
                    f"检测到无有效正文文字层的 PDF ({profile['pdf_type']}，总页数 {profile['pages']}，待 OCR 页: {all_non_digital_pages}) 且本机未安装离线 OCR。",
                    render_msg + " 短文档可直接由多模态视觉读取转录；长篇批量文档在征得用户授权后可调用本地离线/重型 OCR 引擎。",
                ],
                "source_sha256_intact": (sha256_file(src_pdf) == src_sha_before),
            }

        # 混合型 PDF（既有数字文字页，也有未转录扫描页）：禁止宣称全文已转为可编辑文字
        if untranscribed_ocr_pages:
            needs_review_list.append(
                f"文档包含未转录的扫描/无文字层页面（页码: {untranscribed_ocr_pages}），已将页码 {rendered_ocr_pages} 渲染为 PNG 供补充转录复核，其余数字文字页已正常转换。"
            )

    with tempfile.TemporaryDirectory(prefix="adm_p2w_") as tmp_dir:
        raw_docx = Path(tmp_dir) / f"{src_pdf.stem}_raw.docx"
        used_converter = "pdf2docx"
        try:
            warnings.filterwarnings("ignore", category=FutureWarning)
            from pdf2docx import Converter

            cv = Converter(str(src_pdf))
            try:
                cv.convert(str(raw_docx))
            finally:
                cv.close()
            if not raw_docx.is_file() or raw_docx.stat().st_size == 0:
                raise RuntimeError("pdf2docx 输出为空")
        except Exception as exc:
            used_converter = f"pymupdf_fallback ({type(exc).__name__})"
            warnings_list.append(f"pdf2docx 转换回退至 PyMuPDF 结构重建器: {exc}")
            _fallback_build_docx_from_pdf_text_and_tables(src_pdf, raw_docx)

        # 步骤 3：结构探测（捕获标题与正文合并、伪标题、超宽图片等转换异常）
        raw_inspection = analyze_docx(raw_docx)

        # 步骤 4 & 5：拆分合并的标题与正文 + 执行学术规范排版
        if apply_academic_format:
            fmt_report = format_docx_document(
                raw_docx,
                target_out,
                spec_overrides=spec_overrides,
                repair_pdf_artifacts=True,
                overwrite=overwrite,
                extra_guard_inputs=[src_pdf],
            )
            final_docx = Path(fmt_report["output"])
        else:
            from docx import Document as _DocxLoad
            from format_docx import split_merged_heading_body_paragraphs

            with staged_output_file(
                [src_pdf],
                target_out,
                suffix="converted",
                ext=".docx",
                overwrite=overwrite,
                validate_kind="docx",
                allowed_exts=(".docx",),
            ) as ctx:
                d_tmp = _DocxLoad(str(raw_docx))
                splits = split_merged_heading_body_paragraphs(d_tmp)
                d_tmp.save(str(ctx["tmp_path"]))
            final_docx = ctx["final_path"]
            fmt_report = {"merged_headings_split": splits, "actions_log": []}

        # 步骤 6：双重完整性验证（Raw DOCX <-> Final DOCX 无丢字丢数 + Source PDF <-> Final DOCX 跨格式一致性）
        s_raw = snapshot_docx(raw_docx)
        s_fin = snapshot_docx(final_docx)
        docx_v_status, docx_v_errs, docx_v_warns = compare_docx_snapshots(
            s_raw,
            s_fin,
            allow_paragraph_splits=True,
        )

    qa_rep = run_five_layer_qa(
        target_path=final_docx,
        paired_pdf_path=src_pdf,
        layers=[1, 3, 5],
    )
    src_intact = (sha256_file(src_pdf) == src_sha_before)
    if not src_intact:
        docx_v_status = STATUS_FAIL
        docx_v_errs.append("严重错误：源 PDF SHA-256 发生变化！")

    sub_statuses = [docx_v_status, qa_rep["status"]]
    if untranscribed_ocr_pages or needs_review_list:
        sub_statuses.append(STATUS_NEEDS_REVIEW)
    if warnings_list:
        sub_statuses.append(STATUS_WARN)
    final_status = aggregate_statuses(sub_statuses)

    return {
        "status": final_status,
        "action": "pdf-to-word",
        "input_pdf": str(src_pdf),
        "output_docx": str(final_docx),
        "converter_used": used_converter,
        "source_sha256_intact": src_intact,
        "pdf_profile": profile,
        "raw_docx_anomalies_detected": raw_inspection["layout_anomalies"],
        "formatting_and_repairs": {
            "merged_headings_split": fmt_report.get("merged_headings_split", []),
            "actions_log": fmt_report.get("actions_log", []),
        },
        "docx_integrity_check": {
            "status": docx_v_status,
            "errors": docx_v_errs,
            "warnings": docx_v_warns,
        },
        "cross_format_qa": qa_rep,
        "ocr_rendered_pngs": ocr_rendered_pngs,
        "rendered_ocr_pages": rendered_ocr_pages,
        "unrendered_ocr_pages": unrendered_ocr_pages,
        "untranscribed_ocr_pages": untranscribed_ocr_pages,
        "warnings": warnings_list,
        "needs_review": needs_review_list,
    }


def convert_word_to_pdf(
    input_docx: Path,
    output_pdf: str | Path | None = None,
    *,
    source_pdf_guard: Path | None = None,
    render_dir: Path | None = None,
    update_fields: bool = True,
    overwrite: bool = False,
) -> dict[str, Any]:
    """工作流 2：Word 转 PDF（检查结构 -> 工作副本刷新目录及交叉引用 -> 原生引擎导出 -> PDF 版式与跨格式一致性核验 -> 渲染关键页）。"""
    from quality_control import run_five_layer_qa

    src_docx = Path(input_docx).resolve()
    if not src_docx.is_file():
        raise FileNotFoundError(f"输入 Word 文件不存在: {src_docx}")
    src_sha_before = sha256_file(src_docx)

    guard_inputs = [src_docx]
    if source_pdf_guard is not None:
        guard_inputs.append(Path(source_pdf_guard).resolve())

    # 预先校验目标路径防覆盖保护（若显式指定了已存在的 PDF 且未传 overwrite，立即拦截）
    target_pdf, is_explicit = allocate_output_path(
        guard_inputs,
        output_pdf,
        suffix="",
        ext=".pdf",
        overwrite=overwrite,
    )

    # 步骤 1：分析源 Word 文档结构与动态域分布
    inspection = analyze_docx(src_docx)
    env_info = check_environment(probe_uv_cache=False)
    word_auto = env_info["word_native_automation"]

    if not word_auto["available"]:
        return {
            "status": STATUS_NEEDS_REVIEW,
            "action": "word-to-pdf",
            "input_docx": str(src_docx),
            "output_pdf": None,
            "engine_used": "unavailable",
            "docx_inspection_route": inspection["recommended_route"],
            "needs_review": [
                f"当前平台 ({word_auto['platform']}) 未安装或不可调用本机桌面版 Microsoft Word 自动化引擎。",
                str(word_auto["fallback"]),
            ],
            "source_sha256_intact": (sha256_file(src_docx) == src_sha_before),
        }

    # 步骤 2 & 3：调用本机 Microsoft Word 原生引擎刷新目录/域（在隔离临时工作副本上刷新，保证源 DOCX 哈希 100% 不变！）并导出 PDF
    sys_name = platform.system().lower()
    com_action = "UpdateAndExportPdf" if update_fields else "ExportPdf"

    with tempfile.TemporaryDirectory(prefix="adm_w2p_") as tmp_dir:
        temp_updated_docx = Path(tmp_dir) / src_docx.name
        if sys_name == "windows":
            ps_script = WORD_DIR / "word_com_ops.ps1"
            params_payload = {
                "InputPath": str(src_docx),
                "Action": com_action,
                "OutputPath": str(temp_updated_docx) if update_fields else "",
                "PdfPath": str(target_pdf),
                "SourcePdfPath": str(source_pdf_guard.resolve()) if source_pdf_guard else "",
                "InPlace": False,
                "Overwrite": bool(overwrite and is_explicit),
            }
            params_json = Path(tmp_dir) / "wcom_params.json"
            params_json.write_text(json.dumps(params_payload, ensure_ascii=False), encoding="utf-8")

            ps_exe = word_auto.get("powershell") or "powershell.exe"
            proc = subprocess.run(
                [ps_exe, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps_script), "-ParamsJsonPath", str(params_json)],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
        else:
            # macOS Word AppleScript 通道
            sh_script = WORD_DIR / "word_ops.sh"
            cmd = ["bash", str(sh_script), "word", "--action", com_action, "--input", str(src_docx), "--pdf", str(target_pdf)]
            if update_fields:
                cmd.extend(["--output", str(temp_updated_docx)])
            if source_pdf_guard:
                cmd.extend(["--source-pdf", str(source_pdf_guard.resolve())])
            if overwrite and is_explicit:
                cmd.append("--overwrite")
            proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")

    if proc.returncode != 0:
        # 区分沙箱拦截 COM 权限与真实交叉引用断链错误
        combined_err = (proc.stderr + "\n" + proc.stdout).strip()
        is_com_blocked = any(
            kw in combined_err.lower()
            for kw in ("80070005", "access is denied", "retrieving the com class factory", "unauthorized", "dcom")
        )
        return {
            "status": STATUS_NEEDS_REVIEW if is_com_blocked else STATUS_FAIL,
            "action": "word-to-pdf",
            "input_docx": str(src_docx),
            "output_pdf": None,
            "engine_exit_code": proc.returncode,
            "reason": (
                "当前受限沙箱环境阻止了 Word COM 进程通信（可在非沙箱终端执行导出）。"
                if is_com_blocked
                else f"Word 原生导出或域更新失败 (exit={proc.returncode}): {combined_err[:500]}"
            ),
            "source_sha256_intact": (sha256_file(src_docx) == src_sha_before),
        }

    engine_rep = json.loads(proc.stdout)
    final_pdf = Path(engine_rep["output_pdf"])

    # 步骤 4：检查导出 PDF 的几何版式（第三层）与 Word<->PDF 跨格式内容一致性（第五层）
    pdf_qa_rep = run_five_layer_qa(target_path=final_pdf, layers=[1, 3])
    cross_qa_rep = run_five_layer_qa(target_path=src_docx, paired_pdf_path=final_pdf, layers=[5])

    # 步骤 5：渲染关键页面 PNG（默认前 min(5, 总页数) 页 + 版式告警页）
    import pymupdf

    d_pdf = pymupdf.open(final_pdf)
    total_pages = d_pdf.page_count
    d_pdf.close()
    key_pages = list(range(1, min(5, total_pages) + 1))
    preview_pngs: list[str] = []
    if render_dir is not None:
        r_dir = Path(render_dir).resolve()
        preview_pngs = _render_pdf_pages_to_dir(
            final_pdf,
            r_dir,
            key_pages,
            dpi=150,
            guard_inputs=guard_inputs + [final_pdf],
            overwrite=overwrite,
        )

    src_intact = (sha256_file(src_docx) == src_sha_before)
    overall_status = aggregate_statuses([
        normalize_status(engine_rep.get("status", "PASS")),
        pdf_qa_rep["status"],
        cross_qa_rep["status"],
        STATUS_PASS if src_intact else STATUS_FAIL,
    ])

    return {
        "status": overall_status,
        "action": "word-to-pdf",
        "input_docx": str(src_docx),
        "output_pdf": str(final_pdf),
        "source_sha256_intact": src_intact,
        "word_engine_report": engine_rep,
        "pdf_layout_qa": pdf_qa_rep,
        "cross_format_qa": cross_qa_rep,
        "rendered_key_pages": preview_pngs,
    }


def reformat_existing_pdf(
    input_pdf: Path,
    output_pdf: str | Path | None = None,
    *,
    work_docx_output: str | Path | None = None,
    spec_overrides: dict[str, Any] | None = None,
    render_dir: Path | None = None,
    overwrite: bool = False,
) -> dict[str, Any]:
    """工作流 3：现有 PDF 重新排版（PDF 分析 -> 转可编辑 DOCX 并执行学术排版 -> Word 原生导出新 PDF -> 与原 PDF 取证对比 + 版式检查）。"""
    import pdf_qa

    src_pdf = Path(input_pdf).resolve()
    if not src_pdf.is_file():
        raise FileNotFoundError(f"输入 PDF 文件不存在: {src_pdf}")
    src_sha_before = sha256_file(src_pdf)

    # 预先校验目标 PDF 输出路径合法且绝不与源 PDF 相同
    target_pdf, _ = allocate_output_path(
        [src_pdf],
        output_pdf,
        suffix="reformatted",
        ext=".pdf",
        overwrite=overwrite,
    )

    # 1. PDF -> 修复并学术排版的中间/交付 DOCX
    p2w_res = convert_pdf_to_word(
        src_pdf,
        output_docx=work_docx_output,
        apply_academic_format=True,
        spec_overrides=spec_overrides,
        overwrite=overwrite,
    )
    if not p2w_res.get("output_docx") or p2w_res["status"] == STATUS_FAIL:
        return {
            "status": p2w_res["status"],
            "action": "pdf-reformat",
            "stage_stopped": "pdf-to-word",
            "input_pdf": str(src_pdf),
            "output_docx": p2w_res.get("output_docx"),
            "output_pdf": None,
            "pdf_to_word_detail": p2w_res,
        }

    formatted_docx = Path(p2w_res["output_docx"])

    # 2. Formatted DOCX -> 新 PDF（强制传入 source_pdf_guard 硬件级保护源 PDF）
    w2p_res = convert_word_to_pdf(
        formatted_docx,
        output_pdf=target_pdf,
        source_pdf_guard=src_pdf,
        render_dir=render_dir,
        update_fields=True,
        overwrite=overwrite,
    )
    if not w2p_res.get("output_pdf"):
        return {
            "status": w2p_res["status"],
            "action": "pdf-reformat",
            "stage_stopped": "word-to-pdf",
            "input_pdf": str(src_pdf),
            "output_docx": str(formatted_docx),
            "output_pdf": None,
            "pdf_to_word_status": p2w_res["status"],
            "word_to_pdf_detail": w2p_res,
        }

    final_pdf = Path(w2p_res["output_pdf"])

    # 3. 与原始 PDF 执行 `reformat` 模式取证级对比（核查字数留存率、章节顺序、全部数值词元、数学符号、末段完整性与空白页）
    verify_ns = argparse.Namespace(
        original=str(src_pdf),
        modified=str(final_pdf),
        mode="reformat",
        pages=None,
        angle=0,
        extra_originals=None,
        expect_same_pages=False,
        allow_flattened=False,
        allow_review=True,
    )
    # 捕获 cmd_verify JSON 报告
    import io
    from contextlib import redirect_stdout

    buf = io.StringIO()
    with redirect_stdout(buf):
        pdf_qa.cmd_verify(verify_ns)
    reformat_verify_rep = json.loads(buf.getvalue())

    src_intact = (sha256_file(src_pdf) == src_sha_before)
    overall = aggregate_statuses([
        p2w_res["status"],
        w2p_res["status"],
        reformat_verify_rep["status"],
        STATUS_PASS if src_intact else STATUS_FAIL,
    ])

    return {
        "status": overall,
        "action": "pdf-reformat",
        "input_pdf": str(src_pdf),
        "intermediate_formatted_docx": str(formatted_docx),
        "output_pdf": str(final_pdf),
        "source_sha256_intact": src_intact,
        "pdf_to_word_status": p2w_res["status"],
        "word_to_pdf_status": w2p_res["status"],
        "source_vs_final_pdf_verify": reformat_verify_rep,
        "rendered_key_pages": w2p_res.get("rendered_key_pages", []),
    }


def main() -> int:
    ensure_utf8_stdio()
    ap = argparse.ArgumentParser(description="Word <-> PDF 双向转换与现有 PDF 重新排版工作流 CLI")
    sub = ap.add_subparsers(dest="subcmd", required=True)

    sp1 = sub.add_parser("pdf-to-word", help="识别 PDF 类型、转换可编辑 DOCX、拆分粘连标题并执行学术排版与完整性校验")
    sp1.add_argument("input_pdf", type=Path)
    sp1.add_argument("--output", default=None)
    sp1.add_argument("--spec", default=None, help="可选 Word 排版规范 JSON")
    sp1.add_argument("--no-format", action="store_true", help="仅转换并修复粘连标题，不应用默认学术字体/三线表基线")
    sp1.add_argument("--ocr-render-dir", type=Path, default=None)
    sp1.add_argument("--overwrite", action="store_true")
    sp1.add_argument("--allow-review", action="store_true")

    sp2 = sub.add_parser("word-to-pdf", help="检查 Word 文档、刷新目录及交叉引用、调用原生引擎导出 PDF 并检查版式")
    sp2.add_argument("input_docx", type=Path)
    sp2.add_argument("--output", default=None)
    sp2.add_argument("--source-pdf-guard", type=Path, default=None)
    sp2.add_argument("--render-dir", type=Path, default=None)
    sp2.add_argument("--no-update-fields", action="store_true")
    sp2.add_argument("--overwrite", action="store_true")
    sp2.add_argument("--allow-review", action="store_true")

    sp3 = sub.add_parser("pdf-reformat", help="现有 PDF 经 Word 学术排版模块重排后导出新 PDF，并与原 PDF 逐项比对")
    sp3.add_argument("input_pdf", type=Path)
    sp3.add_argument("--output", default=None)
    sp3.add_argument("--work-docx", default=None)
    sp3.add_argument("--spec", default=None)
    sp3.add_argument("--render-dir", type=Path, default=None)
    sp3.add_argument("--overwrite", action="store_true")
    sp3.add_argument("--allow-review", action="store_true")

    args = ap.parse_args()
    try:
        if args.subcmd == "pdf-to-word":
            ov = json.loads(Path(args.spec).read_text(encoding="utf-8")) if args.spec else None
            res = convert_pdf_to_word(
                args.input_pdf,
                args.output,
                apply_academic_format=not args.no_format,
                spec_overrides=ov,
                ocr_render_dir=args.ocr_render_dir,
                overwrite=args.overwrite,
            )
        elif args.subcmd == "word-to-pdf":
            res = convert_word_to_pdf(
                args.input_docx,
                args.output,
                source_pdf_guard=args.source_pdf_guard,
                render_dir=args.render_dir,
                update_fields=not args.no_update_fields,
                overwrite=args.overwrite,
            )
        else:
            ov = json.loads(Path(args.spec).read_text(encoding="utf-8")) if args.spec else None
            res = reformat_existing_pdf(
                args.input_pdf,
                args.output,
                work_docx_output=args.work_docx,
                spec_overrides=ov,
                render_dir=args.render_dir,
                overwrite=args.overwrite,
            )
        emit_json(res)
        return status_to_exit_code(res["status"], allow_review=args.allow_review)
    except (OutputGuardError, FileNotFoundError, ValueError) as exc:
        emit_json({"status": STATUS_FAIL, "error_type": type(exc).__name__, "reason": str(exc)}, to_stderr=True)
        return EXIT_USAGE_OR_GUARD


if __name__ == "__main__":
    raise SystemExit(main())
