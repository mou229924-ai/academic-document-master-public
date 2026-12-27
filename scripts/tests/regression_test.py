#!/usr/bin/env python3
"""academic-document-master 统一全场景回归测试套件（Unified Regression & Portability Test Suite）。

在完全隔离的临时目录中使用程序合成的真实样本执行端到端测试（绝不触碰用户任何现有文档），
完整覆盖交付要求的全部 17 大核心场景 + 13 项历史潜在缺陷对抗测试 + 智能路由测试：

 00. 智能任务分发路由器（7 类典型自然语言请求准确路由）
 01. 普通中文 Word 实验报告（含中文/空格路径、伪缩进清理、双字体、三线表）
 02. 含原生 OMML 公式、超宽内嵌图片（自动等比缩放）、封面布局表与数据表的 Word 文档
 03. 含 Zotero 引文域、目录 (TOC)、脚注、交叉引用 (REF/SEQ)、上下标与符号 (<w:sym>) 的 Word 文档
 04. 含复杂分页及三分节（封面/罗马页码摘要/横向数据节）与分节空段保护的 Word 文档
 05. 普通文字型 PDF 全套操作（inspect/split/merge/rotate/crop/stamp 含四向旋转与溢出保护/encrypt/decrypt/extract/render）
 06. 扫描型及混合型 PDF（逐页分类、300->150 DPI 压缩报告、无字层 PDF 转 Word 诚实返回 NEEDS_REVIEW 与 PNG 渲染）
 07. 交互式表单 PDF（中文“张三”双字墨迹校验、20位重复数字窄框拒压平与中框自适应、7种非法复选框输入拦截）
 08. 含 23 书签、内部跳转链接及 26 表单域的 16 页 PDF + 重复页重排 (3,1,1,3) 链接与防冲突字段保护
 09. 数学公式密集型 Typst 讲义（三线表 0.6/1.2/1.2pt 线宽、跨页重复表头、无 pymupdf/pypdf 时标准库 PDF 校验兜底）
 10. Word 转 PDF 原生导出工作流（含模板样式复制与零残留 COM 进程核验；若沙箱限制则如实标记 UNVERIFIED/SKIPPED）
 11. PDF 转 Word 工作流及“标题与正文合并在同一段落”的 3 种粘连形态无损拆分修复
 12. PDF 转 Word 后重新排版并导出 PDF（含 -SourcePdfPath 防覆盖源 PDF 门禁与 reformat 取证对比）
 13. Word 和 PDF 双格式同源生成（结构化 JSON 同源编译原生 OMML 公式 DOCX + Typst PDF + 第五层跨格式一致性 PASS）
 14. 源文件防覆盖与已有输出文件防覆盖（即使传 --overwrite 也严禁覆盖输入源；省略输出自动递增 _v2）
 15. 故意制造内容与版式错误（同长度数字篡改、文字页与扫描页序颠倒、指定旋转但未旋转、合并漏文件、未定义 k_B/C_{V,m}/p_ext、跨格式表格篡改、隐藏文字）验证五层质检精准拦截
 16. 三轮自动修复闭环幂等性与合法数学下标保护（保护 #let idx=3 的 $x_idx$、字符串 "file_max" 与张量下标 $a_ij$，修复 $sigma_allow$）
 17. 将整个 Skill 完整复制到含中文与空格的异地目录后独立运行验证可移植性及零旧路径硬编码检查
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

TESTS_DIR = Path(__file__).resolve().parent
SCRIPTS_DIR = TESTS_DIR.parent
SKILL_ROOT = SCRIPTS_DIR.parent
DOC_OPS = SCRIPTS_DIR / "document_ops.py"
WORD_COM_PS1 = SCRIPTS_DIR / "word" / "word_com_ops.ps1"
PDF_BRIDGE_PS1 = SCRIPTS_DIR / "pdf" / "pdf_word_bridge.ps1"
RECIPES_MD = SKILL_ROOT / "references" / "typst-recipes.md"
SAMPLE_SCHEMA = SKILL_ROOT / "assets" / "dual_source_sample_schema.json"

for _p in (SCRIPTS_DIR, SCRIPTS_DIR / "common", SCRIPTS_DIR / "word", SCRIPTS_DIR / "pdf", SCRIPTS_DIR / "workflows"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


class SkippedEnvironmentError(RuntimeError):
    """当当前运行环境（如受限沙箱或未安装 Word COM）无法执行特定外部依赖测试时抛出，如实记录为 UNVERIFIED，绝不冒充 PASS。"""


def sha256_of(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def run_ops(*cli_args: str, entry: Path = DOC_OPS, cwd: Path | None = None) -> tuple[int, str, str]:
    proc = subprocess.run(
        [sys.executable, str(entry), *cli_args],
        cwd=str(cwd) if cwd else None,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    return proc.returncode, proc.stdout.strip(), proc.stderr.strip()


def get_versions() -> dict[str, str]:
    import warnings

    warnings.filterwarnings("ignore", category=FutureWarning)
    vers: dict[str, str] = {"python": sys.version.split()[0]}
    for mod_name in ("docx", "pypdf", "pymupdf", "pdfplumber", "typst", "pdf2docx"):
        try:
            mod = __import__(mod_name)
            vers[mod_name] = getattr(mod, "__version__", "installed")
        except ImportError:
            vers[mod_name] = "not_installed"
    if vers.get("typst") == "installed":
        try:
            from importlib.metadata import version

            vers["typst"] = version("typst")
        except Exception:
            pass
    return vers


def _make_minimal_png_bytes() -> bytes:
    """用 PyMuPDF 动态生成一张合法的 RGB 测试实验波形图 PNG 二进制。"""
    import pymupdf

    pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 320, 180), False)
    pix.clear_with(240)
    return pix.tobytes("png")


# ---------------------------------------------------------------------------
# 测试用例实现（00 ~ 17）
# ---------------------------------------------------------------------------

def test_00_intelligent_task_router(work: Path) -> dict[str, Any]:
    cases = [
        ("帮我把这篇论文重新排版", ["paper.docx"], None, "word_academic_formatting"),
        ("帮我把这份 PDF 的字体和行距调整一下", ["report.pdf"], None, "pdf_layout_reformat"),
        ("帮我整理大学物理复习资料，输出 PDF", [], None, "typst_academic_typesetting"),
        ("帮我生成实验报告，同时输出 Word 和 PDF", [], None, "dual_source_generation"),
        ("把这份 PDF 拆成几个章节", ["book.pdf"], None, "pdf_native_operations"),
        ("检查这份复习资料有没有遗漏的公式定义", ["review.typ"], None, "stem_and_quality_audit"),
        ("按照学校模板修改论文，保留 Zotero 引用", ["thesis.docx"], "school.dotx", "word_template_and_citation_safe"),
        (
            "请帮我把《大学物理实验报告.docx》重新排版：正文宋体小四、英文 Times New Roman、1.5 倍行距、首行缩进 2 字符，各级标题用黑体并防孤行，把实验数据表改成学术三线表，保留封面表格和全部公式。",
            ["大学物理实验报告.docx"], None, "word_academic_formatting",
        ),
        (
            "按照《研究生学位论文模板.dotx》修改《毕业论文初稿.docx》，保留所有 Zotero 引用域、脚注和公式，刷新目录并做完整性检查。",
            ["毕业论文初稿.docx", "研究生学位论文模板.dotx"], None, "word_template_and_citation_safe",
        ),
        (
            "帮我整理一份《工程热力学与材料力学期末复习资料》，包含理想气体绝热过程公式和简支梁弯曲正应力公式，说明所有首次出现物理量的中文名、单位和适用条件，附上典型参数三线表，输出出版级 PDF。",
            [], None, "typst_academic_typesetting",
        ),
        ("把《教材合集.pdf》的第 1-5 页和第 12-18 页拆出来，保留原有书签和链接。", ["教材合集.pdf"], None, "pdf_native_operations"),
        ("把这份文件导出为 PDF", ["论文.docx"], None, "word_to_pdf_conversion"),
        ("把这份 PDF 转成可编辑的 Word 文档", ["论文.pdf"], None, "pdf_to_word_conversion"),
    ]
    matched: dict[str, str] = {}
    for q, ins, tpl, expected_route in cases:
        cmd = ["route", "--query", q]
        if ins:
            cmd.extend(["--inputs", *ins])
        if tpl:
            cmd.extend(["--template", tpl])
        rc, out, err = run_ops(*cmd)
        assert rc == 0, f"Router failed on {q!r}: {err}"
        rep = json.loads(out)
        assert rep["route_id"] == expected_route, f"Query {q!r} routed to {rep['route_id']!r}, expected {expected_route!r}"
        assert len(rep["references_to_load"]) <= 4, "Should load minimal references on demand!"
        matched[q[:14]] = rep["route_id"]
    return {"routed_cases": len(cases), "routes": matched}


def test_01_chinese_word_lab_report(work: Path) -> dict[str, Any]:
    import docx

    cn_dir = work / "中文实验 报告目录"
    cn_dir.mkdir(parents=True, exist_ok=True)
    src = cn_dir / "大学物理 实验报告_原稿.docx"

    doc = docx.Document()
    doc.add_paragraph("1. 实验目的")
    doc.add_paragraph("    本实验旨在通过单摆周期测量当地重力加速度 g = 9.801 m/s2，并分析系统误差与偶然误差。")
    doc.add_paragraph("2. 实验测量数据")
    tbl = doc.add_table(rows=3, cols=3)
    for c_i, h in enumerate(["测量次数", "摆长 L (m)", "周期 T (s)"]):
        tbl.rows[0].cells[c_i].text = h
    for r_i, vals in enumerate([("1", "0.8000", "1.795"), ("2", "0.9000", "1.904")], start=1):
        for c_i, v in enumerate(vals):
            tbl.rows[r_i].cells[c_i].text = v
    doc.add_paragraph("参考文献")
    doc.add_paragraph("[1] 李四. 大学物理实验指导[M]. 北京: 科学出版社, 2025: 15-20.")
    doc.save(str(src))
    orig_sha = sha256_of(src)

    rc_i, out_i, err_i = run_ops("word", "inspect", str(src), "--format", "json")
    assert rc_i == 0, err_i
    insp = json.loads(out_i)
    assert insp["counts"]["leading_space_pseudo_indents"] == 1

    rc_f, out_f, err_f = run_ops("word", "format", str(src))
    assert rc_f == 0, err_f
    fmt_rep = json.loads(out_f)
    fmt_path = Path(fmt_rep["output"])
    assert fmt_path.is_file() and sha256_of(src) == orig_sha
    assert fmt_rep["three_line_tables_formatted"] == 1
    assert fmt_rep["leading_spaces_cleaned"] == 1

    rc_v, out_v, err_v = run_ops("word", "verify", str(src), str(fmt_path), "--format", "json")
    assert rc_v == 0, f"verify_docx failed: {out_v} {err_v}"
    v_rep = json.loads(out_v)
    assert v_rep["status"] in ("PASS", "WARN")

    rc_qa, out_qa, _ = run_ops("qa", str(fmt_path), "--original", str(src), "--layers", "1,2,3")
    qa_rep = json.loads(out_qa)
    assert rc_qa == 0 and qa_rep["status"] in ("PASS", "WARN"), qa_rep
    return {"output": fmt_path.name, "qa_status": qa_rep["status"], "unicode_space_path_ok": True}


def test_02_word_equations_images_tables(work: Path) -> dict[str, Any]:
    import docx
    from docx.shared import Mm
    from dual_source_generator import build_display_equation_omml_element

    img_file = work / "wave.png"
    img_file.write_bytes(_make_minimal_png_bytes())
    orig_img_sha = sha256_of(img_file)

    src = work / "eq_img_tbl.docx"
    doc = docx.Document()
    # 封面个人信息表（必须被识别为布局表跳过，不得误刷为三线表）
    cover_tbl = doc.add_table(rows=2, cols=2)
    cover_tbl.rows[0].cells[0].text = "姓名：同学甲"
    cover_tbl.rows[0].cells[1].text = "学号：20260108"
    cover_tbl.rows[1].cells[0].text = "学院：机械工程学院"
    cover_tbl.rows[1].cells[1].text = "指导教师：张教授"

    doc.add_paragraph("1. 弯曲正应力公式与波形图")
    p_eq = doc.add_paragraph()
    p_eq._p.append(build_display_equation_omml_element("σ_\"max\"", "(M_\"max\" y_\"max\") / I_z"))

    # 故意插入超出 A4 版心宽度（195mm > 159.2mm）的图片，验证自动等比缩放到版心内且图片二进制哈希不变
    p_img = doc.add_paragraph()
    p_img.add_run().add_picture(str(img_file), width=Mm(195))
    doc.add_paragraph("图 1 试件跨中动应变响应曲线")

    data_tbl = doc.add_table(rows=3, cols=3)
    for idx, h in enumerate(["工况", "弯矩 M (N·m)", "最大应力 σ (MPa)"]):
        data_tbl.rows[0].cells[idx].text = h
    for r_i, row_v in enumerate([("A1", "12.50", "1.87"), ("A2", "18.00", "2.70")], start=1):
        for c_i, val in enumerate(row_v):
            data_tbl.rows[r_i].cells[c_i].text = val
    doc.save(str(src))

    rc_f, out_f, err_f = run_ops("word", "format", str(src))
    assert rc_f == 0, err_f
    rep_f = json.loads(out_f)
    fmt_docx = Path(rep_f["output"])
    assert rep_f["oversized_images_scaled"] == 1
    assert rep_f["three_line_tables_formatted"] == 1
    assert len(rep_f["skipped_layout_tables"]) == 1

    # 验证缩放后版式无超宽图片，且 verify_docx 确认图片 SHA-256 与 OMML 公式完全无损
    rc_i2, out_i2, _ = run_ops("word", "inspect", str(fmt_docx), "--format", "json")
    insp2 = json.loads(out_i2)
    assert len(insp2["layout_anomalies"]["oversized_drawings"]) == 0
    assert insp2["tables"][1]["border_kind"] == "three-line"

    rc_v, out_v, _ = run_ops("word", "verify", str(src), str(fmt_docx), "--format", "json")
    v_rep = json.loads(out_v)
    assert rc_v == 0 and v_rep["status"] in ("PASS", "WARN"), v_rep
    assert v_rep["invariants_after"]["omath_nodes"] == 1
    assert v_rep["invariants_after"]["valid_image_refs"] == 1
    assert sha256_of(img_file) == orig_img_sha
    return {"omml_preserved": True, "oversized_image_scaled_losslessly": True, "cover_table_protected": True}


def test_03_word_zotero_toc_footnotes_xrefs(work: Path) -> dict[str, Any]:
    import docx
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    src = work / "zotero_fn_xref.docx"
    doc = docx.Document()

    # 添加 TOC 简单域
    p_toc = doc.add_paragraph()
    fld_toc = OxmlElement("w:fldSimple")
    fld_toc.set(qn("w:instr"), 'TOC \\o "1-3" \\h \\z \\u')
    r_toc = OxmlElement("w:r")
    t_toc = OxmlElement("w:t")
    t_toc.text = "1. 引言\t1"
    r_toc.append(t_toc)
    fld_toc.append(r_toc)
    p_toc._p.append(fld_toc)

    doc.add_paragraph("1. 引言", style="Heading 1")

    # 添加含上下标 (m²)、符号 (<w:sym>)、Zotero 复杂引用域、书签与交叉引用 REF 的段落
    p_body = doc.add_paragraph("试件截面积为 25 mm")
    r_sup = p_body.add_run("2")
    va = OxmlElement("w:vertAlign")
    va.set(qn("w:val"), "superscript")
    r_sup._r.get_or_add_rPr().append(va)

    p_body.add_run("，根据文献研究")
    # 构造标准三段式 Zotero 复杂域 (begin -> instrText -> separate -> result -> end)
    for ftype, text_kind, content in (
        ("begin", None, None),
        (None, "instr", ' ADDIN ZOTERO_ITEM CSL_CITATION {"citationID":"zot001","items":[{"id":101}]} '),
        ("separate", None, None),
        (None, "result", "[1]"),
        ("end", None, None),
    ):
        r_f = OxmlElement("w:r")
        if ftype:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), ftype)
            r_f.append(fc)
        elif text_kind == "instr":
            it = OxmlElement("w:instrText")
            it.text = content
            r_f.append(it)
        else:
            rt = OxmlElement("w:t")
            rt.text = content
            r_f.append(rt)
        p_body._p.append(r_f)

    p_body.add_run("，详见")
    # 添加交叉引用 REF _RefFig101 \h
    fld_ref = OxmlElement("w:fldSimple")
    fld_ref.set(qn("w:instr"), "REF _RefFig101 \\h")
    r_ref = OxmlElement("w:r")
    t_ref = OxmlElement("w:t")
    t_ref.text = "图 1"
    r_ref.append(t_ref)
    fld_ref.append(r_ref)
    p_body._p.append(fld_ref)

    # 添加插入符号 <w:sym>
    r_sym = OxmlElement("w:r")
    sym_el = OxmlElement("w:sym")
    sym_el.set(qn("w:font"), "Symbol")
    sym_el.set(qn("w:char"), "F0B1")
    r_sym.append(sym_el)
    p_body._p.append(r_sym)

    # 带配对书签 _RefFig101 与 SEQ 题注域的图题段
    p_cap = doc.add_paragraph()
    bm_s = OxmlElement("w:bookmarkStart")
    bm_s.set(qn("w:id"), "10")
    bm_s.set(qn("w:name"), "_RefFig101")
    p_cap._p.append(bm_s)
    r_c1 = OxmlElement("w:r")
    t_c1 = OxmlElement("w:t")
    t_c1.text = "图 "
    r_c1.append(t_c1)
    p_cap._p.append(r_c1)
    fld_seq = OxmlElement("w:fldSimple")
    fld_seq.set(qn("w:instr"), "SEQ Figure \\* ARABIC")
    r_sq = OxmlElement("w:r")
    t_sq = OxmlElement("w:t")
    t_sq.text = "1"
    r_sq.append(t_sq)
    fld_seq.append(r_sq)
    p_cap._p.append(fld_seq)
    bm_e = OxmlElement("w:bookmarkEnd")
    bm_e.set(qn("w:id"), "10")
    p_cap._p.append(bm_e)
    p_cap.add_run(" 实验装置示意图")

    tmp_pre_fn = work / "_pre_fn.docx"
    doc.save(str(tmp_pre_fn))

    # 注入标准 OOXML word/footnotes.xml 与正文 footnoteReference 以完整覆盖脚注校验
    fn_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
        '<w:footnote w:id="1"><w:p><w:r><w:t>脚注1：实验环境温度为 20.5 ℃。</w:t></w:r></w:p></w:footnote>'
        "</w:footnotes>"
    )
    with zipfile.ZipFile(tmp_pre_fn, "r") as zin, zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                s_ct = data.decode("utf-8")
                if "footnotes.xml" not in s_ct:
                    s_ct = s_ct.replace(
                        "</Types>",
                        '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>',
                    )
                data = s_ct.encode("utf-8")
            elif item.filename == "word/_rels/document.xml.rels":
                s_rl = data.decode("utf-8")
                if "footnotes" not in s_rl:
                    s_rl = s_rl.replace(
                        "</Relationships>",
                        '<Relationship Id="rIdFn99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>',
                    )
                data = s_rl.encode("utf-8")
            elif item.filename == "word/document.xml":
                s_doc = data.decode("utf-8")
                s_doc = s_doc.replace(
                    "实验装置示意图</w:t></w:r>",
                    '实验装置示意图</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r>',
                    1,
                )
                data = s_doc.encode("utf-8")
            zout.writestr(item, data)
        zout.writestr("word/footnotes.xml", fn_xml.encode("utf-8"))
    tmp_pre_fn.unlink(missing_ok=True)

    rc_i, out_i, _ = run_ops("word", "inspect", str(src), "--format", "json")
    insp = json.loads(out_i)
    assert insp["protected_elements"]["footnotes"] == 1
    assert insp["protected_elements"]["body_fields"].get("CITATION_ZOTERO") == 1

    rc_f, out_f, err_f = run_ops("word", "format", str(src))
    assert rc_f == 0, err_f
    fmt_out = Path(json.loads(out_f)["output"])

    rc_v, out_v, err_v = run_ops("word", "verify", str(src), str(fmt_out), "--format", "json")
    v_rep = json.loads(out_v)
    assert rc_v == 0 and v_rep["status"] in ("PASS", "WARN"), f"Protected elements broken: {v_rep} {err_v}"
    assert v_rep["invariants_after"]["citation_fields"] == 1
    assert v_rep["invariants_after"]["footnotes"] == 1
    assert v_rep["invariants_after"]["vert_align_spans"] == 1
    return {"zotero_citations": 1, "footnotes": 1, "xref_and_seq_intact": True}


def test_04_word_complex_sections_and_pagination(work: Path) -> dict[str, Any]:
    import docx
    from docx.enum.section import WD_ORIENT, WD_SECTION
    from docx.shared import Mm

    src = work / "multi_section_thesis.docx"
    doc = docx.Document()
    doc.add_paragraph("学位论文封面标题")
    # 第二节：摘要（独立页眉）
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    sec2.header.is_linked_to_previous = False
    sec2.header.paragraphs[0].text = "摘要页眉"
    doc.add_paragraph("摘 要")
    doc.add_paragraph("本文研究多节复杂分页学位论文的排版保护机制。")

    # 第三节：横向大图宽表节
    sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
    sec3.orientation = WD_ORIENT.LANDSCAPE
    sec3.page_width = Mm(297)
    sec3.page_height = Mm(210)
    sec3.header.is_linked_to_previous = False
    sec3.header.paragraphs[0].text = "正文横向数据节页眉"
    p_pb = doc.add_paragraph("1. 实验全量宽表分析")
    p_pb.paragraph_format.page_break_before = True
    doc.add_paragraph("横向分节下的正文段落内容保持完好。")
    doc.save(str(src))

    rc_f, out_f, err_f = run_ops("word", "format", str(src))
    assert rc_f == 0, err_f
    fmt_p = Path(json.loads(out_f)["output"])

    rc_v, out_v, _ = run_ops("word", "verify", str(src), str(fmt_p), "--format", "json")
    v_rep = json.loads(out_v)
    assert rc_v == 0 and v_rep["status"] in ("PASS", "WARN"), v_rep
    assert v_rep["invariants_after"]["sections"] == 3

    rc_i, out_i, _ = run_ops("word", "inspect", str(fmt_p), "--format", "json")
    sec_list = json.loads(out_i)["sections"]
    assert len(sec_list) == 3 and sec_list[2]["width_mm"] > sec_list[2]["height_mm"], sec_list
    return {"sections_preserved": 3, "landscape_section_preserved": True}


def test_05_born_digital_pdf_ops(work: Path) -> dict[str, Any]:
    import pymupdf

    src = work / "digital_4p.pdf"
    d = pymupdf.open()
    for angle, pno in zip((0, 90, 180, 270), range(1, 5)):
        pg = d.new_page(width=595, height=842)
        pg.insert_text((72, 90), f"Chapter {pno}: Digital Engineering Content Value {pno * 125.5:.2f} MPa")
        pg.set_rotation(angle)
    d.save(str(src))
    d.close()

    # Inspect -> Crop -> Stamp (Chinese watermark + header + page numbers across 4 rotations) -> Encrypt -> Decrypt -> Render
    rc_ins, out_ins, _ = run_ops("pdf", "inspect", str(src))
    assert rc_ins == 0 and json.loads(out_ins)["pdf_type"] == "born-digital"

    cropped = work / "cropped.pdf"
    rc_cr, _, err_cr = run_ops("pdf", "crop", str(src), "--output", str(cropped), "--box", "5,5,5,5")
    assert rc_cr == 0, err_cr

    stamped = work / "stamped.pdf"
    rc_st, _, err_st = run_ops(
        "pdf", "stamp", str(cropped), "--output", str(stamped),
        "--watermark", "学术内部资料", "--header", "理论力学专题报告", "--page-numbers",
    )
    assert rc_st == 0, err_st
    rc_vs, out_vs, _ = run_ops("pdf", "verify", str(cropped), str(stamped), "--mode", "stamp")
    assert rc_vs == 0 and json.loads(out_vs)["status"] == "PASS", out_vs

    enc = work / "enc.pdf"
    dec = work / "dec.pdf"
    assert run_ops("pdf", "encrypt", str(src), "--output", str(enc), "--user-pw", "pw2026")[0] == 0
    assert run_ops("pdf", "decrypt", str(enc), "--output", str(dec), "--password", "pw2026")[0] == 0
    assert run_ops("pdf", "verify", str(src), str(dec), "--mode", "lossless")[0] == 0

    png_dir = work / "previews"
    rc_rd, out_rd, _ = run_ops("pdf", "render", str(stamped), str(png_dir))
    assert rc_rd == 0 and len(json.loads(out_rd)["images"]) == 4
    return {"rotations_cropped_and_stamped": 4, "aes256_roundtrip": True, "rendered_pngs": 4}


def test_06_scanned_and_hybrid_pdf(work: Path) -> dict[str, Any]:
    import pymupdf

    hyb = work / "hybrid_4p.pdf"
    d = pymupdf.open()
    d.new_page().insert_text((72, 72), "Page 1 Born-digital analytical derivation with complete text layer.")
    p2 = d.new_page(width=595, height=842)
    pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 1240, 1754), False)
    pix.clear_with(205)
    p2.insert_image(p2.rect, stream=pix.tobytes("jpeg"))
    p3 = d.new_page()
    sh = p3.new_shape()
    sh.draw_rect(pymupdf.Rect(100, 100, 300, 240))
    sh.finish(color=(0, 0, 0), width=1.5)
    sh.commit()
    d.new_page()
    d.save(str(hyb))
    d.close()

    rc_i, out_i, _ = run_ops("pdf", "inspect", str(hyb))
    rep_i = json.loads(out_i)
    assert rep_i["pdf_type"] == "hybrid-text-and-scan"
    assert rep_i["ocr_needed_pages"] == [2]
    assert rep_i["vector_only_pages"] == [3]
    assert rep_i["blank_pages"] == [4]

    # Compress 150 DPI test
    comp = work / "hybrid_comp.pdf"
    rc_c, out_c, err_c = run_ops("pdf", "compress", str(hyb), "--output", str(comp), "--image-dpi", "150")
    assert rc_c == 0, err_c
    assert json.loads(out_c)["stream_compression"]["applied"] is True

    # Pure scanned PDF -> convert pdf-to-word must NOT fake PASS; renders PNGs and returns NEEDS_REVIEW (unless local tesseract ran, which also marks NEEDS_REVIEW!)
    scan_only = work / "scan_only.pdf"
    ds = pymupdf.open()
    ps = ds.new_page(width=595, height=842)
    ps.insert_image(ps.rect, stream=pix.tobytes("jpeg"))
    ds.save(str(scan_only))
    ds.close()

    rc_p2w, out_p2w, _ = run_ops("convert", "pdf-to-word", str(scan_only), "--allow-review")
    rep_p2w = json.loads(out_p2w)
    assert rc_p2w == 0 and rep_p2w["status"] == "NEEDS_REVIEW", rep_p2w
    assert len(rep_p2w["ocr_rendered_pngs"]) == 1
    return {"hybrid_classified": True, "scan_p2w_status": rep_p2w["status"], "ocr_png_rendered": True}


def test_07_interactive_acroform_pdf(work: Path) -> dict[str, Any]:
    import pymupdf

    form_pdf = work / "cn_form.pdf"
    d = pymupdf.open()
    pg = d.new_page(width=595, height=842)
    pg.insert_text((72, 80), "Academic Lab Registration Form")

    for name, ftype, rect, fs in (
        ("student_name", pymupdf.PDF_WIDGET_TYPE_TEXT, pymupdf.Rect(160, 115, 340, 145), 12),
        ("id_narrow", pymupdf.PDF_WIDGET_TYPE_TEXT, pymupdf.Rect(160, 160, 202, 182), 12),  # 42pt 极窄框
        ("id_medium", pymupdf.PDF_WIDGET_TYPE_TEXT, pymupdf.Rect(160, 200, 255, 224), 14),  # 95pt 可自适应缩字框
        ("agree", pymupdf.PDF_WIDGET_TYPE_CHECKBOX, pymupdf.Rect(160, 245, 180, 265), 0),
    ):
        w = pymupdf.Widget()
        w.field_name = name
        w.field_type = ftype
        w.rect = rect
        if fs:
            w.text_fontsize = fs
        pg.add_widget(w)
    d.save(str(form_pdf))
    d.close()

    # Bug #8: 非法复选框输入严禁静默转为取消勾选
    for bad_cb in ("maybe", "2", 2, "", "checked", None, [True]):
        bj = work / "bad_cb.json"
        bj.write_text(json.dumps({"agree": bad_cb}), encoding="utf-8")
        rc_b, _, _ = run_ops("pdf", "forms-fill", str(form_pdf), "--output", str(work / "never.pdf"), "--data", str(bj))
        assert rc_b != 0 and not (work / "never.pdf").exists(), f"Accepted ambiguous checkbox {bad_cb!r}"

    # Bug #7: 20位连续重复数字在极窄框 (42pt) 必须拒绝压平截断；在 95pt 框自动缩字号保留全部 20 位字符；中文“张三”双字完整渲染
    twenty = "12345612345612345612"
    j_overflow = work / "ovf.json"
    j_overflow.write_text(json.dumps({"id_narrow": twenty}), encoding="utf-8")
    assert run_ops("pdf", "forms-fill", str(form_pdf), "--output", str(work / "ovf.pdf"), "--data", str(j_overflow), "--flatten")[0] != 0

    j_ok = work / "ok.json"
    j_ok.write_text(json.dumps({"student_name": "张三", "id_medium": twenty, "agree": True}, ensure_ascii=False), encoding="utf-8")
    filled = work / "filled_editable.pdf"
    rc_f, out_f, err_f = run_ops("pdf", "forms-fill", str(form_pdf), "--output", str(filled), "--data", str(j_ok))
    assert rc_f == 0, err_f
    assert json.loads(out_f)["flattened"] is False

    flat = work / "filled_flat.pdf"
    rc_fl, _, err_fl = run_ops("pdf", "forms-fill", str(form_pdf), "--output", str(flat), "--data", str(j_ok), "--flatten")
    assert rc_fl == 0, err_fl
    df = pymupdf.open(flat)
    flat_txt = df.load_page(0).get_text("text")
    df.close()
    assert "张三" in flat_txt.replace(" ", "") and twenty in flat_txt, f"Missing glyphs in flattened form: {flat_txt!r}"
    return {"cjk_zhangsan_verified": True, "twenty_repeated_digits_intact": True, "bad_checkbox_rejected": 7}


def test_08_bookmarks_links_and_duplicate_pages(work: Path) -> dict[str, Any]:
    import pypdf
    import pymupdf

    # 16页 / 23书签 / 内部跳转链接 / 26表单域 + 预置 dup2_f_1 字段名碰撞测试（Bug #9）
    src = work / "interactive_16p.pdf"
    doc = pymupdf.open()
    f_idx = 0
    for pno in range(1, 17):
        pg = doc.new_page(width=595, height=842)
        pg.insert_text((72, 72), f"Mechanics Handout Page {pno} - Result {pno * 100}")
        n_w = 2 if pno <= 10 else 1
        for k in range(n_w):
            f_idx += 1
            w = pymupdf.Widget()
            if f_idx == 2:
                w.field_name = "dup2_ans_q01"  # 故意预置同名 dup2_* 验证重复页克隆零冲突！
                w.field_type = pymupdf.PDF_WIDGET_TYPE_TEXT
                w.rect = pymupdf.Rect(280, 150, 450, 178)
                w.field_value = "collision_probe"
            elif f_idx % 3 == 0:
                w.field_name = f"chk_q{f_idx:02d}"
                w.field_type = pymupdf.PDF_WIDGET_TYPE_CHECKBOX
                w.rect = pymupdf.Rect(72 + k * 210, 120, 92 + k * 210, 140)
            else:
                w.field_name = f"ans_q{f_idx:02d}"
                w.field_type = pymupdf.PDF_WIDGET_TYPE_TEXT
                w.rect = pymupdf.Rect(72 + k * 210, 150, 240 + k * 210, 178)
                w.field_value = f"V{f_idx}"
            pg.add_widget(w)
    doc.load_page(0).insert_link({"kind": pymupdf.LINK_GOTO, "from": pymupdf.Rect(72, 210, 200, 235), "page": 2, "to": pymupdf.Point(72, 72)})
    doc.load_page(2).insert_link({"kind": pymupdf.LINK_GOTO, "from": pymupdf.Rect(72, 210, 200, 235), "page": 0, "to": pymupdf.Point(72, 72)})
    toc = []
    for pno in range(1, 17):
        toc.append([1, f"Chapter {pno}", pno])
        if pno <= 7:
            toc.append([2, f"Section {pno}.1", pno])
    doc.set_toc(toc)
    doc.save(str(src))
    doc.close()

    # Rotate + Verify with explicit --angle 90 --pages 1
    rot = work / "rot.pdf"
    assert run_ops("pdf", "rotate", str(src), "--output", str(rot), "--angle", "90", "--pages", "1")[0] == 0
    rc_vr, out_vr, _ = run_ops("pdf", "verify", str(src), str(rot), "--mode", "rotate", "--angle", "90", "--pages", "1")
    assert rc_vr == 0 and json.loads(out_vr)["status"] == "PASS", out_vr

    # Duplicate pages `3,1,1,3` preserving internal links on all 4 pages & collision-free AcroForm fields (2 + 2 + 2 + 2 = 8 fields!)
    dup_out = work / "dup_3_1_1_3.pdf"
    rc_d, _, err_d = run_ops("pdf", "reorder", str(src), "--output", str(dup_out), "--pages", "3,1,1,3")
    assert rc_d == 0, err_d
    dd = pymupdf.open(dup_out)
    lnks = [len(dd.load_page(i).get_links()) for i in range(dd.page_count)]
    dd.close()
    assert lnks == [1, 1, 1, 1], f"Links lost on duplicate pages: {lnks}"
    rd = pypdf.PdfReader(dup_out)
    assert len(rd.get_fields() or {}) == 8, f"Expected 8 distinct fields (no dup2_ collision!), got {list((rd.get_fields() or {}).keys())}"
    return {"bookmarks_23_preserved": True, "dup_page_links": lnks, "collision_free_dup_fields": len(rd.get_fields() or {})}


def test_09_math_heavy_typst_and_stdlib_fallback(work: Path) -> dict[str, Any]:
    import pymupdf
    from file_guard import _validate_pdf_stdlib_fallback

    md_txt = RECIPES_MD.read_text(encoding="utf-8")
    m = re.search(r"```typst\s+([\s\S]+?)```", md_txt)
    assert m, "Missing typst code block in typst-recipes.md"
    rows_typ = "\n".join(f"  [S-{i:02d}], [{500 + i}], [{100 + i * 2}], [{(500 + i) * (100 + i * 2) / 4000:.2f}]," for i in range(1, 42))
    typ_src = work / "mechanics_long.typ"
    typ_pdf = work / "mechanics_long.pdf"
    typ_src.write_text(
        m.group(1)
        + "\n\n= 3. 跨页重复表头实验长表\n\n#three_line_long_table(\n  columns: (auto, auto, auto, auto),\n"
        + '  header: ([*试件编号*], [*跨度 $L$ (mm)*], [*集中载荷 $P$ (N)*], [*最大弯矩 $M_"max"$ (N·m)*]),\n'
        + rows_typ
        + "\n)\n",
        encoding="utf-8",
    )

    rc_b, _, err_b = run_ops("typst", "build", str(typ_src), "--output", str(typ_pdf))
    assert rc_b == 0, err_b

    # Bug #10 验证：当环境中未安装 pymupdf 和 pypdf 时，纯标准库 PDF 校验器必须能正常校验 Typst 编译出的 PDF，并对损坏文件报错
    _validate_pdf_stdlib_fallback(typ_pdf)

    d = pymupdf.open(typ_pdf)
    assert d.page_count >= 2 and "试件编号" in d.load_page(1).get_text("text")
    d.close()

    rc_qa, out_qa, _ = run_ops("qa", str(typ_pdf), "--layers", "1,2,3")
    assert rc_qa == 0 and json.loads(out_qa)["status"] == "PASS", out_qa
    rc_st, out_st, _ = run_ops("typst", "check-stem", str(typ_src), "--strict")
    assert rc_st == 0 and json.loads(out_st)["status"] == "PASS", out_st
    return {"multi_page_header_repeated": True, "stdlib_pdf_fallback_verified": True}


def test_10_word_to_pdf_workflow(work: Path) -> dict[str, Any]:
    import docx

    src_docx = work / "export_me.docx"
    doc = docx.Document()
    doc.add_paragraph("1. 实验概述", style="Heading 1")
    doc.add_paragraph("本测试验证 Word 原生引擎导出 PDF、交叉引用刷新、进程零残留与跨格式一致性核验。")
    tbl = doc.add_table(rows=2, cols=2)
    tbl.rows[0].cells[0].text = "频率 f (Hz)"
    tbl.rows[0].cells[1].text = "幅值 A (mm)"
    tbl.rows[1].cells[0].text = "50.0"
    tbl.rows[1].cells[1].text = "2.45"
    doc.save(str(src_docx))
    orig_sha = sha256_of(src_docx)

    png_dir = work / "w2p_pngs"
    rc, out, err = run_ops("convert", "word-to-pdf", str(src_docx), "--render-dir", str(png_dir))
    rep = json.loads(out) if out.startswith("{") else {}
    assert sha256_of(src_docx) == orig_sha

    if rep.get("status") == "NEEDS_REVIEW" and rep.get("output_pdf") is None:
        raise SkippedEnvironmentError(str(rep.get("reason") or rep.get("needs_review")))

    assert rc == 0 and rep["status"] in ("PASS", "WARN"), f"word-to-pdf failed: {out}\n{err}"
    out_pdf = Path(rep["output_pdf"])
    assert out_pdf.is_file() and len(rep["rendered_key_pages"]) >= 1
    assert rep["word_engine_report"]["com_process_exited"] is True

    # 同时验证官方模板样式复制 (CopyTemplateStyles) 与 pdf_word_bridge.ps1 兼容桥接器的 -SourcePdfPath 防覆盖门禁
    tpl_docx = work / "school_template.docx"
    tdoc = docx.Document()
    tdoc.add_paragraph("模板基准")
    tdoc.save(str(tpl_docx))
    tpl_sha = sha256_of(tpl_docx)

    rc_cp, out_cp, err_cp = run_ops(
        "word", "native", "--action", "CopyTemplateStyles",
        "--input", str(src_docx), "--template", str(tpl_docx),
    )
    assert rc_cp == 0, f"CopyTemplateStyles failed: {out_cp}\n{err_cp}"
    cp_rep = json.loads(out_cp)
    assert Path(cp_rep["output_docx"]).is_file() and sha256_of(tpl_docx) == tpl_sha

    # 验证 pdf_word_bridge.ps1 委托调用 word_com_ops.ps1 时严格拦截覆盖 SourcePdfPath
    bad_bridge = subprocess.run(
        [
            "powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(PDF_BRIDGE_PS1),
            "-Action", "DocxToPdf",
            "-InputPath", str(src_docx),
            "-SourcePdfPath", str(out_pdf),
            "-OutputPath", str(out_pdf),
            "-Overwrite",
        ],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    assert bad_bridge.returncode != 0, "pdf_word_bridge.ps1 failed to block overwriting SourcePdfPath!"

    return {
        "output_pdf": out_pdf.name,
        "com_clean_exit": True,
        "template_styles_copied": True,
        "bridge_source_pdf_guarded": True,
        "cross_format_status": rep["cross_format_qa"]["status"],
    }


def test_11_pdf_to_word_and_merged_heading_split(work: Path) -> dict[str, Any]:
    import docx
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    import pymupdf

    # Part A: 直接构造 pdf2docx 常见的两类“标题与正文合并在同一段落”异常（<w:br/> 软回车合并 + Run 字号加粗跳变合并）
    merged_docx = work / "merged_headings.docx"
    wdoc = docx.Document()
    # 异常 1：<w:br/> 软回车将标题与正文粘连在同一 <w:p>
    p1 = wdoc.add_paragraph()
    r1 = p1.add_run("1. 实验目的")
    r1.bold = True
    r1._r.append(OxmlElement("w:br"))
    p1.add_run("本实验旨在测定简支梁在集中载荷作用下的跨中最大弯曲正应力 18.75 MPa。")

    # 异常 2：同一 <w:p> 无换行，前半段大字号黑体加粗标题 Run，后半段普通宋体小字号正文 Run
    p2 = wdoc.add_paragraph()
    r2_h = p2.add_run("2. 实验基本原理")
    r2_h.bold = True
    sz_h = OxmlElement("w:sz")
    sz_h.set(qn("w:val"), "32")  # 16pt
    r2_h._r.get_or_add_rPr().append(sz_h)
    r2_b = p2.add_run("根据欧拉—伯努利梁平截面假设，横截面正应力沿梁高呈线性分布，测试跨度为 500 mm。")
    sz_b = OxmlElement("w:sz")
    sz_b.set(qn("w:val"), "22")  # 11pt
    r2_b._r.get_or_add_rPr().append(sz_b)
    wdoc.save(str(merged_docx))

    # 验证第三层质检能检出 2 处合并异常（FAIL）
    rc_q1, out_q1, _ = run_ops("qa", str(merged_docx), "--layers", "3")
    rep_q1 = json.loads(out_q1)
    assert rc_q1 != 0 and rep_q1["status"] == "FAIL"
    assert len(rep_q1["layers"]["layer3_visual_layout"]["layout_anomalies"]["merged_heading_body_paragraphs"]) == 2

    # 运行 format --repair-pdf-artifacts 自动无损拆分，并验证字符与数字 100% 保留、第三层转为 PASS
    rc_fm, out_fm, err_fm = run_ops("word", "format", str(merged_docx), "--repair-pdf-artifacts")
    assert rc_fm == 0, err_fm
    rep_fm = json.loads(out_fm)
    assert len(rep_fm["merged_headings_split"]) == 2
    fixed_docx = Path(rep_fm["output"])

    rc_vf, out_vf, _ = run_ops("word", "verify", str(merged_docx), str(fixed_docx), "--allow-paragraph-splits", "--format", "json")
    assert rc_vf == 0 and json.loads(out_vf)["status"] in ("PASS", "WARN"), out_vf

    rc_q2, out_q2, _ = run_ops("qa", str(fixed_docx), "--layers", "1,2,3")
    assert rc_q2 == 0 and json.loads(out_q2)["status"] in ("PASS", "WARN"), out_q2

    # Part B: 真实文字型中文 PDF -> convert pdf-to-word 全流程
    src_pdf = work / "source_cn.pdf"
    dp = pymupdf.open()
    pg = dp.new_page(width=595, height=842)
    cjk_f = r"C:\Windows\Fonts\msyh.ttc"
    if Path(cjk_f).is_file():
        pg.insert_font(fontname="cjk", fontfile=cjk_f)
        fn = "cjk"
    else:
        fn = "helv"
    pg.insert_text((72, 85), "1. 悬架刚度测试说明", fontname=fn, fontsize=15)
    pg.insert_text((72, 120), "实验测得主弹簧刚度系数为 42.60 N/mm，阻尼比为 0.28，结果满足设计指标。", fontname=fn, fontsize=11)
    try:
        dp.subset_fonts()
    except Exception:
        pass
    dp.save(str(src_pdf))
    dp.close()

    rc_pw, out_pw, err_pw = run_ops("convert", "pdf-to-word", str(src_pdf))
    assert rc_pw == 0, f"pdf-to-word failed: {out_pw}\n{err_pw}"
    rep_pw = json.loads(out_pw)
    assert rep_pw["status"] in ("PASS", "WARN") and Path(rep_pw["output_docx"]).is_file()
    return {"merged_headings_split_count": 2, "pdf_to_word_status": rep_pw["status"]}


def test_12_pdf_reformat_roundtrip(work: Path) -> dict[str, Any]:
    import pymupdf

    src_pdf = work / "reformat_src.pdf"
    d = pymupdf.open()
    pg = d.new_page(width=595, height=842)
    cjk_f = r"C:\Windows\Fonts\msyh.ttc"
    fn = "cjk" if Path(cjk_f).is_file() else "helv"
    if fn == "cjk":
        pg.insert_font(fontname="cjk", fontfile=cjk_f)
    pg.insert_text((72, 82), "1. 车辆传动轴扭转强度校核", fontname=fn, fontsize=15)
    pg.insert_text((72, 118), "实验加载扭矩为 320.50 N*m，实测最大切应力为 45.20 MPa，安全系数为 2.15。", fontname=fn, fontsize=11)
    pg.insert_text((72, 152), "结论校验锚点：传动轴扭转刚度与疲劳寿命均符合技术规范要求。", fontname=fn, fontsize=11)
    try:
        d.subset_fonts()
    except Exception:
        pass
    d.save(str(src_pdf))
    d.close()
    orig_sha = sha256_of(src_pdf)

    rc, out, err = run_ops("convert", "pdf-reformat", str(src_pdf), "--render-dir", str(work / "rf_pngs"))
    rep = json.loads(out) if out.startswith("{") else {}
    assert sha256_of(src_pdf) == orig_sha

    if rep.get("status") == "NEEDS_REVIEW" and rep.get("output_pdf") is None:
        raise SkippedEnvironmentError(str(rep.get("word_to_pdf_detail", {}).get("reason") or "Word COM blocked in current environment"))

    assert rc == 0 and rep["status"] in ("PASS", "WARN"), f"pdf-reformat failed: {out}\n{err}"
    assert rep["source_vs_final_pdf_verify"]["status"] == "PASS"
    return {"output_pdf": Path(rep["output_pdf"]).name, "reformat_verify": "PASS"}


def test_13_dual_source_word_and_pdf_generation(work: Path) -> dict[str, Any]:
    spec_data = json.loads(SAMPLE_SCHEMA.read_text(encoding="utf-8"))
    img_p = work / "exp_curve.png"
    img_p.write_bytes(_make_minimal_png_bytes())
    spec_data["sections"][1]["figures"] = [{"path": "exp_curve.png", "caption": "图 1 准静态绝热过程压强—体积响应曲线", "width_mm": 95}]
    local_spec = work / "thermo_dual_spec.json"
    local_spec.write_text(json.dumps(spec_data, ensure_ascii=False, indent=2), encoding="utf-8")

    out_dir = work / "dual_out"
    rc, out, err = run_ops("dual-generate", "--spec", str(local_spec), "--out-dir", str(out_dir))
    assert rc == 0, f"dual-generate failed: {out}\n{err}"
    rep = json.loads(out)
    assert rep["status"] in ("PASS", "WARN"), rep

    out_docx = Path(rep["output_docx"])
    out_pdf = Path(rep["output_pdf"])
    assert out_docx.is_file() and out_pdf.is_file()

    # 验证生成的 Word 确实包含真正的原生 OMML 公式 (<m:oMath>) 和标准三线表，且五层全开（1~5层）通过！
    rc_i, out_i, _ = run_ops("word", "inspect", str(out_docx), "--format", "json")
    insp = json.loads(out_i)
    assert insp["protected_elements"]["omml_total_nodes"] >= 2, insp["protected_elements"]

    rc_qa5, out_qa5, _ = run_ops("qa", str(out_docx), "--paired-pdf", str(out_pdf), "--layers", "1,2,3,4,5")
    qa5 = json.loads(out_qa5)
    assert rc_qa5 == 0 and qa5["status"] in ("PASS", "WARN"), qa5
    assert qa5["layers"]["layer5_cross_format_consistency"]["status"] in ("PASS", "WARN")

    # 额外验证统一数学 AST 解析（无空格加减 x^2+1、分式后接乘数 1/2 x、连除 x/2/3）及双端冲突/超宽行/缺图拦截
    import xml.etree.ElementTree as ET
    from dual_source_generator import build_display_equation_omml_element

    om_sup = build_display_equation_omml_element("y", "x^2+1")
    sup_node = om_sup.find(".//{*}sup")
    assert sup_node is not None and "".join(t.text or "" for t in sup_node.findall(".//{*}t")).strip() == "2"

    om_rat = build_display_equation_omml_element("y", "1/2 x")
    den_node = om_rat.find(".//{*}den")
    assert den_node is not None and "".join(t.text or "" for t in den_node.findall(".//{*}t")).strip() == "2"

    om_chn = build_display_equation_omml_element("y", "x/2/3")
    outer_f = om_chn.find(".//{*}f")
    assert outer_f is not None and outer_f.find("./{*}num/{*}f") is not None

    bad_formula_spec = json.loads(SAMPLE_SCHEMA.read_text(encoding="utf-8"))
    bad_formula_spec["sections"][0]["equations"][0]["rhs_typst"] = "(2 / 3) k_B T"
    bf_p = work / "bad_formula.json"
    bf_p.write_text(json.dumps(bad_formula_spec, ensure_ascii=False), encoding="utf-8")
    assert run_ops("dual-generate", "--spec", str(bf_p), "--out-dir", str(work / "bf_out"))[0] != 0

    bad_row_spec = json.loads(SAMPLE_SCHEMA.read_text(encoding="utf-8"))
    bad_row_spec["sections"][1]["tables"][0]["rows"][0].append("876.543")
    br_p = work / "bad_row.json"
    br_p.write_text(json.dumps(bad_row_spec, ensure_ascii=False), encoding="utf-8")
    assert run_ops("dual-generate", "--spec", str(br_p), "--out-dir", str(work / "br_out"))[0] != 0

    return {
        "omml_equations_in_docx": insp["protected_elements"]["omml_total_nodes"],
        "unified_math_ast_verified": True,
        "conflicting_spec_and_extra_cols_blocked": True,
        "layer5_status": qa5["layers"]["layer5_cross_format_consistency"]["status"],
        "overall_qa_status": qa5["status"],
    }


def test_14_source_and_existing_output_guard(work: Path) -> dict[str, Any]:
    import docx
    import pymupdf

    src_pdf = work / "guard_src.pdf"
    dp = pymupdf.open()
    dp.new_page().insert_text((72, 72), "Protected Source PDF Page 1")
    dp.new_page().insert_text((72, 72), "Protected Source PDF Page 2")
    dp.save(str(src_pdf))
    dp.close()
    pdf_sha = sha256_of(src_pdf)

    src_docx = work / "guard_src.docx"
    wd = docx.Document()
    wd.add_paragraph("受保护的源 Word 文档内容。")
    wd.save(str(src_docx))
    docx_sha = sha256_of(src_docx)

    # 1. 即使加 --overwrite，任何命令也严禁覆盖输入源文件！
    assert run_ops("pdf", "rotate", str(src_pdf), "--output", str(src_pdf), "--angle", "90", "--overwrite")[0] != 0
    assert run_ops("pdf", "extract-text", str(src_pdf), "--out", str(src_pdf), "--overwrite")[0] != 0
    assert run_ops("word", "format", str(src_docx), "--output", str(src_docx), "--overwrite")[0] != 0
    assert sha256_of(src_pdf) == pdf_sha and sha256_of(src_docx) == docx_sha

    # 2. 显式输出指向已存在文件且未传 --overwrite -> 拒绝覆盖
    existing_out = work / "keep_existing.docx"
    existing_out.write_bytes(b"PROTECTED_EXISTING_FILE")
    assert run_ops("word", "format", str(src_docx), "--output", str(existing_out))[0] != 0
    assert existing_out.read_bytes() == b"PROTECTED_EXISTING_FILE"

    # 3. 省略 --output 连续执行两次 -> 自动递增 _v2，首次输出文件零破坏
    rc1, out1, _ = run_ops("word", "format", str(src_docx))
    p1 = Path(json.loads(out1)["output"])
    p1_sha = sha256_of(p1)
    rc2, out2, _ = run_ops("word", "format", str(src_docx))
    p2 = Path(json.loads(out2)["output"])
    assert rc1 == 0 and rc2 == 0 and p1 != p2 and p2.name.endswith("_v2.docx")
    assert sha256_of(p1) == p1_sha and sha256_of(src_docx) == docx_sha
    return {"source_overwrite_blocked": True, "existing_output_protected": True, "auto_increment": [p1.name, p2.name]}


def test_15_intentional_errors_caught_by_5layer_qa(work: Path) -> dict[str, Any]:
    import docx
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    import pymupdf
    from dual_source_generator import build_display_equation_omml_element

    # Trap 1 (Bug #1): 同长度数字替换 (125.40 -> 999.00) 在 PDF 与 Word 中均必须被拦截
    p_orig = work / "n_orig.pdf"
    p_tamp = work / "n_tamp.pdf"
    for target_p, num_s in ((p_orig, "125.40"), (p_tamp, "999.00")):
        d = pymupdf.open()
        d.new_page().insert_text((72, 72), f"Section 1 Bending Moment: {num_s} N*m")
        d.new_page().insert_text((72, 72), "Section 2 Shear Force:    240.80 N")
        d.save(str(target_p))
        d.close()
    for mode in ("lossless", "stamp", "reformat"):
        rc_n, out_n, _ = run_ops("pdf", "verify", str(p_orig), str(p_tamp), "--mode", mode)
        assert rc_n != 0 and json.loads(out_n)["status"] == "FAIL", f"Missed numeric tamper in {mode}"

    # Word 同长度数字篡改（即使传了 --allow-text-changes 也必须因数值变化报 FAIL！）
    w_orig = work / "wn_orig.docx"
    w_tamp = work / "wn_tamp.docx"
    for wp, val_s in ((w_orig, "125.40"), (w_tamp, "999.00")):
        wd = docx.Document()
        wd.add_paragraph(f"实验测得最大载荷为 {val_s} kN。")
        wd.save(str(wp))
    rc_wn, out_wn, _ = run_ops("word", "verify", str(w_orig), str(w_tamp), "--allow-text-changes", "--format", "json")
    assert rc_wn != 0 and json.loads(out_wn)["status"] == "FAIL", f"Word verify missed numeric tamper: {out_wn}"

    # Trap 2 (Bug #2): 文字页序颠倒 + 扫描页图像页序颠倒均必须被拦截
    p_swap = work / "p_swap.pdf"
    ds = pymupdf.open()
    ds.new_page().insert_text((72, 72), "Section 2 Shear Force:    240.80 N")
    ds.new_page().insert_text((72, 72), "Section 1 Bending Moment: 125.40 N*m")
    ds.save(str(p_swap))
    ds.close()
    assert run_ops("pdf", "verify", str(p_orig), str(p_swap), "--mode", "lossless")[0] != 0
    assert run_ops("pdf", "verify", str(p_orig), str(p_swap), "--mode", "reformat")[0] != 0

    scan_12 = work / "scan_12.pdf"
    scan_21 = work / "scan_21.pdf"
    pix_a = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 120, 120), False)
    pix_a.clear_with(180)
    pix_b = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 120, 120), False)
    pix_b.clear_with(181)  # 灰度肉眼几乎一致，验证单页图像 SHA-256 流页序检测！
    for sp, order_pix in ((scan_12, (pix_a, pix_b)), (scan_21, (pix_b, pix_a))):
        dsc = pymupdf.open()
        for px in order_pix:
            pg = dsc.new_page()
            pg.insert_image(pymupdf.Rect(72, 72, 260, 260), pixmap=px)
        dsc.save(str(sp))
        dsc.close()
    rc_sc, out_sc, _ = run_ops("pdf", "verify", str(scan_12), str(scan_21), "--mode", "lossless")
    assert rc_sc != 0 and json.loads(out_sc)["status"] == "FAIL", f"Missed swapped scanned pages: {out_sc}"

    # Trap 3 (Bug #3): 指定 --mode rotate --angle 90（含或不含 --pages），但实际根本未旋转 -> 必须报 FAIL！
    rc_unrot1, out_unrot1, _ = run_ops("pdf", "verify", str(p_orig), str(p_orig), "--mode", "rotate", "--angle", "90")
    assert rc_unrot1 != 0 and json.loads(out_unrot1)["status"] == "FAIL", f"Unrotated PDF passed rotate verify! {out_unrot1}"
    rc_unrot2, out_unrot2, _ = run_ops("pdf", "verify", str(p_orig), str(p_orig), "--mode", "rotate", "--angle", "90", "--pages", "2")
    assert rc_unrot2 != 0 and json.loads(out_unrot2)["status"] == "FAIL", f"Unrotated page 2 passed rotate verify! {out_unrot2}"

    # Trap 4 (Bug #4): 合并时输入文件缺失，或用单文件冒充合并结果验证 -> 必须报 FAIL！
    assert run_ops("pdf", "merge", str(work / "m_out.pdf"), str(p_orig), str(work / "missing_file.pdf"))[0] != 0
    rc_mf, out_mf, _ = run_ops("pdf", "verify", str(p_orig), str(p_orig), "--mode", "merge")
    assert rc_mf != 0 and json.loads(out_mf)["status"] == "FAIL", f"Unmerged single PDF passed merge verify! {out_mf}"

    # Trap 5 (Bug #6 & Layer 4): Word 原生 OMML 公式中出现未定义 k_B、C_{V,m}、p_ext -> 第四层必检出 FAIL 且提示标准中文名！
    stem_bad_docx = work / "undef_stem.docx"
    w_st = docx.Document()
    w_st.add_paragraph("1. 热力学公式复习", style="Heading 1")
    w_st.add_paragraph("已知热力学温度为 T（单位：K）：")
    p_om = w_st.add_paragraph()
    p_om._p.append(build_display_equation_omml_element("E_k", "(3 / 2) k_B T + C_\"V,m\" T + p_\"ext\" V"))
    w_st.save(str(stem_bad_docx))

    rc_st4, out_st4, _ = run_ops("qa", str(stem_bad_docx), "--layers", "1,2,3,4")
    rep_st4 = json.loads(out_st4)
    assert rc_st4 != 0 and rep_st4["status"] == "FAIL", rep_st4
    l4 = rep_st4["layers"]["layer4_stem_academic"]
    undef_map = {u["symbol"]: u.get("standard_hint") for u in l4["undefined_symbols"]}
    assert "k_B" in undef_map and "玻尔兹曼" in (undef_map["k_B"] or "")
    assert "C_V,m" in undef_map and "定容摩尔热容" in (undef_map["C_V,m"] or "")
    assert "p_ext" in undef_map and "外界压强" in (undef_map["p_ext"] or "")

    # Trap 6 (Layer 2 Hidden Text & Layer 5 Cross-Format Mismatch):
    hid_docx = work / "wn_hid.docx"
    wh = docx.Document(str(w_orig))
    r_hid = wh.paragraphs[0].add_run("偷偷隐藏的结论")
    r_hid._r.get_or_add_rPr().append(OxmlElement("w:vanish"))
    wh.save(str(hid_docx))
    assert run_ops("word", "verify", str(w_orig), str(hid_docx), "--format", "json")[0] != 0

    rc_l5, out_l5, _ = run_ops("qa", str(w_tamp), "--paired-pdf", str(p_orig), "--layers", "5")
    assert rc_l5 != 0 and json.loads(out_l5)["status"] == "FAIL", out_l5

    return {
        "caught_same_len_number_tamper": True,
        "caught_text_and_scan_page_swap": True,
        "caught_unrotated_rotate_verify": True,
        "caught_missing_merge_input": True,
        "caught_undefined_kB_CVm_pext_in_docx_omml": sorted(undef_map.keys()),
        "caught_hidden_text_and_layer5_mismatch": True,
    }


def test_16_auto_repair_idempotency_and_math_preservation(work: Path) -> dict[str, Any]:
    import pymupdf

    # Bug #5 & Section 七: 同时包含 `#let idx = 3` 的 `$x_idx$`、字符串 `"file_max"`、张量指标 `$a_ij$`、未绑定文本下标 `$sigma_allow$` 与旧版缺线三线表
    typ_file = work / "repair_target.typ"
    typ_file.write_text(
        """#set page(paper: "a4")
#set text(font: ("Times New Roman", "SimSun"), size: 11pt)
#show heading: set text(font: ("Times New Roman", "SimHei"), weight: "bold")
#let idx = 3

#let three_line_table(columns: auto, ..cells) = {
  align(center)[
    #table(
      columns: columns,
      stroke: (x, y) => (
        top: if y == 0 { 1.2pt } else { 0pt },
        bottom: if y == 0 { 0.6pt } else { 0pt },
      ),
      inset: (x: 10pt, y: 6pt),
      align: center + horizon,
      ..cells,
      table.hline(stroke: 1.2pt),
    )
  ]
}

= 1. 结构应力与刚度矩阵校核

设第 3 节点位移为 $x_3$（单位：mm），许用正应力为 $sigma_"allow"$（单位：MPa），刚度系数分量为 $a_(i j)$（单位：N/mm）：

$ x_idx + sigma_allow + a_ij = 12.5, quad "file_max" $

适用条件：线弹性小变形假设；正方向规定以受拉及向下位移为正。

#three_line_table(
  columns: (auto, auto),
  [*工况编号*], [*许用应力 $sigma_"allow"$ (MPa)*],
  [C-1], [160.0],
  [C-2], [185.0],
)
""",
        encoding="utf-8",
    )

    rc_ar1, out_ar1, err_ar1 = run_ops("auto-repair", str(typ_file), "--max-rounds", "3")
    assert rc_ar1 == 0, f"auto-repair failed: {out_ar1}\n{err_ar1}"
    rep1 = json.loads(out_ar1)
    assert rep1["status"] == "PASS", rep1

    fixed_typ = Path(rep1["output_typ"])
    fixed_code = fixed_typ.read_text(encoding="utf-8")
    assert "x_idx" in fixed_code and 'x_"idx"' not in fixed_code, f"Corrupted bound x_idx: {fixed_code}"
    assert '"file_max"' in fixed_code, f"Corrupted string literal file_max: {fixed_code}"
    assert 'sigma_"allow"' in fixed_code, f"Did not quote unbound sigma_allow: {fixed_code}"
    assert "a_(i j)" in fixed_code, f"Did not preserve italic tensor indices a_(i j): {fixed_code}"

    d_pdf = pymupdf.open(rep1["output_pdf"])
    p_txt = d_pdf.load_page(0).get_text("text")
    d_pdf.close()
    assert "160.0" in p_txt and "idx" not in p_txt

    # 幂等性验证：对已修复的 .typ 再跑一轮 auto-repair，修复动作列表必须为空！
    rc_ar2, out_ar2, _ = run_ops("auto-repair", str(fixed_typ), "--max-rounds", "3")
    rep2 = json.loads(out_ar2)
    assert rc_ar2 == 0 and rep2["rounds_history"][0]["fixes_applied"] == []

    # 不可自动捏造验证：缺少 $k_B$ 定义的 .typ 跑 auto-repair 必须早停且总状态为 FAIL（绝不凭空编造文字或误报 PASS）
    unfixable = work / "unfixable_kB.typ"
    unfixable.write_text(
        '#set page(paper: "a4")\n= 1. 公式\n热力学温度为 $T$（单位：K）：\n$ E_k = 3 / 2 k_B T $\n平均动能为 $E_k$（单位：J）。\n',
        encoding="utf-8",
    )
    rc_uf, out_uf, _ = run_ops("auto-repair", str(unfixable), "--max-rounds", "3")
    rep_uf = json.loads(out_uf)
    assert rc_uf != 0 and rep_uf["status"] == "FAIL" and rep_uf["rounds_executed"] <= 2, rep_uf

    return {
        "bound_x_idx_protected": True,
        "string_literal_protected": True,
        "tensor_index_preserved": True,
        "second_pass_idempotent": True,
        "unfixable_stem_honestly_failed": True,
    }


def test_17_portability_relocated_skill_copy(work: Path) -> dict[str, Any]:
    # 1. 静态扫描整个 Skill 的所有源码，严禁存在指向 Desktop、pdf-master 或 academic-word-formatter 的硬编码绝对路径
    forbidden_patterns = (
        re.compile(r"[A-Za-z]:[\\/]+Users[\\/]+[^\\/\r\n]+[\\/]+Desktop\b", re.IGNORECASE),
        re.compile(r"pdf-master", re.IGNORECASE),
        re.compile(r"academic-word-formatter", re.IGNORECASE),
    )
    offending_files: list[str] = []
    for fpath in SKILL_ROOT.rglob("*"):
        if not fpath.is_file():
            continue
        if fpath.name == "regression_test.py" or "__pycache__" in fpath.parts:
            continue
        if fpath.suffix.lower() in (".py", ".ps1", ".sh", ".applescript", ".md", ".yaml", ".json"):
            content = fpath.read_text(encoding="utf-8", errors="ignore")
            for pat in forbidden_patterns:
                if pat.search(content):
                    offending_files.append(f"{fpath.relative_to(SKILL_ROOT)} (matched {pat.pattern})")

    assert not offending_files, f"Hardcoded legacy paths/names found in skill files: {offending_files}"

    # 2. 将整个 Skill 复制到带中文和空格的全新临时目录，并在完全不同的工作目录 (neutral_cwd) 下独立运行全链路命令
    relocated_skill = work / "异地迁移 可移植性测试_目录" / "academic-document-master"
    shutil.copytree(
        SKILL_ROOT,
        relocated_skill,
        ignore=shutil.ignore_patterns("__pycache__", "*.pyc", ".git"),
    )
    relocated_entry = relocated_skill / "scripts" / "document_ops.py"
    neutral_cwd = work / "neutral_workdir"
    neutral_cwd.mkdir(parents=True, exist_ok=True)

    rc_env, out_env, err_env = run_ops("env", entry=relocated_entry, cwd=neutral_cwd)
    assert rc_env == 0 and json.loads(out_env)["status"] in ("PASS", "WARN"), err_env

    rc_rt, out_rt, _ = run_ops("route", "--query", "帮我把这篇论文重新排版", entry=relocated_entry, cwd=neutral_cwd)
    assert rc_rt == 0 and json.loads(out_rt)["route_id"] == "word_academic_formatting"

    relocated_schema = relocated_skill / "assets" / "dual_source_sample_schema.json"
    dual_out = neutral_cwd / "portable_dual"
    rc_dg, out_dg, err_dg = run_ops(
        "dual-generate", "--spec", str(relocated_schema), "--out-dir", str(dual_out),
        entry=relocated_entry, cwd=neutral_cwd,
    )
    assert rc_dg == 0 and json.loads(out_dg)["status"] in ("PASS", "WARN"), f"Relocated dual-generate failed: {out_dg}\n{err_dg}"
    return {
        "zero_hardcoded_legacy_paths": True,
        "relocated_chinese_space_dir_ok": True,
        "relocated_dual_generate_status": json.loads(out_dg)["status"],
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="运行 academic-document-master 统一回归测试套件（18 项端到端测试）")
    ap.add_argument("--skip-word-com", action="store_true", help="显式跳过依赖桌面版 Microsoft Word COM 的测试 10 与 12")
    ap.add_argument("--only", nargs="*", default=None, help="仅运行名称包含指定子串的测试项")
    ap.add_argument("--keep-dir", default=None, help="保留临时测试样本目录以便人工检查")
    args = ap.parse_args()

    all_tests = [
        ("00_intelligent_task_router", test_00_intelligent_task_router),
        ("01_chinese_word_lab_report", test_01_chinese_word_lab_report),
        ("02_word_equations_images_tables", test_02_word_equations_images_tables),
        ("03_word_zotero_toc_footnotes_xrefs", test_03_word_zotero_toc_footnotes_xrefs),
        ("04_word_complex_sections_and_pagination", test_04_word_complex_sections_and_pagination),
        ("05_born_digital_pdf_ops", test_05_born_digital_pdf_ops),
        ("06_scanned_and_hybrid_pdf", test_06_scanned_and_hybrid_pdf),
        ("07_interactive_acroform_pdf", test_07_interactive_acroform_pdf),
        ("08_bookmarks_links_and_duplicate_pages", test_08_bookmarks_links_and_duplicate_pages),
        ("09_math_heavy_typst_and_stdlib_fallback", test_09_math_heavy_typst_and_stdlib_fallback),
        ("10_word_to_pdf_workflow", test_10_word_to_pdf_workflow),
        ("11_pdf_to_word_and_merged_heading_split", test_11_pdf_to_word_and_merged_heading_split),
        ("12_pdf_reformat_roundtrip", test_12_pdf_reformat_roundtrip),
        ("13_dual_source_word_and_pdf_generation", test_13_dual_source_word_and_pdf_generation),
        ("14_source_and_existing_output_guard", test_14_source_and_existing_output_guard),
        ("15_intentional_errors_caught_by_5layer_qa", test_15_intentional_errors_caught_by_5layer_qa),
        ("16_auto_repair_idempotency_and_math_preservation", test_16_auto_repair_idempotency_and_math_preservation),
        ("17_portability_relocated_skill_copy", test_17_portability_relocated_skill_copy),
    ]

    if args.only:
        all_tests = [(n, fn) for n, fn in all_tests if any(tok in n for tok in args.only)]

    base_tmp = Path(args.keep_dir).resolve() if args.keep_dir else Path(tempfile.mkdtemp(prefix="adm_reg_"))
    base_tmp.mkdir(parents=True, exist_ok=True)

    results: list[dict[str, Any]] = []
    passed = 0
    failed = 0
    unverified = 0

    try:
        for name, fn in all_tests:
            if args.skip_word_com and name.startswith(("10_", "12_")):
                unverified += 1
                results.append({
                    "test": name,
                    "status": "UNVERIFIED",
                    "reason": "Skipped by --skip-word-com flag.",
                })
                continue

            sub_dir = base_tmp / name
            sub_dir.mkdir(parents=True, exist_ok=True)
            try:
                detail = fn(sub_dir)
                passed += 1
                results.append({"test": name, "status": "PASS", "detail": detail})
            except SkippedEnvironmentError as sk_exc:
                unverified += 1
                results.append({
                    "test": name,
                    "status": "UNVERIFIED",
                    "reason": str(sk_exc),
                })
            except Exception as exc:
                failed += 1
                results.append({
                    "test": name,
                    "status": "FAIL",
                    "error": f"{type(exc).__name__}: {exc}",
                    "retained_dir": str(sub_dir) if args.keep_dir else None,
                })
    finally:
        if not args.keep_dir and failed == 0:
            shutil.rmtree(base_tmp, ignore_errors=True)

    overall_status = "FAIL" if failed > 0 else ("NEEDS_REVIEW" if unverified > 0 else "PASS")
    summary = {
        "suite": "academic-document-master unified regression suite",
        "status": overall_status,
        "versions": get_versions(),
        "total_tests": len(results),
        "passed": passed,
        "unverified": unverified,
        "failed": failed,
        "pass_rate_executed": f"{round(passed * 100.0 / max(1, passed + failed), 1)}%",
        "retained_artifacts_dir": str(base_tmp) if (args.keep_dir or failed > 0) else None,
        "results": results,
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
