#!/usr/bin/env python3
"""零外部依赖的 Microsoft Word (.docx) 一键深度结构与排版异常分析器。

同时支持 Transitional OOXML 与 ISO/IEC 29500 Strict OOXML。
在完整保留原有 v6 全部探测能力（保护对象、活动页眉页脚修订、脚注引文域、
跨表格与文本框的多级自动编号、逻辑列数计算、`tblPrEx` 异常边框识别）的基础上，新增：
1. 标题与正文错误合并检测（`merged_heading_body_paragraphs`）：精准捕获 PDF 转 Word 后 `<w:br/>` 软回车合并或同一段落内大字号加粗标题与正文粘连问题。
2. 视觉版式风险预检（`layout_anomalies`）：检测超出页面可用版心宽度的图片（`wp:extent`）、超宽表格（`w:tblW`/`tblGrid`）及缺少“与下段同页”（`keepNext`）导致的标题孤行风险。
"""

from __future__ import annotations

import argparse
import collections
import json
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

W_TRANSITIONAL = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W_STRICT = "http://purl.oclc.org/ooxml/wordprocessingml/main"
M_TRANSITIONAL = "http://schemas.openxmlformats.org/officeDocument/2006/math"
M_STRICT = "http://purl.oclc.org/ooxml/officeDocument/math"
R_TRANSITIONAL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
R_STRICT = "http://purl.oclc.org/ooxml/officeDocument/relationships"
A_TRANSITIONAL = "http://schemas.openxmlformats.org/drawingml/2006/main"
A_STRICT = "http://purl.oclc.org/ooxml/drawingml/main"
WP_TRANSITIONAL = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WP_STRICT = "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing"
O_NS = "urn:schemas-microsoft-com:office:office"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_DOC_REL_TYPES = {
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
}

STRONG_COVER_KEYWORDS = (
    "姓名", "学号", "班级", "学院", "院系", "专业",
    "指导教师", "指导老师", "导师", "实验日期", "实验名称",
    "课程名称", "实验报告", "论文题目", "成绩",
    "记录人", "实验人", "实验者", "同组", "组别",
    "实验室", "实验地点", "提交日期", "填表人", "负责人",
    "报告人", "学校", "学籍",
)

PROP_REVISION_TAGS = (
    "rPrChange", "pPrChange", "tblPrChange", "trPrChange",
    "tcPrChange", "sectPrChange", "tblGridChange", "numberingChange",
)

# 学术文档常见章节标题前缀正则（用于识别伪标题以及 PDF 转 Word 后的标题+正文粘连）
ACADEMIC_HEADING_PREFIX_RE = re.compile(
    r"^(?:"
    r"第[一二三四五六七八九十百\d]+[章节部分篇]\s*\S{1,28}"
    r"|[一二三四五六七八九十]+[、.．]\s*\S{1,28}"
    r"|(?:\d+\.){1,3}\d*\s+\S{1,28}"
    r"|\d+[、.．]\s*\S{1,28}"
    r"|(?:摘\s*要|Abstract|引\s*言|绪\s*论|结\s*论|致\s*谢|参考文献|References|附\s*录)"
    r")$"
)

INLINE_FUSED_HEADING_BODY_RE = re.compile(
    r"^((?:第[一二三四五六七八九十百\d]+[章节部分篇]|[一二三四五六七八九十]+[、.．]|\d+(?:\.\d+){0,2}[、.．\s])\s*[\u4e00-\u9fffA-Za-z0-9（）()\-—]{2,22})"
    r"(?:\s{2,}|\n+)"
    r"(\S.{12,})$",
    re.DOTALL,
)


@dataclass(frozen=True)
class OoxmlNs:
    conformance: str
    w_ns: str
    m_ns: str
    r_ns: str
    a_ns: str
    wp_ns: str
    o_ns: str = O_NS

    def w(self, local: str) -> str:
        return f"{{{self.w_ns}}}{local}"

    def m(self, local: str) -> str:
        return f"{{{self.m_ns}}}{local}"

    def r(self, local: str) -> str:
        return f"{{{self.r_ns}}}{local}"

    def a(self, local: str) -> str:
        return f"{{{self.a_ns}}}{local}"

    def wp(self, local: str) -> str:
        return f"{{{self.wp_ns}}}{local}"

    def o(self, local: str) -> str:
        return f"{{{self.o_ns}}}{local}"


def detect_ooxml_ns(doc_root: ET.Element) -> OoxmlNs:
    """识别 OOXML 命名空间类型（Transitional vs Strict）。"""
    tag = doc_root.tag
    if tag.startswith(f"{{{W_STRICT}}}"):
        return OoxmlNs("strict", W_STRICT, M_STRICT, R_STRICT, A_STRICT, WP_STRICT)
    if tag.startswith(f"{{{W_TRANSITIONAL}}}"):
        return OoxmlNs("transitional", W_TRANSITIONAL, M_TRANSITIONAL, R_TRANSITIONAL, A_TRANSITIONAL, WP_TRANSITIONAL)
    raise ValueError(f"无法识别的 WordprocessingML 根节点命名空间: {tag}")


def w_attr(el: ET.Element | None, name: str, ns: OoxmlNs) -> str | None:
    if el is None:
        return None
    return el.attrib.get(ns.w(name))


def is_ooxml_on(el: ET.Element | None, ns: OoxmlNs) -> bool:
    """判定 OOXML CT_OnOff 布尔开关（无元素 -> False；val=0/false/off -> False）。"""
    if el is None:
        return False
    val = w_attr(el, "val", ns)
    if val is None:
        return True
    return val.strip().lower() not in ("0", "false", "off")


def twips_to_mm(val: str | None) -> float | None:
    if not val:
        return None
    try:
        return round(int(val) * 25.4 / 1440.0, 1)
    except ValueError:
        return None


def parse_xml_part(zf: zipfile.ZipFile, name: str) -> ET.Element | None:
    if name not in zf.namelist():
        return None
    return ET.fromstring(zf.read(name))


def parse_part_rels(zf: zipfile.ZipFile, part_path: str) -> dict[str, dict[str, str]]:
    if not part_path:
        rels_path = "_rels/.rels"
        part_dir = ""
    else:
        part_dir = posixpath.dirname(part_path)
        part_base = posixpath.basename(part_path)
        rels_path = f"{part_dir}/_rels/{part_base}.rels" if part_dir else f"_rels/{part_base}.rels"
    rels_root = parse_xml_part(zf, rels_path)
    if rels_root is None:
        return {}
    out: dict[str, dict[str, str]] = {}
    for rel in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship"):
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target", "")
        mode = rel.attrib.get("TargetMode", "Internal")
        rtype = rel.attrib.get("Type", "")
        if not rid:
            continue
        resolved = target
        if mode != "External":
            resolved = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(part_dir, target))
        out[rid] = {"target": resolved, "mode": mode, "type": rtype}
    return out


def resolve_main_doc_path(zf: zipfile.ZipFile) -> str:
    """严格通过 _rels/.rels 中的 officeDocument 关系解析主文档路径。"""
    root_rels = parse_part_rels(zf, "")
    for info in root_rels.values():
        if info["mode"] != "External" and info["type"] in OFFICE_DOC_REL_TYPES:
            if info["target"] in zf.namelist():
                return info["target"]
            raise ValueError(f"officeDocument 目标部件 '{info['target']}' 在归档包中缺失")
    if "_rels/.rels" in zf.namelist():
        raise ValueError("_rels/.rels 中缺少 officeDocument 主文档关系")
    raise ValueError(".docx 归档包中缺少 _rels/.rels")


def find_rel_target(rels: dict[str, dict[str, str]], suffix: str, fallback: str, names: set[str]) -> str | None:
    for info in rels.values():
        if info["mode"] != "External" and info["type"].endswith(suffix) and info["target"] in names:
            return info["target"]
    return fallback if fallback in names else None


def extract_paragraph_text(p: ET.Element, ns: OoxmlNs) -> str:
    """提取段落可见文本（忽略修订删除块，将软回车转换为换行符）。"""
    parts: list[str] = []
    w_del = ns.w("del")
    w_t = ns.w("t")
    w_tab = ns.w("tab")
    w_br = ns.w("br")
    w_cr = ns.w("cr")

    def walk(el: ET.Element) -> None:
        tag = el.tag
        if tag == w_del:
            return
        if tag == w_t and el.text:
            parts.append(el.text)
            return
        if tag == w_tab:
            parts.append("\t")
            return
        if tag in (w_br, w_cr):
            btype = w_attr(el, "type", ns)
            if btype not in ("page", "column"):
                parts.append("\n")
            return
        for ch in el:
            walk(ch)

    walk(p)
    return "".join(parts)


def parse_styles(styles_root: ET.Element | None, ns: OoxmlNs) -> tuple[dict[str, dict[str, Any]], dict[str, str]]:
    """解析 styles.xml 中的样式属性与 docDefaults 默认字体/字号。"""
    styles: dict[str, dict[str, Any]] = {}
    doc_defaults: dict[str, str] = {}
    if styles_root is None:
        return styles, doc_defaults

    dd = styles_root.find(ns.w("docDefaults"))
    if dd is not None:
        rfonts = dd.find(f".//{ns.w('rFonts')}")
        if rfonts is not None:
            for k in ("eastAsia", "ascii", "hAnsi", "eastAsiaTheme", "asciiTheme"):
                v = w_attr(rfonts, k, ns)
                if v:
                    doc_defaults[k] = v
        sz = dd.find(f".//{ns.w('sz')}")
        if sz is not None and w_attr(sz, "val", ns):
            try:
                doc_defaults["size_pt"] = str(int(w_attr(sz, "val", ns) or "0") / 2.0)
            except ValueError:
                pass

    for st in styles_root.findall(ns.w("style")):
        sid = w_attr(st, "styleId", ns)
        if not sid:
            continue
        name_el = st.find(ns.w("name"))
        based_el = st.find(ns.w("basedOn"))
        outline_el = st.find(f"{ns.w('pPr')}/{ns.w('outlineLvl')}")
        keep_next_el = st.find(f"{ns.w('pPr')}/{ns.w('keepNext')}")
        rfonts = st.find(f"{ns.w('rPr')}/{ns.w('rFonts')}")
        sz_el = st.find(f"{ns.w('rPr')}/{ns.w('sz')}")
        b_el = st.find(f"{ns.w('rPr')}/{ns.w('b')}")
        ind_el = st.find(f"{ns.w('pPr')}/{ns.w('ind')}")
        num_pr = st.find(f"{ns.w('pPr')}/{ns.w('numPr')}")

        size_pt = None
        if sz_el is not None and w_attr(sz_el, "val", ns):
            try:
                size_pt = int(w_attr(sz_el, "val", ns) or "0") / 2.0
            except ValueError:
                pass

        outline_lvl = None
        if outline_el is not None and w_attr(outline_el, "val", ns):
            try:
                outline_lvl = int(w_attr(outline_el, "val", ns) or "9")
            except ValueError:
                pass

        num_id = None
        ilvl = None
        if num_pr is not None:
            num_id_el = num_pr.find(ns.w("numId"))
            ilvl_el = num_pr.find(ns.w("ilvl"))
            num_id = w_attr(num_id_el, "val", ns)
            ilvl = w_attr(ilvl_el, "val", ns) or "0"

        styles[sid] = {
            "id": sid,
            "name": w_attr(name_el, "val", ns) or sid,
            "type": w_attr(st, "type", ns) or "unknown",
            "basedOn": w_attr(based_el, "val", ns),
            "outlineLvl": outline_lvl,
            "keepNext": is_ooxml_on(keep_next_el, ns) if keep_next_el is not None else None,
            "bold": is_ooxml_on(b_el, ns) if b_el is not None else None,
            "eastAsia": w_attr(rfonts, "eastAsia", ns) or w_attr(rfonts, "eastAsiaTheme", ns),
            "ascii": w_attr(rfonts, "ascii", ns) or w_attr(rfonts, "asciiTheme", ns),
            "size_pt": size_pt,
            "firstLineChars": w_attr(ind_el, "firstLineChars", ns),
            "firstLine": w_attr(ind_el, "firstLine", ns),
            "numId": num_id,
            "ilvl": ilvl,
        }

    return styles, doc_defaults


def parse_numbering(numbering_root: ET.Element | None, ns: OoxmlNs) -> dict[str, dict[str, Any]]:
    if numbering_root is None:
        return {}
    abstract_info: dict[str, dict[str, Any]] = {}
    for an in numbering_root.findall(ns.w("abstractNum")):
        aid = w_attr(an, "abstractNumId", ns)
        if not aid:
            continue
        ml_el = an.find(ns.w("multiLevelType"))
        lvls = an.findall(ns.w("lvl"))
        abstract_info[aid] = {
            "multiLevelType": w_attr(ml_el, "val", ns) or "unknown",
            "defined_levels": len(lvls),
        }

    num_map: dict[str, dict[str, Any]] = {}
    for num in numbering_root.findall(ns.w("num")):
        nid = w_attr(num, "numId", ns)
        if not nid:
            continue
        aid_el = num.find(ns.w("abstractNumId"))
        aid = w_attr(aid_el, "val", ns)
        info = abstract_info.get(aid or "", {"multiLevelType": "unknown", "defined_levels": 0})
        num_map[nid] = {
            "abstractNumId": aid,
            "multiLevelType": info["multiLevelType"],
            "defined_levels": info["defined_levels"],
        }
    return num_map


def resolve_style_outline(style_id: str | None, styles: dict[str, dict[str, Any]]) -> int | None:
    seen: set[str] = set()
    cur = style_id
    while cur and cur not in seen:
        seen.add(cur)
        info = styles.get(cur)
        if not info:
            break
        if info["outlineLvl"] is not None:
            return info["outlineLvl"]
        lname = str(info["name"]).lower()
        m = re.match(r"^(?:heading|标题)\s*([1-6])$", lname)
        if m:
            return int(m.group(1)) - 1
        cur = info["basedOn"]
    return None


def resolve_style_keep_next(style_id: str | None, styles: dict[str, dict[str, Any]]) -> bool:
    seen: set[str] = set()
    cur = style_id
    while cur and cur not in seen:
        seen.add(cur)
        info = styles.get(cur)
        if not info:
            break
        if info.get("keepNext") is not None:
            return bool(info["keepNext"])
        cur = info["basedOn"]
    return False


def resolve_style_numbering(style_id: str | None, styles: dict[str, dict[str, Any]]) -> tuple[str | None, str]:
    seen: set[str] = set()
    cur = style_id
    while cur and cur not in seen:
        seen.add(cur)
        info = styles.get(cur)
        if not info:
            break
        if info.get("numId") is not None:
            return info["numId"], info.get("ilvl") or "0"
        cur = info["basedOn"]
    return None, "0"


def classify_field_instruction(instr: str) -> str:
    s = instr.strip()
    if not s:
        return "UNKNOWN"
    first_tok = s.split()[0].strip('"').lstrip("\\").upper()
    if first_tok == "HYPERLINK":
        return "HYPERLINK"
    if first_tok in ("ADDIN", "EN.CITE", "ZOTERO_ITEM", "ZOTERO_BIBL", "NOTEEXPRESS", "MENDELEY"):
        upper = s.upper()
        if "EN.CITE" in upper:
            return "CITATION_ENDNOTE"
        if "ZOTERO" in upper or "CSL_CITATION" in upper:
            return "CITATION_ZOTERO"
        if "NOTEEXPRESS" in upper:
            return "CITATION_NOTEEXPRESS"
        if "MENDELEY" in upper:
            return "CITATION_MENDELEY"
    return first_tok


def scan_fields(root: ET.Element, ns: OoxmlNs) -> collections.Counter[str]:
    counts: collections.Counter[str] = collections.Counter()
    w_del = ns.w("del")
    w_fld_simple = ns.w("fldSimple")
    w_fld_char = ns.w("fldChar")
    w_instr = ns.w("instrText")
    stack: list[list[Any]] = []

    def walk(el: ET.Element) -> None:
        tag = el.tag
        if tag == w_del:
            return
        if tag == w_fld_simple:
            instr = w_attr(el, "instr", ns) or ""
            counts[classify_field_instruction(instr)] += 1
            for ch in el:
                walk(ch)
            return
        if tag == w_fld_char:
            ftype = w_attr(el, "fldCharType", ns)
            if ftype == "begin":
                stack.append([True, []])
            elif ftype == "separate":
                if stack:
                    stack[-1][0] = False
            elif ftype == "end":
                if stack:
                    _, chunks = stack.pop()
                    counts[classify_field_instruction("".join(chunks))] += 1
            return
        if tag == w_instr and el.text:
            if stack and stack[-1][0]:
                stack[-1][1].append(el.text)
            return
        for ch in el:
            walk(ch)

    walk(root)
    for _, chunks in stack:
        counts[classify_field_instruction("".join(chunks))] += 1
    return counts


def count_real_notes(notes_root: ET.Element | None, tag_local: str, ns: OoxmlNs) -> int:
    if notes_root is None:
        return 0
    count = 0
    for note in notes_root.findall(ns.w(tag_local)):
        ntype = w_attr(note, "type", ns)
        if ntype in ("separator", "continuationSeparator", "continuationNotice"):
            continue
        nid = w_attr(note, "id", ns)
        if nid in ("-1", "0") and ntype is not None:
            continue
        count += 1
    return count


def detect_table_header_row_count(rows: list[ET.Element], ns: OoxmlNs) -> int:
    count = 0
    for tr in rows:
        th = tr.find(f"{ns.w('trPr')}/{ns.w('tblHeader')}")
        if is_ooxml_on(th, ns):
            count += 1
        else:
            break
    return count


def inspect_borders(tbl: ET.Element, ns: OoxmlNs, header_rows_marked: int) -> tuple[str, dict[str, str], str | None]:
    """综合表级 tblBorders、行级异常 tblPrEx/tblBorders 与单元格 tcBorders 判定真实边框类型（是否标准三线表）。"""
    tblPr = tbl.find(ns.w("tblPr"))
    tbl_style = None
    borders: dict[str, str] = {}
    if tblPr is not None:
        st_el = tblPr.find(ns.w("tblStyle"))
        tbl_style = w_attr(st_el, "val", ns)
        tb = tblPr.find(ns.w("tblBorders"))
        if tb is not None:
            for edge in ("top", "bottom", "left", "right", "start", "end", "insideH", "insideV"):
                el = tb.find(ns.w(edge))
                if el is not None:
                    val = w_attr(el, "val", ns) or "none"
                    sz = w_attr(el, "sz", ns)
                    borders[edge] = f"{val}({sz})" if (val not in ("none", "nil") and sz) else val

    def is_visible(v: str | None) -> bool:
        return bool(v) and not v.startswith(("none", "nil"))

    rows = tbl.findall(ns.w("tr"))
    eff_header_rows = header_rows_marked if header_rows_marked > 0 else 1
    mid_row_idx = min(eff_header_rows - 1, max(0, len(rows) - 1))

    header_bottom_visible = False
    body_has_vertical = False
    body_has_inside_h = False
    any_cell_visible_border = False
    has_row_ex_visible_border = False

    for r_idx, tr in enumerate(rows):
        ex_tb = tr.find(f"{ns.w('tblPrEx')}/{ns.w('tblBorders')}")
        if ex_tb is not None:
            for edge in ("top", "bottom", "left", "right", "start", "end", "insideH", "insideV"):
                el = ex_tb.find(ns.w(edge))
                val = w_attr(el, "val", ns)
                if val and val not in ("none", "nil"):
                    any_cell_visible_border = True
                    has_row_ex_visible_border = True
                    if edge in ("left", "right", "start", "end", "insideV"):
                        body_has_vertical = True
                    if edge == "insideH" or (r_idx >= eff_header_rows and edge in ("top", "bottom")):
                        body_has_inside_h = True

        for tc in tr.findall(ns.w("tc")):
            tcb = tc.find(f"{ns.w('tcPr')}/{ns.w('tcBorders')}")
            if tcb is None:
                continue
            for edge in ("top", "bottom", "left", "right", "start", "end"):
                el = tcb.find(ns.w(edge))
                val = w_attr(el, "val", ns)
                if val and val not in ("none", "nil"):
                    any_cell_visible_border = True
                    if r_idx == mid_row_idx and edge == "bottom":
                        header_bottom_visible = True
                    if edge in ("left", "right", "start", "end"):
                        body_has_vertical = True
                    if r_idx >= eff_header_rows:
                        if edge == "top" and r_idx > eff_header_rows:
                            body_has_inside_h = True
                        if edge == "bottom" and r_idx < len(rows) - 1:
                            body_has_inside_h = True

    top_v = is_visible(borders.get("top"))
    bot_v = is_visible(borders.get("bottom"))
    left_v = is_visible(borders.get("left")) or is_visible(borders.get("start"))
    right_v = is_visible(borders.get("right")) or is_visible(borders.get("end"))
    inh_v = is_visible(borders.get("insideH"))
    inv_v = is_visible(borders.get("insideV"))

    if top_v and bot_v and not (left_v or right_v or inv_v or body_has_vertical or has_row_ex_visible_border):
        if not inh_v and not body_has_inside_h:
            kind = "three-line" if (header_bottom_visible or len(rows) <= eff_header_rows) else "top-bottom-only"
        else:
            kind = "horizontal-rules"
    elif inv_v or (left_v and right_v) or body_has_vertical:
        kind = "full-grid"
    elif not borders and not any_cell_visible_border:
        if tbl_style and "grid" in tbl_style.lower():
            kind = f"style-inherited({tbl_style})"
        else:
            kind = "borderless"
    else:
        kind = "custom"
    return kind, borders, tbl_style


def compute_table_logical_cols(tbl: ET.Element, rows: list[ET.Element], ns: OoxmlNs) -> int:
    """结合 tblGrid 与每行 gridBefore + sum(gridSpan) + gridAfter 计算真实逻辑网格列数。"""
    grid_cols = len(tbl.findall(f"{ns.w('tblGrid')}/{ns.w('gridCol')}"))
    max_cols = grid_cols
    w_trpr = ns.w("trPr")
    w_gb = ns.w("gridBefore")
    w_ga = ns.w("gridAfter")
    w_tc = ns.w("tc")
    w_tcpr = ns.w("tcPr")
    w_gs = ns.w("gridSpan")

    def safe_int(val: str | None, default: int) -> int:
        if not val:
            return default
        try:
            return max(0, int(val))
        except ValueError:
            return default

    for tr in rows:
        trpr = tr.find(w_trpr)
        row_cols = 0
        if trpr is not None:
            row_cols += safe_int(w_attr(trpr.find(w_gb), "val", ns), 0)
            row_cols += safe_int(w_attr(trpr.find(w_ga), "val", ns), 0)
        for tc in tr.findall(w_tc):
            tcpr = tc.find(w_tcpr)
            span = max(1, safe_int(w_attr(tcpr.find(w_gs), "val", ns), 1)) if tcpr is not None else 1
            row_cols += span
        if row_cols > max_cols:
            max_cols = row_cols
    return max_cols


def _detect_merged_heading_in_paragraph(
    p: ET.Element,
    para_idx: int,
    text: str,
    ns: OoxmlNs,
    default_size_pt: float = 11.0,
) -> dict[str, Any] | None:
    """检测单个段落中是否存在“标题与正文被错误合并为同一段落”的异常（典型见于 pdf2docx 转换产物）。

    支持三类合并特征：
    1. `soft_break_merge`: 段落含 `<w:br/>`/`<w:cr/>`，软回车前为标准学术标题，软回车后为正文句子。
    2. `run_style_jump_merge`: 段落前若干个 Run 为大字号/加粗/黑体标题，紧接着在同一 `<w:p>` 内切换为普通小字号正文长句。
    3. `inline_whitespace_merge`: 单个文本块以章节编号标题开头，间隔双空格后紧接完整正文长句（含句号）。
    """
    stripped = text.strip()
    if not stripped or len(stripped) < 16:
        return None

    # 1. 软回车合并 (<w:br/> 导致 text 中含 \n)
    if "\n" in stripped:
        first_line, rest = stripped.split("\n", 1)
        fl = first_line.strip()
        rst = rest.strip()
        if (
            2 <= len(fl) <= 45
            and len(rst) >= 10
            and not fl.endswith(("。", "；", "！", "？", ":", "："))
            and ACADEMIC_HEADING_PREFIX_RE.match(fl)
        ):
            return {
                "para_index": para_idx,
                "kind": "soft_break_merge",
                "heading_part": fl,
                "body_preview": rst[:60],
            }

    # 2. 同一段落内 Run 字号/加粗跳变合并
    w_r = ns.w("r")
    w_rpr = ns.w("rPr")
    w_t = ns.w("t")
    runs_info: list[tuple[str, bool, float, str]] = []
    for ch in p:
        if ch.tag != w_r:
            continue
        rtxt = "".join(t.text or "" for t in ch.findall(w_t))
        if not rtxt:
            continue
        rpr = ch.find(w_rpr)
        is_b = False
        sz_pt = default_size_pt
        ea_font = ""
        if rpr is not None:
            is_b = is_ooxml_on(rpr.find(ns.w("b")), ns)
            sz_el = rpr.find(ns.w("sz"))
            if sz_el is not None and w_attr(sz_el, "val", ns):
                try:
                    sz_pt = int(w_attr(sz_el, "val", ns) or "0") / 2.0
                except ValueError:
                    pass
            rf = rpr.find(ns.w("rFonts"))
            if rf is not None:
                ea_font = w_attr(rf, "eastAsia", ns) or ""
        is_heading_styled = is_b or ("黑" in ea_font or "hei" in ea_font.lower())
        runs_info.append((rtxt, is_heading_styled, sz_pt, ea_font))

    if len(runs_info) >= 2:
        # 寻找从“标题样式 Run”向“普通正文 Run”的跳变边界
        acc_head = ""
        head_max_sz = runs_info[0][2]
        for split_i in range(1, len(runs_info)):
            prev_txt, prev_emph, prev_sz, _ = runs_info[split_i - 1]
            acc_head += prev_txt
            head_max_sz = max(head_max_sz, prev_sz)
            cur_txt, cur_emph, cur_sz, _ = runs_info[split_i]
            style_dropped = (head_max_sz >= cur_sz + 1.4) or (prev_emph and not cur_emph)
            if style_dropped:
                cand_h = acc_head.strip()
                cand_b = "".join(x[0] for x in runs_info[split_i:]).strip()
                if (
                    2 <= len(cand_h) <= 42
                    and len(cand_b) >= 12
                    and not cand_h.endswith(("。", "；", "！", "？"))
                    and ACADEMIC_HEADING_PREFIX_RE.match(cand_h)
                ):
                    return {
                        "para_index": para_idx,
                        "kind": "run_style_jump_merge",
                        "heading_part": cand_h,
                        "body_preview": cand_b[:60],
                    }

    # 3. 单行双空格粘连且后半段含完整句号
    m_in = INLINE_FUSED_HEADING_BODY_RE.match(stripped)
    if m_in and ("。" in m_in.group(2) or "；" in m_in.group(2)):
        cand_h = m_in.group(1).strip()
        cand_b = m_in.group(2).strip()
        if ACADEMIC_HEADING_PREFIX_RE.match(cand_h):
            return {
                "para_index": para_idx,
                "kind": "inline_whitespace_merge",
                "heading_part": cand_h,
                "body_preview": cand_b[:60],
            }
    return None


def analyze_docx(path: Path, max_headings: int = 60, max_tables: int = 30) -> dict[str, Any]:
    """一键解析 .docx 结构、受保护学术元素、排版异常与推荐路由。"""
    if not path.exists():
        raise FileNotFoundError(f"文件不存在: {path}")
    if not zipfile.is_zipfile(path):
        raise ValueError(f"不是合法的 .docx ZIP 归档包: {path}")

    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        main_doc_path = resolve_main_doc_path(zf)
        doc_root = parse_xml_part(zf, main_doc_path)
        if doc_root is None:
            raise ValueError(f"归档包中缺少主文档部件 {main_doc_path}")

        ns = detect_ooxml_ns(doc_root)
        doc_rels = parse_part_rels(zf, main_doc_path)
        styles_path = find_rel_target(doc_rels, "/styles", "word/styles.xml", names)
        settings_path = find_rel_target(doc_rels, "/settings", "word/settings.xml", names)
        numbering_path = find_rel_target(doc_rels, "/numbering", "word/numbering.xml", names)
        footnotes_path = find_rel_target(doc_rels, "/footnotes", "word/footnotes.xml", names)
        endnotes_path = find_rel_target(doc_rels, "/endnotes", "word/endnotes.xml", names)
        comments_path = find_rel_target(doc_rels, "/comments", "word/comments.xml", names)

        styles_root = parse_xml_part(zf, styles_path) if styles_path else None
        settings_root = parse_xml_part(zf, settings_path) if settings_path else None
        numbering_root = parse_xml_part(zf, numbering_path) if numbering_path else None
        footnotes_root = parse_xml_part(zf, footnotes_path) if footnotes_path else None
        endnotes_root = parse_xml_part(zf, endnotes_path) if endnotes_path else None
        comments_root = parse_xml_part(zf, comments_path) if comments_path else None

        styles, doc_defaults = parse_styles(styles_root, ns)
        numbering_defs = parse_numbering(numbering_root, ns)
        default_sz_pt = float(doc_defaults.get("size_pt") or 10.5)

        track_revisions_enabled = (
            is_ooxml_on(settings_root.find(ns.w("trackRevisions")), ns)
            if settings_root is not None
            else False
        )
        doc_protection_el = settings_root.find(ns.w("documentProtection")) if settings_root is not None else None
        document_protected = (
            is_ooxml_on(doc_protection_el, ns)
            if doc_protection_el is not None and w_attr(doc_protection_el, "enforcement", ns) not in ("0", "false", "off")
            else False
        )

        body = doc_root.find(ns.w("body"))
        if body is None:
            raise ValueError(f"{main_doc_path} 中缺少 w:body 节点")

        body_paragraphs = body.findall(ns.w("p"))
        all_paragraphs = list(doc_root.iter(ns.w("p")))

        # 解析分节与活动页眉页脚
        sect_prs: list[ET.Element] = []
        for p in body_paragraphs:
            sp = p.find(f"{ns.w('pPr')}/{ns.w('sectPr')}")
            if sp is not None:
                sect_prs.append(sp)
        final_sp = body.find(ns.w("sectPr"))
        if final_sp is not None:
            sect_prs.append(final_sp)

        active_hdr_set: set[str] = set()
        active_ftr_set: set[str] = set()
        for sp in sect_prs:
            for href in sp.findall(ns.w("headerReference")):
                rid = href.attrib.get(ns.r("id"))
                if rid and rid in doc_rels and doc_rels[rid]["mode"] != "External":
                    tgt = doc_rels[rid]["target"]
                    if tgt in names:
                        active_hdr_set.add(tgt)
            for fref in sp.findall(ns.w("footerReference")):
                rid = fref.attrib.get(ns.r("id"))
                if rid and rid in doc_rels and doc_rels[rid]["mode"] != "External":
                    tgt = doc_rels[rid]["target"]
                    if tgt in names:
                        active_ftr_set.add(tgt)

        if active_hdr_set or active_ftr_set or doc_rels:
            header_parts = sorted(active_hdr_set)
            footer_parts = sorted(active_ftr_set)
        else:
            header_parts = sorted(n for n in names if re.match(r"^word/header\d+\.xml$", n))
            footer_parts = sorted(n for n in names if re.match(r"^word/footer\d+\.xml$", n))

        # 统计受保护元素
        all_omath = list(doc_root.iter(ns.m("oMath")))
        display_omath_paras = list(doc_root.iter(ns.m("oMathPara")))
        omath_in_para = sum(len(list(mp.iter(ns.m("oMath")))) for mp in display_omath_paras)
        inline_omath = max(0, len(all_omath) - omath_in_para)

        ole_objects = list(doc_root.iter(ns.w("object")))
        ole_prog_ids = collections.Counter(
            el.attrib.get("ProgID", "Unknown") for el in doc_root.iter(ns.o("OLEObject"))
        )
        drawings = len(list(doc_root.iter(ns.w("drawing")))) + len(list(doc_root.iter(ns.w("pict"))))

        tracked_ins = len(list(doc_root.iter(ns.w("ins"))))
        tracked_del = len(list(doc_root.iter(ns.w("del"))))
        tracked_moves = len(list(doc_root.iter(ns.w("moveFrom")))) + len(list(doc_root.iter(ns.w("moveTo"))))
        tracked_prop_changes = sum(len(list(doc_root.iter(ns.w(tag_local)))) for tag_local in PROP_REVISION_TAGS)

        hyperlinks = len(list(doc_root.iter(ns.w("hyperlink"))))
        bookmarks = sum(
            1 for bm in doc_root.iter(ns.w("bookmarkStart"))
            if not (w_attr(bm, "name", ns) or "").startswith("_GoBack")
        )

        footnotes_count = count_real_notes(footnotes_root, "footnote", ns)
        endnotes_count = count_real_notes(endnotes_root, "endnote", ns)
        comments_count = len(comments_root.findall(ns.w("comment"))) if comments_root is not None else 0

        field_counts = scan_fields(doc_root, ns)
        note_field_counts: collections.Counter[str] = collections.Counter()
        for notes_root in (footnotes_root, endnotes_root):
            if notes_root is not None:
                note_field_counts.update(scan_fields(notes_root, ns))
                tracked_ins += len(list(notes_root.iter(ns.w("ins"))))
                tracked_del += len(list(notes_root.iter(ns.w("del"))))
                tracked_moves += len(list(notes_root.iter(ns.w("moveFrom")))) + len(list(notes_root.iter(ns.w("moveTo"))))
                tracked_prop_changes += sum(len(list(notes_root.iter(ns.w(t)))) for t in PROP_REVISION_TAGS)

        hf_field_counts: collections.Counter[str] = collections.Counter()
        for hf_name in header_parts + footer_parts:
            hf_root = parse_xml_part(zf, hf_name)
            if hf_root is not None:
                hf_field_counts.update(scan_fields(hf_root, ns))
                tracked_ins += len(list(hf_root.iter(ns.w("ins"))))
                tracked_del += len(list(hf_root.iter(ns.w("del"))))
                tracked_moves += len(list(hf_root.iter(ns.w("moveFrom")))) + len(list(hf_root.iter(ns.w("moveTo"))))
                tracked_prop_changes += sum(len(list(hf_root.iter(ns.w(t)))) for t in PROP_REVISION_TAGS)
        tracked_changes_total = tracked_ins + tracked_del + tracked_moves + tracked_prop_changes

        # 分节页面尺寸与版心可用宽度计算
        sections_info: list[dict[str, Any]] = []
        usable_widths_mm: list[float] = []
        for s_idx, sp in enumerate(sect_prs, start=1):
            pgSz = sp.find(ns.w("pgSz"))
            pgMar = sp.find(ns.w("pgMar"))
            pgNum = sp.find(ns.w("pgNumType"))
            titlePg = is_ooxml_on(sp.find(ns.w("titlePg")), ns)
            hdr_refs = [w_attr(h, "type", ns) or "default" for h in sp.findall(ns.w("headerReference"))]
            ftr_refs = [w_attr(f, "type", ns) or "default" for f in sp.findall(ns.w("footerReference"))]
            w_mm = twips_to_mm(w_attr(pgSz, "w", ns)) or 210.0
            h_mm = twips_to_mm(w_attr(pgSz, "h", ns)) or 297.0
            m_left = twips_to_mm(w_attr(pgMar, "left", ns)) or 25.4
            m_right = twips_to_mm(w_attr(pgMar, "right", ns)) or 25.4
            m_gutter = twips_to_mm(w_attr(pgMar, "gutter", ns)) or 0.0
            usable_mm = max(40.0, round(w_mm - m_left - m_right - m_gutter, 1))
            usable_widths_mm.append(usable_mm)
            sections_info.append({
                "section": s_idx,
                "width_mm": w_mm,
                "height_mm": h_mm,
                "usable_width_mm": usable_mm,
                "orient": w_attr(pgSz, "orient", ns) or "portrait",
                "margins_mm": {
                    "top": twips_to_mm(w_attr(pgMar, "top", ns)),
                    "bottom": twips_to_mm(w_attr(pgMar, "bottom", ns)),
                    "left": m_left,
                    "right": m_right,
                    "gutter": m_gutter,
                },
                "different_first_page": titlePg,
                "page_num_fmt": w_attr(pgNum, "fmt", ns),
                "page_num_start": w_attr(pgNum, "start", ns),
                "headers": hdr_refs,
                "footers": ftr_refs,
            })

        min_usable_mm = min(usable_widths_mm) if usable_widths_mm else 158.0

        style_usage: collections.Counter[str] = collections.Counter()
        ea_fonts: collections.Counter[str] = collections.Counter()
        ascii_fonts: collections.Counter[str] = collections.Counter()
        headings: list[dict[str, Any]] = []
        headings_missing_keep_next: list[dict[str, Any]] = []
        merged_heading_body_paras: list[dict[str, Any]] = []
        pseudo_headings: list[dict[str, Any]] = []

        leading_space_paras = 0
        consecutive_empty_runs = 0
        empty_body_paras = 0
        section_break_paras = 0
        prev_empty = False
        direct_font_runs = 0
        total_runs = 0
        has_list_numpr = 0

        used_num_levels: dict[str, set[str]] = collections.defaultdict(set)
        heading_num_ids: set[str] = set()

        for p in all_paragraphs:
            pPr_all = p.find(ns.w("pPr"))
            pStyle_all = pPr_all.find(ns.w("pStyle")) if pPr_all is not None else None
            sid_all = w_attr(pStyle_all, "val", ns) or "Normal"
            if pPr_all is not None and pPr_all.find(ns.w("numPr")) is not None:
                has_list_numpr += 1
                npr_all = pPr_all.find(ns.w("numPr"))
                nid_el_all = npr_all.find(ns.w("numId")) if npr_all is not None else None
                ilvl_el_all = npr_all.find(ns.w("ilvl")) if npr_all is not None else None
                eff_nid_all = w_attr(nid_el_all, "val", ns)
                eff_ilvl_all = w_attr(ilvl_el_all, "val", ns) or "0"
            else:
                eff_nid_all, eff_ilvl_all = resolve_style_numbering(sid_all, styles)
            if eff_nid_all and eff_nid_all != "0":
                used_num_levels[eff_nid_all].add(eff_ilvl_all)

        for idx, p in enumerate(body_paragraphs):
            text = extract_paragraph_text(p, ns)
            stripped = text.strip()
            pPr = p.find(ns.w("pPr"))
            pStyle_el = pPr.find(ns.w("pStyle")) if pPr is not None else None
            sid = w_attr(pStyle_el, "val", ns) or "Normal"
            style_usage[sid] += 1

            has_sect_pr = pPr is not None and pPr.find(ns.w("sectPr")) is not None
            if has_sect_pr:
                section_break_paras += 1

            eff_num_id = None
            if pPr is not None and pPr.find(ns.w("numPr")) is not None:
                num_pr = pPr.find(ns.w("numPr"))
                nid_el = num_pr.find(ns.w("numId")) if num_pr is not None else None
                eff_num_id = w_attr(nid_el, "val", ns)
            else:
                eff_num_id, _ = resolve_style_numbering(sid, styles)

            if not stripped:
                has_page_break_before = pPr is not None and is_ooxml_on(pPr.find(ns.w("pageBreakBefore")), ns)
                has_non_text = (
                    has_sect_pr
                    or has_page_break_before
                    or any(
                        p.find(f".//{tag}") is not None
                        for tag in (
                            ns.w("drawing"), ns.w("pict"), ns.w("object"),
                            ns.m("oMath"), ns.w("br"), ns.w("fldChar"), ns.w("fldSimple"),
                        )
                    )
                )
                if not has_non_text:
                    empty_body_paras += 1
                    if prev_empty:
                        consecutive_empty_runs += 1
                    prev_empty = True
                else:
                    prev_empty = False
            else:
                prev_empty = False
                if text.startswith(("  ", "\u3000")):
                    leading_space_paras += 1

                # 检测标题与正文错误合并
                merged_hit = _detect_merged_heading_in_paragraph(p, idx, text, ns, default_size_pt=default_sz_pt)
                if merged_hit is not None:
                    merged_heading_body_paras.append(merged_hit)

                # 解析真实大纲级别（直接设置的 outlineLvl=9 优先于样式继承）
                direct_out_lvl_set = False
                out_lvl = None
                if pPr is not None:
                    ol_el = pPr.find(ns.w("outlineLvl"))
                    if ol_el is not None and w_attr(ol_el, "val", ns) is not None:
                        try:
                            out_lvl = int(w_attr(ol_el, "val", ns) or "9")
                            direct_out_lvl_set = True
                        except ValueError:
                            pass
                if not direct_out_lvl_set:
                    out_lvl = resolve_style_outline(sid, styles)

                if out_lvl is not None and 0 <= out_lvl <= 5:
                    if eff_num_id and eff_num_id != "0":
                        heading_num_ids.add(eff_num_id)
                    # 检查标题是否配置了 keepNext（防标题孤行）
                    kn_el = pPr.find(ns.w("keepNext")) if pPr is not None else None
                    has_kn = is_ooxml_on(kn_el, ns) if kn_el is not None else resolve_style_keep_next(sid, styles)
                    if not has_kn and len(headings_missing_keep_next) < 30:
                        headings_missing_keep_next.append({"para_index": idx, "level": out_lvl + 1, "text": stripped[:60]})
                    if len(headings) < max_headings:
                        sname = styles.get(sid, {}).get("name", sid)
                        headings.append({
                            "para_index": idx,
                            "level": out_lvl + 1,
                            "style": f"{sid} ({sname})" if sname != sid else sid,
                            "keep_next": has_kn,
                            "text": stripped[:80],
                        })
                elif merged_hit is None and len(stripped) <= 45 and "\n" not in stripped and ACADEMIC_HEADING_PREFIX_RE.match(stripped):
                    if not stripped.endswith(("。", "；", "！", "？")) and len(pseudo_headings) < 30:
                        pseudo_headings.append({"para_index": idx, "style": sid, "text": stripped})

        # 检测超宽图片（wp:extent cx 单位为 EMU，1 mm = 36000 EMU）
        oversized_drawings: list[dict[str, Any]] = []
        for d_idx, ext_el in enumerate(doc_root.iter(ns.wp("extent")), start=1):
            cx_str = ext_el.attrib.get("cx")
            if cx_str and cx_str.isdigit():
                w_img_mm = round(int(cx_str) / 36000.0, 1)
                if w_img_mm > min_usable_mm + 2.0:
                    oversized_drawings.append({
                        "drawing_index": d_idx,
                        "width_mm": w_img_mm,
                        "max_usable_mm": min_usable_mm,
                    })

        multilevel_num_ids_used: list[dict[str, Any]] = []
        for nid, lvls in used_num_levels.items():
            ndef = numbering_defs.get(nid, {})
            ml_type = ndef.get("multiLevelType", "unknown")
            is_complex = (len(lvls) >= 2) or (
                nid in heading_num_ids and ml_type in ("multilevel", "hybridMultilevel")
            )
            if is_complex:
                multilevel_num_ids_used.append({
                    "numId": nid,
                    "multiLevelType": ml_type,
                    "used_levels": sorted(lvls),
                    "attached_to_headings": nid in heading_num_ids,
                })

        for r in doc_root.iter(ns.w("r")):
            total_runs += 1
            rfonts = r.find(f"{ns.w('rPr')}/{ns.w('rFonts')}")
            if rfonts is not None:
                direct_font_runs += 1
                ea = w_attr(rfonts, "eastAsia", ns) or w_attr(rfonts, "eastAsiaTheme", ns)
                asc = w_attr(rfonts, "ascii", ns) or w_attr(rfonts, "hAnsi", ns) or w_attr(rfonts, "asciiTheme", ns)
                if ea:
                    ea_fonts[ea] += 1
                if asc:
                    ascii_fonts[asc] += 1

        top_tables = body.findall(ns.w("tbl"))
        all_tables = list(doc_root.iter(ns.w("tbl")))
        total_table_cells = len(list(doc_root.iter(ns.w("tc"))))
        tables_summary: list[dict[str, Any]] = []
        oversized_tables: list[dict[str, Any]] = []

        body_children = list(body)
        body_pos_by_id = {id(el): i for i, el in enumerate(body_children)}
        first_heading_body_pos = (
            body_pos_by_id.get(id(body_paragraphs[headings[0]["para_index"]]), -1)
            if headings
            else -1
        )

        for t_idx, tbl in enumerate(top_tables[:max_tables], start=1):
            rows = tbl.findall(ns.w("tr"))
            max_cols = compute_table_logical_cols(tbl, rows, ns)
            header_rows_marked = detect_table_header_row_count(rows, ns)
            border_kind, _, tbl_style = inspect_borders(tbl, ns, header_rows_marked)
            cant_split_rows = sum(
                1 for tr in rows if is_ooxml_on(tr.find(f"{ns.w('trPr')}/{ns.w('cantSplit')}"), ns)
            )
            tbl_omath = len(list(tbl.iter(ns.m("oMath")))) + len(list(tbl.iter(ns.w("object"))))
            tbl_drawings = len(list(tbl.iter(ns.w("drawing")))) + len(list(tbl.iter(ns.w("pict"))))

            # 检查表格固定宽度是否超出页边距版心
            tbl_w_mm: float | None = None
            tbl_w_el = tbl.find(f"{ns.w('tblPr')}/{ns.w('tblW')}")
            if tbl_w_el is not None and (w_attr(tbl_w_el, "type", ns) or "dxa") == "dxa":
                tbl_w_mm = twips_to_mm(w_attr(tbl_w_el, "w", ns))
            if tbl_w_mm is None:
                gcols = [twips_to_mm(w_attr(gc, "w", ns)) or 0.0 for gc in tbl.findall(f"{ns.w('tblGrid')}/{ns.w('gridCol')}")]
                if gcols and sum(gcols) > 0:
                    tbl_w_mm = round(sum(gcols), 1)
            if tbl_w_mm is not None and tbl_w_mm > min_usable_mm + 3.0:
                oversized_tables.append({
                    "table_index": t_idx,
                    "width_mm": tbl_w_mm,
                    "max_usable_mm": min_usable_mm,
                })

            preview_cells: list[str] = []
            if rows:
                for tc in rows[0].findall(ns.w("tc"))[:5]:
                    c_txt = " ".join(extract_paragraph_text(p, ns).strip() for p in tc.findall(ns.w("p"))).strip()
                    preview_cells.append(c_txt[:24])
            all_cell_texts = [extract_paragraph_text(p, ns).strip() for p in tbl.iter(ns.w("p"))]
            full_tbl_text = " ".join(all_cell_texts)
            cover_kw_hits = [kw for kw in STRONG_COVER_KEYWORDS if kw in full_tbl_text]
            tbl_pos = body_pos_by_id.get(id(tbl), 9999)
            near_front = (
                (first_heading_body_pos != -1 and tbl_pos < first_heading_body_pos)
                or (first_heading_body_pos == -1 and tbl_pos < 10)
            )

            role_hint = "data-table"
            if len(rows) <= 2 and max_cols <= 3 and tbl_omath > 0:
                role_hint = "LIKELY_EQUATION_LAYOUT (advisory: verify before styling)"
            elif near_front and (
                len(cover_kw_hits) >= 2
                or (
                    len(cover_kw_hits) >= 1
                    and first_heading_body_pos != -1
                    and tbl_pos < first_heading_body_pos
                    and len(rows) <= 8
                    and max_cols in (2, 4)
                )
            ):
                role_hint = f"LIKELY_COVER_OR_FORM_TABLE (advisory, hits={cover_kw_hits[:4]}: verify before styling)"
            elif tbl_drawings >= max(1, len(rows)) and len(full_tbl_text.strip()) < 120:
                role_hint = "LIKELY_FIGURE_LAYOUT (advisory: verify before styling)"
            elif len(rows) == 1 and max_cols == 1:
                role_hint = "SINGLE_CELL_BOX (advisory: verify before styling)"

            tables_summary.append({
                "index": t_idx,
                "rows": len(rows),
                "cols": max_cols,
                "width_mm": tbl_w_mm,
                "border_kind": border_kind,
                "tbl_style": tbl_style,
                "header_rows_marked": header_rows_marked,
                "cantSplit_rows": f"{cant_split_rows}/{len(rows)}",
                "equations_or_ole": tbl_omath,
                "drawings": tbl_drawings,
                "role_hint": role_hint,
                "row0_preview": preview_cells,
            })

        combined_doc_note_fields = field_counts + note_field_counts
        citation_fields_total = sum(v for k, v in combined_doc_note_fields.items() if k.startswith("CITATION_"))
        note_citation_fields = sum(v for k, v in note_field_counts.items() if k.startswith("CITATION_"))
        toc_or_ref_fields = sum(
            combined_doc_note_fields.get(k, 0) for k in ("TOC", "REF", "PAGEREF", "NOTEREF", "SEQ", "STYLEREF", "FILENAME")
        )
        route_reasons: list[str] = []

        if ns.conformance == "strict":
            route = "Path B (Word COM primary) or ConvertToTransitional copy first"
            route_reasons.append(
                "检测到 Strict OOXML (.docx) — python-docx 无法直接打开；请先用 word_com_ops.ps1 -Action ConvertToTransitional 转换副本或直接走 Word 原生模式。"
            )
        elif track_revisions_enabled or tracked_changes_total > 0 or document_protected:
            route = "Path B (Word COM / VBA primary)"
            if track_revisions_enabled:
                route_reasons.append("已开启修订模式 (w:trackRevisions)")
            if tracked_changes_total > 0:
                route_reasons.append(
                    f"包含修订记录 (ins={tracked_ins}, del={tracked_del}, moves={tracked_moves}, propChanges={tracked_prop_changes})"
                )
            if document_protected:
                route_reasons.append("文档启用了编辑保护 (w:documentProtection)")
        elif citation_fields_total >= 5 or bool(multilevel_num_ids_used):
            route = "Path B (Word COM / VBA primary)"
            if citation_fields_total >= 5:
                where_hint = f"（含脚注/尾注中 {note_citation_fields} 处）" if note_citation_fields else ""
                route_reasons.append(f"包含密集文献管理域 ({citation_fields_total} 处 Zotero/EndNote/NoteExpress/Mendeley{where_hint})")
            if multilevel_num_ids_used:
                route_reasons.append(f"启用了多级自动编号 ({len(multilevel_num_ids_used)} 组编号定义)")
        elif citation_fields_total > 0 or toc_or_ref_fields > 0 or len(sections_info) > 1 or bool(hf_field_counts):
            route = "Path A (python-docx / format_docx.py) + Word COM post-process (UpdateFields)"
            if citation_fields_total > 0:
                where_hint = f"（含脚注/尾注中 {note_citation_fields} 处）" if note_citation_fields else ""
                route_reasons.append(f"包含文献引用域 ({citation_fields_total} 处{where_hint}) — 保持域结构完整并用 Word 刷新")
            if toc_or_ref_fields > 0:
                route_reasons.append(f"包含目录/交叉引用/题注域 ({toc_or_ref_fields} 处)，排版后需原生 Word 刷新")
            if len(sections_info) > 1:
                route_reasons.append(f"多节文档 ({len(sections_info)} 节)，注意保护分节符空段")
            if hf_field_counts:
                route_reasons.append(f"页眉/页脚包含动态域 ({dict(hf_field_counts)})")
        else:
            route = "Path A (python-docx / format_docx.py single pass)"
            route_reasons.append("单节 Transitional .docx，无修订、多级自动编号或复杂目录域，可直接单次快速排版")

        if merged_heading_body_paras:
            route_reasons.append(
                f"检测到 {len(merged_heading_body_paras)} 处“标题与正文错误合并为同一段落”，排版前应执行自动拆分修复 (`format_docx.py --repair-pdf-artifacts`)"
            )
        if all_omath or ole_objects:
            route_reasons.append(f"保护公式/OLE 对象：{len(all_omath)} 个 OMML + {len(ole_objects)} 个 OLE（严禁直接赋值 paragraph.text）")
        if citation_fields_total > 0:
            route_reasons.append(f"保护文献引用域 ({citation_fields_total} 处)：严禁覆盖段落文本")

        used_styles = []
        for sid, cnt in style_usage.most_common():
            info = styles.get(sid, {})
            used_styles.append({
                "style_id": sid,
                "name": info.get("name", sid),
                "count": cnt,
                "eastAsia": info.get("eastAsia"),
                "ascii": info.get("ascii"),
                "size_pt": info.get("size_pt"),
                "firstLineChars": info.get("firstLineChars"),
            })

        return {
            "status": "PASS",
            "file": str(path.resolve()),
            "size_kb": round(path.stat().st_size / 1024.0, 1),
            "ooxml_conformance": ns.conformance,
            "recommended_route": route,
            "route_reasons": route_reasons,
            "counts": {
                "body_paragraphs": len(body_paragraphs),
                "all_paragraphs": len(all_paragraphs),
                "empty_body_paragraphs": empty_body_paras,
                "consecutive_empty_spacers": consecutive_empty_runs,
                "section_break_paragraphs": section_break_paras,
                "leading_space_pseudo_indents": leading_space_paras,
                "list_paragraphs_numPr": has_list_numpr,
                "top_level_tables": len(top_tables),
                "total_tables_including_nested": len(all_tables),
                "total_table_cells": total_table_cells,
                "sections": len(sections_info),
                "headers_xml": len(header_parts),
                "footers_xml": len(footer_parts),
            },
            "layout_anomalies": {
                "merged_heading_body_paragraphs": merged_heading_body_paras,
                "pseudo_headings_without_outline": pseudo_headings,
                "headings_missing_keep_next": headings_missing_keep_next,
                "oversized_drawings": oversized_drawings,
                "oversized_tables": oversized_tables,
            },
            "protected_elements": {
                "omml_display_equations": len(display_omath_paras),
                "omml_inline_equations": inline_omath,
                "omml_total_nodes": len(all_omath),
                "ole_objects": len(ole_objects),
                "ole_prog_ids": dict(ole_prog_ids),
                "drawings_and_images": drawings,
                "footnotes": footnotes_count,
                "endnotes": endnotes_count,
                "comments": comments_count,
                "track_revisions_enabled": track_revisions_enabled,
                "document_protected": document_protected,
                "tracked_insertions": tracked_ins,
                "tracked_deletions": tracked_del,
                "tracked_moves": tracked_moves,
                "tracked_property_changes": tracked_prop_changes,
                "hyperlinks": hyperlinks,
                "bookmarks": bookmarks,
                "body_fields": dict(field_counts),
                "note_fields": dict(note_field_counts),
                "header_footer_fields": dict(hf_field_counts),
                "active_multilevel_numbering": multilevel_num_ids_used,
            },
            "doc_defaults": doc_defaults,
            "used_styles": used_styles,
            "direct_run_fonts": {
                "direct_font_runs": direct_font_runs,
                "total_runs": total_runs,
                "top_eastAsia": dict(ea_fonts.most_common(10)),
                "top_ascii_hAnsi": dict(ascii_fonts.most_common(10)),
            },
            "sections": sections_info,
            "headings_outline": headings,
            "tables": tables_summary,
        }


def render_markdown(data: dict[str, Any]) -> str:
    lines: list[str] = []
    lines.append(
        f"# DOCX Structural Inspection: `{Path(data['file']).name}` "
        f"({data['size_kb']} KB, OOXML={data['ooxml_conformance']})"
    )
    lines.append("")
    lines.append(f"**Recommended Route**: `{data['recommended_route']}`")
    for r in data["route_reasons"]:
        lines.append(f"- {r}")

    c = data["counts"]
    la = data["layout_anomalies"]
    lines.append("")
    lines.append("## 1. Overview & Formatting Anomalies")
    lines.append(
        f"- Paragraphs: body={c['body_paragraphs']} (all={c['all_paragraphs']}), "
        f"empty={c['empty_body_paragraphs']}, consecutive_empty={c['consecutive_empty_spacers']}, "
        f"section_break_paras={c['section_break_paragraphs']} (DO NOT DELETE), "
        f"leading_space_indents={c['leading_space_pseudo_indents']}, list_numPr={c['list_paragraphs_numPr']}"
    )
    lines.append(
        f"- Tables: top_level={c['top_level_tables']} (total_with_nested={c['total_tables_including_nested']}, "
        f"cells={c['total_table_cells']}) | Sections: {c['sections']} | Headers: {c['headers_xml']}, Footers: {c['footers_xml']}"
    )
    lines.append(
        f"- Layout Anomalies: merged_heading_body={len(la['merged_heading_body_paragraphs'])}, "
        f"pseudo_headings={len(la['pseudo_headings_without_outline'])}, "
        f"headings_missing_keepNext={len(la['headings_missing_keep_next'])}, "
        f"oversized_drawings={len(la['oversized_drawings'])}, oversized_tables={len(la['oversized_tables'])}"
    )

    p = data["protected_elements"]
    lines.append("")
    lines.append("## 2. Protected Elements (DO NOT DESTROY)")
    lines.append(
        f"- Equations: OMML total={p['omml_total_nodes']} "
        f"(display={p['omml_display_equations']}, inline={p['omml_inline_equations']}), "
        f"OLE/MathType={p['ole_objects']} {p['ole_prog_ids'] or ''}"
    )
    lines.append(
        f"- Media & Notes: drawings/images={p['drawings_and_images']}, "
        f"footnotes={p['footnotes']}, endnotes={p['endnotes']}, comments={p['comments']}"
    )
    lines.append(
        f"- Revisions: trackRevisions={p['track_revisions_enabled']}, protected={p['document_protected']}, "
        f"ins={p['tracked_insertions']}, del={p['tracked_deletions']}, "
        f"moves={p['tracked_moves']}, propChanges={p['tracked_property_changes']}"
    )
    lines.append(f"- Hyperlinks={p['hyperlinks']}, Bookmarks={p['bookmarks']}")
    lines.append(f"- Body fields: {p['body_fields'] or 'none'}")
    lines.append(f"- Footnote/Endnote fields: {p['note_fields'] or 'none'}")
    lines.append(f"- Header/Footer fields: {p['header_footer_fields'] or 'none'}")
    if p["active_multilevel_numbering"]:
        lines.append(f"- Active multi-level numbering: {p['active_multilevel_numbering']}")

    lines.append("")
    lines.append("## 3. Styles & Fonts")
    lines.append(f"- Doc defaults: {data['doc_defaults'] or 'none'}")
    dr = data["direct_run_fonts"]
    lines.append(
        f"- Direct run font overrides: {dr['direct_font_runs']}/{dr['total_runs']} runs | "
        f"eastAsia={dr['top_eastAsia'] or 'none'} | ascii/hAnsi={dr['top_ascii_hAnsi'] or 'none'}"
    )
    lines.append("")
    lines.append("| Style ID | Name | Paras | eastAsia | ascii | Size(pt) | firstLineChars |")
    lines.append("| :--- | :--- | ---: | :--- | :--- | ---: | ---: |")
    for st in data["used_styles"][:20]:
        lines.append(
            f"| `{st['style_id']}` | {st['name']} | {st['count']} | "
            f"{st['eastAsia'] or '-'} | {st['ascii'] or '-'} | "
            f"{st['size_pt'] or '-'} | {st['firstLineChars'] or '-'} |"
        )

    lines.append("")
    lines.append("## 4. Sections & Page Setup")
    for s in data["sections"]:
        m = s["margins_mm"]
        lines.append(
            f"- Section {s['section']}: {s['width_mm']}x{s['height_mm']} mm ({s['orient']}, usable={s['usable_width_mm']} mm), "
            f"margins(T/B/L/R/G)={m['top']}/{m['bottom']}/{m['left']}/{m['right']}/{m['gutter']} mm, "
            f"diffFirst={s['different_first_page']}, pgNum={s['page_num_fmt'] or 'inherit'}(start={s['page_num_start'] or 'cont'}), "
            f"hdr={s['headers'] or 'none'}, ftr={s['footers'] or 'none'}"
        )

    lines.append("")
    lines.append(f"## 5. Heading Outline ({len(data['headings_outline'])} shown)")
    if not data["headings_outline"]:
        lines.append("- No Heading styles / outlineLvl detected (headings may be manually bolded Normal paragraphs).")
    else:
        for h in data["headings_outline"]:
            indent = "  " * (h["level"] - 1)
            lines.append(f"{indent}- [p{h['para_index']}] H{h['level']} `{h['style']}`: {h['text']}")

    lines.append("")
    lines.append(f"## 6. Top-Level Tables ({len(data['tables'])} shown)")
    if not data["tables"]:
        lines.append("- None")
    else:
        for t in data["tables"]:
            lines.append(
                f"- Table {t['index']}: {t['rows']}x{t['cols']}, borders=`{t['border_kind']}`, "
                f"header_rows_marked={t['header_rows_marked']}, cantSplit={t['cantSplit_rows']}, "
                f"role_hint=`{t['role_hint']}`, row0={t['row0_preview']}"
            )
    return "\n".join(lines)


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(
        description="零依赖 Word (.docx) 学术文档结构与排版异常分析器"
    )
    parser.add_argument("input_docx", type=Path, help="输入 .docx 文件路径")
    parser.add_argument(
        "--format",
        choices=("markdown", "json"),
        default="markdown",
        help="输出格式 (默认: markdown)",
    )
    parser.add_argument("--max-headings", type=int, default=60, help="最多列出标题数")
    parser.add_argument("--max-tables", type=int, default=30, help="最多列出表格数")
    args = parser.parse_args()

    try:
        report = analyze_docx(args.input_docx, max_headings=args.max_headings, max_tables=args.max_tables)
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    if args.format == "json":
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(render_markdown(report))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
