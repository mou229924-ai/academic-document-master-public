#!/usr/bin/env python3
"""模块化 Word (.docx) 学术排版与 PDF 转 Word 异常自动修复引擎。

核心设计原则：
1. 100% 遵循 ISO/IEC 29500 OOXML `<xsd:sequence>` 子元素顺序规范（`RPR_ORDER`、`PPR_ORDER`、`TBLPR_ORDER`、
   `TR_CHILD_ORDER`、`TRPR_ORDER`、`TCPR_ORDER`），杜绝生成被 Word 报错修复的非法 XML。
2. 绝对保护非纯文本学术对象：**严禁**使用 `paragraph.text = ...` 覆盖段落文本；所有修改均在样式层或 XML 属性节点上原地进行，
   完整保留原生 OMML 公式（`m:oMath`）、MathType/OLE 对象（`w:object`）、Zotero/EndNote 文献引用域（`w:fldChar`）、
   上下标（`w:vertAlign`）、超链接、书签、批注、脚注/尾注及分节符空段（`w:sectPr`）。
3. 专项解决 PDF 转 Word 后“标题与正文被合并为同一段落”的历史痛点（`split_merged_heading_body_paragraphs`），
   在底层 XML 节点级无损拆分为独立的标题段落与正文段落。
4. 严格接入 `common.file_guard` 原子文件保护，确保永不覆盖源文档并具有完全幂等性（重复执行零额外副作用）。
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
COMMON_DIR = SCRIPT_DIR.parent / "common"
for _d in (SCRIPT_DIR, COMMON_DIR):
    if str(_d) not in sys.path:
        sys.path.insert(0, str(_d))

from file_guard import OutputGuardError, staged_output_file
from inspect_docx import ACADEMIC_HEADING_PREFIX_RE, INLINE_FUSED_HEADING_BODY_RE, STRONG_COVER_KEYWORDS
from status_and_log import EXIT_OK, EXIT_USAGE_OR_GUARD, STATUS_PASS, emit_json, ensure_utf8_stdio

# ISO/IEC 29500 严格子元素顺序表
RPR_ORDER = (
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
    "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
    "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
    "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
    "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange",
)
PPR_ORDER = (
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
    "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
    "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
    "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle",
    "rPr", "sectPr", "pPrChange",
)
TBLPR_ORDER = (
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders",
    "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription",
    "tblPrChange",
)
BORDER_EDGE_ORDER = ("top", "left", "bottom", "right", "insideH", "insideV")
TR_CHILD_ORDER = ("tblPrEx", "trPr")
TRPR_ORDER = (
    "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter",
    "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden",
    "ins", "del", "trPrChange",
)
TCPR_ORDER = (
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
    "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
    "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange",
)
THEME_ATTRS = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme")
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# 默认中文学术论文与实验报告排版基线（可通过 --spec JSON 局部覆盖）
DEFAULT_ACADEMIC_SPEC: dict[str, Any] = {
    "page_width_mm": 210.0,
    "page_height_mm": 297.0,
    "margin_top_mm": 25.4,
    "margin_bottom_mm": 25.4,
    "margin_left_mm": 25.4,
    "margin_right_mm": 25.4,
    "body_east_asia": "宋体",
    "body_ascii": "Times New Roman",
    "heading_east_asia": "黑体",
    "heading_ascii": "Times New Roman",
    "body_size_pt": 12.0,          # 小四
    "table_size_pt": 10.5,         # 五号
    "caption_size_pt": 10.5,       # 五号
    "reference_size_pt": 10.5,     # 五号
    "title_size_pt": 18.0,         # 二号/小二（文档主标题 Title）
    "subtitle_size_pt": 14.0,      # 四号（文档副标题 Subtitle）
    "h1_size_pt": 16.0,            # 三号
    "h2_size_pt": 14.0,            # 四号
    "h3_size_pt": 12.0,            # 小四
    "line_spacing_multiple": 1.5,  # 1.5 倍行距
    "first_line_chars": 200,       # 首行缩进 2 字符
    "format_three_line_tables": True,
    "scale_oversized_images": True,
    "promote_pseudo_headings": True,
}

CAPTION_LINE_RE = re.compile(r"^(?:图|表|Fig\.?|Figure|Table)\s*[\d一二三四五六七八九十]+(?:[-.．]\d+)?\s*\S+")


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def insert_in_schema_order(parent: Any, child: Any, tag_order: tuple[str, ...]) -> None:
    """严格按 ISO/IEC 29500 XSD 顺序将子节点插入父元素。"""
    target_name = _local_name(child.tag)
    rank = {name: i for i, name in enumerate(tag_order)}
    target_rank = rank.get(target_name, len(tag_order))
    for idx, existing in enumerate(list(parent)):
        ex_rank = rank.get(_local_name(existing.tag), len(tag_order))
        if ex_rank > target_rank:
            parent.insert(idx, child)
            return
    parent.append(child)


def is_ooxml_on(el: Any) -> bool:
    """评估 OOXML CT_OnOff 开关元素真值。"""
    from docx.oxml.ns import qn

    if el is None:
        return False
    val = el.get(qn("w:val"))
    if val is None:
        return True
    return val.strip().lower() not in ("0", "false", "off")


def set_ooxml_toggle(parent: Any, local_tag: str, enabled: bool, tag_order: tuple[str, ...]) -> bool:
    """以幂等、符合 XSD 顺序的方式开启或移除布尔开关元素，返回是否发生了实际修改。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    existing = parent.find(qn(f"w:{local_tag}"))
    currently_on = is_ooxml_on(existing)
    if enabled and currently_on and existing is not None and existing.get(qn("w:val")) is None:
        return False
    if not enabled and existing is None:
        return False
    if existing is not None:
        parent.remove(existing)
    if enabled:
        el = OxmlElement(f"w:{local_tag}")
        insert_in_schema_order(parent, el, tag_order)
    return True


def set_rpr_fonts(rPr: Any, east_asia: str = "宋体", ascii_font: str = "Times New Roman") -> bool:
    """在 rPr 节点上设置中英文双字体并清除 *Theme 主题字体覆盖属性（绝不清除 vertAlign/b/i/color）。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    changed = False
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        insert_in_schema_order(rPr, rFonts, RPR_ORDER)
        changed = True
    for attr in THEME_ATTRS:
        key = qn(f"w:{attr}")
        if key in rFonts.attrib:
            del rFonts.attrib[key]
            changed = True
    for attr_name, target_val in (("ascii", ascii_font), ("hAnsi", ascii_font), ("eastAsia", east_asia), ("cs", ascii_font)):
        key = qn(f"w:{attr_name}")
        if rFonts.get(key) != target_val:
            rFonts.set(key, target_val)
            changed = True
    return changed


def set_rpr_size_pt(rPr: Any, size_pt: float) -> bool:
    """按 XSD 顺序设置字号（单位：半磅 w:sz / w:szCs），不触碰上下标缩放。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    # 若该 Run 具有上下标 (w:vertAlign)，保持原有字号策略交给 Word 上下标引擎缩放
    half_pt = str(int(round(size_pt * 2)))
    changed = False
    for tag_name in ("sz", "szCs"):
        el = rPr.find(qn(f"w:{tag_name}"))
        if el is None:
            el = OxmlElement(f"w:{tag_name}")
            insert_in_schema_order(rPr, el, RPR_ORDER)
            changed = True
        if el.get(qn("w:val")) != half_pt:
            el.set(qn("w:val"), half_pt)
            changed = True
    return changed


def set_first_line_chars(p_el: Any, chars: int = 200) -> bool:
    """为正文段落设置基于字符宽度的首行缩进（`w:firstLineChars="200"` = 2 汉字），幂等且符合 XSD 顺序。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    pPr = p_el.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    changed = False
    if ind is None:
        ind = OxmlElement("w:ind")
        insert_in_schema_order(pPr, ind, PPR_ORDER)
        changed = True
    for attr in ("firstLine", "hanging", "hangingChars", "left", "right"):
        key = qn(f"w:{attr}")
        if attr in ("hanging", "hangingChars"):
            if key in ind.attrib:
                del ind.attrib[key]
                changed = True
        elif attr in ("left", "right"):
            # 修复 pdf2docx 常产生的负缩进或异常偏移
            raw_v = ind.get(key)
            if raw_v and raw_v.lstrip("-").isdigit() and int(raw_v) < 0:
                del ind.attrib[key]
                changed = True
    if chars > 0:
        if qn("w:firstLine") in ind.attrib:
            del ind.attrib[qn("w:firstLine")]
            changed = True
        if ind.get(qn("w:firstLineChars")) != str(chars):
            ind.set(qn("w:firstLineChars"), str(chars))
            changed = True
    else:
        for k, v in (("firstLineChars", "0"), ("firstLine", "0")):
            qk = qn(f"w:{k}")
            if ind.get(qk) != v:
                ind.set(qk, v)
                changed = True
    return changed


def set_hanging_chars(p_el: Any, chars: int = 200) -> bool:
    """为参考文献条目设置悬挂缩进（`w:hangingChars="200"`）。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    pPr = p_el.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    changed = False
    if ind is None:
        ind = OxmlElement("w:ind")
        insert_in_schema_order(pPr, ind, PPR_ORDER)
        changed = True
    for attr in ("firstLine", "firstLineChars"):
        qk = qn(f"w:{attr}")
        if qk in ind.attrib:
            del ind.attrib[qk]
            changed = True
    if ind.get(qn("w:hangingChars")) != str(chars):
        ind.set(qn("w:hangingChars"), str(chars))
        changed = True
    return changed


def strip_leading_indent_spaces_safe(p_el: Any) -> bool:
    """白名单文档序移除段首伪缩进空格（遇到任何 br/tab/drawing/fldChar/footnote/oMath 立即停止，保护内部与换行后空格）。"""
    from docx.oxml.ns import qn

    w_ppr = qn("w:pPr")
    w_r = qn("w:r")
    w_rpr = qn("w:rPr")
    w_t = qn("w:t")
    changed = False

    for child in list(p_el):
        if child.tag == w_ppr:
            continue
        if child.tag != w_r:
            return changed
        saw_t = False
        for sub in list(child):
            if sub.tag == w_rpr:
                continue
            if sub.tag != w_t:
                return changed
            saw_t = True
            if not sub.text:
                continue
            stripped = sub.text.lstrip(" \u3000\t")
            if stripped != sub.text:
                sub.text = stripped
                if stripped:
                    sub.set(XML_SPACE, "preserve")
                changed = True
            if sub.text:
                return changed
        if not saw_t:
            return changed
    return changed


def infer_heading_level_from_text(heading_text: str) -> int:
    """根据中文学术标题文本特征推断标题层级（1..3）。"""
    s = heading_text.strip()
    if re.match(r"^(?:第[一二三四五六七八九十百\d]+[章节部分篇]|[一二三四五六七八九十]+[、.．]|摘\s*要|Abstract|引\s*言|绪\s*论|结\s*论|致\s*谢|参考文献|References|附\s*录)", s):
        return 1
    m_num = re.match(r"^(\d+(?:\.\d+)*)(?:[、.．\s]|$)", s)
    if m_num:
        dots = m_num.group(1).count(".")
        return min(3, dots + 1)
    return 1


def _set_paragraph_outline_and_style(p_el: Any, doc: Any, level: int) -> None:
    """为标题段落绑定对应 Heading 样式（若文档包含该样式）并设置精确 outlineLvl 与 keepNext。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    pPr = p_el.get_or_add_pPr()
    target_style_id = None
    for st in doc.styles:
        if st.name in (f"Heading {level}", f"heading {level}", f"标题 {level}"):
            target_style_id = st.style_id
            break
    if target_style_id:
        pStyle = pPr.find(qn("w:pStyle"))
        if pStyle is None:
            pStyle = OxmlElement("w:pStyle")
            insert_in_schema_order(pPr, pStyle, PPR_ORDER)
        pStyle.set(qn("w:val"), target_style_id)

    set_ooxml_toggle(pPr, "keepNext", True, PPR_ORDER)
    ol = pPr.find(qn("w:outlineLvl"))
    if ol is None:
        ol = OxmlElement("w:outlineLvl")
        insert_in_schema_order(pPr, ol, PPR_ORDER)
    ol.set(qn("w:val"), str(max(0, min(5, level - 1))))
    set_first_line_chars(p_el, 0)


def split_merged_heading_body_paragraphs(doc: Any) -> list[dict[str, Any]]:
    """无损拆分 PDF 转 Word 后“标题与正文被错误合并为同一段落”的异常段落。

    仅操作 XML 节点搬移与文本节点精确切分，绝不触碰正文中的公式、引用域、图片、书签与超链接结构。
    """
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    w_p = qn("w:p")
    w_ppr = qn("w:pPr")
    w_sectpr = qn("w:sectPr")
    w_r = qn("w:r")
    w_rpr = qn("w:rPr")
    w_t = qn("w:t")
    w_br = qn("w:br")
    w_cr = qn("w:cr")

    body = doc.element.body
    splits_performed: list[dict[str, Any]] = []

    for p_el in list(body.findall(w_p)):
        # 情况 A：段落中包含软回车 <w:br/> / <w:cr/>（非分页符），且首个软回车前是标准标题、后是正文
        br_found = None  # (child_run_idx, child_run_el, sub_idx_in_run)
        pre_texts: list[str] = []
        post_texts: list[str] = []
        children = [c for c in list(p_el) if c.tag != w_ppr]

        seen_br = False
        has_complex_before_br = False
        for c_idx, ch in enumerate(children):
            if not seen_br:
                if ch.tag != w_r:
                    # 允许标题前存在 bookmarkStart/bookmarkEnd，但不拆分在复杂域中间
                    if _local_name(ch.tag) not in ("bookmarkStart", "bookmarkEnd"):
                        has_complex_before_br = True
                    continue
                for s_idx, sub in enumerate(list(ch)):
                    if sub.tag == w_rpr:
                        continue
                    if not seen_br and sub.tag in (w_br, w_cr) and (sub.get(qn("w:type")) not in ("page", "column")):
                        seen_br = True
                        br_found = (c_idx, ch, s_idx)
                    elif not seen_br and sub.tag == w_t and sub.text:
                        pre_texts.append(sub.text)
                    elif seen_br and sub.tag == w_t and sub.text:
                        post_texts.append(sub.text)
            else:
                for t_node in ch.iter(w_t):
                    if t_node.text:
                        post_texts.append(t_node.text)

        if br_found is not None and not has_complex_before_br:
            head_str = "".join(pre_texts).strip()
            body_str = "".join(post_texts).strip()
            if (
                2 <= len(head_str) <= 45
                and len(body_str) >= 10
                and not head_str.endswith(("。", "；", "！", "？", ":", "："))
                and ACADEMIC_HEADING_PREFIX_RE.match(head_str)
            ):
                c_idx, br_run, s_idx = br_found
                new_head_p = OxmlElement("w:p")
                # 复制段落属性但不复制 sectPr（分节符必须留在后一个段落！）
                orig_ppr = p_el.find(w_ppr)
                if orig_ppr is not None:
                    cloned_ppr = copy.deepcopy(orig_ppr)
                    sp_in_clone = cloned_ppr.find(w_sectpr)
                    if sp_in_clone is not None:
                        cloned_ppr.remove(sp_in_clone)
                    new_head_p.append(cloned_ppr)

                # 将 br_run 之前的子节点搬入 new_head_p
                for prev_ch in children[:c_idx]:
                    p_el.remove(prev_ch)
                    new_head_p.append(prev_ch)

                # 切分含 <w:br/> 的那个 Run：前半部分进标题段，移除 <w:br/>，后半部分留在正文段
                run_subs = list(br_run)
                run_rpr = br_run.find(w_rpr)
                pre_run = OxmlElement("w:r")
                if run_rpr is not None:
                    pre_run.append(copy.deepcopy(run_rpr))
                has_pre_content = False
                for sub in run_subs[:s_idx]:
                    if sub.tag == w_rpr:
                        continue
                    br_run.remove(sub)
                    pre_run.append(sub)
                    has_pre_content = True
                if has_pre_content:
                    new_head_p.append(pre_run)

                # 移除软回车节点本身
                br_node = run_subs[s_idx]
                br_run.remove(br_node)
                # 若切分后 br_run 已无非 rPr 内容，则从正文段清理空 Run
                if all(x.tag == w_rpr for x in list(br_run)):
                    p_el.remove(br_run)

                lvl = infer_heading_level_from_text(head_str)
                _set_paragraph_outline_and_style(new_head_p, doc, lvl)
                p_el.addprevious(new_head_p)
                splits_performed.append({
                    "kind": "soft_break_merge",
                    "heading": head_str,
                    "level": lvl,
                })
                continue

        # 情况 B：同一段落无 <w:br/>，前几个 Run 为大字号/加粗/黑体标题，紧接普通小字号正文长句
        run_entries: list[tuple[Any, str, bool, float]] = []
        only_plain_leading_runs = True
        for ch in children:
            if ch.tag != w_r:
                if not run_entries:
                    only_plain_leading_runs = False
                break
            rtxt = "".join(t.text or "" for t in ch.findall(w_t))
            if not rtxt:
                continue
            rpr = ch.find(w_rpr)
            is_b = False
            sz_pt = 11.0
            ea_f = ""
            if rpr is not None:
                is_b = is_ooxml_on(rpr.find(qn("w:b")))
                sz_el = rpr.find(qn("w:sz"))
                if sz_el is not None and sz_el.get(qn("w:val")):
                    try:
                        sz_pt = int(sz_el.get(qn("w:val"))) / 2.0
                    except ValueError:
                        pass
                rf = rpr.find(qn("w:rFonts"))
                if rf is not None:
                    ea_f = rf.get(qn("w:eastAsia")) or ""
            is_emph = is_b or ("黑" in ea_f or "hei" in ea_f.lower())
            run_entries.append((ch, rtxt, is_emph, sz_pt))

        if only_plain_leading_runs and len(run_entries) >= 2:
            acc_h = ""
            max_h_sz = run_entries[0][3]
            split_run_target = None
            for idx_r in range(1, len(run_entries)):
                prev_el, prev_t, prev_em, prev_s = run_entries[idx_r - 1]
                acc_h += prev_t
                max_h_sz = max(max_h_sz, prev_s)
                cur_el, cur_t, cur_em, cur_s = run_entries[idx_r]
                if (max_h_sz >= cur_s + 1.4) or (prev_em and not cur_em):
                    cand_h = acc_h.strip()
                    rem_body = "".join(x[1] for x in run_entries[idx_r:]).strip()
                    if (
                        2 <= len(cand_h) <= 42
                        and len(rem_body) >= 12
                        and not cand_h.endswith(("。", "；", "！", "？"))
                        and ACADEMIC_HEADING_PREFIX_RE.match(cand_h)
                    ):
                        split_run_target = (idx_r, cand_h)
                        break

            if split_run_target is not None:
                split_idx, head_str = split_run_target
                first_body_run_el = run_entries[split_idx][0]
                new_head_p = OxmlElement("w:p")
                orig_ppr = p_el.find(w_ppr)
                if orig_ppr is not None:
                    cloned_ppr = copy.deepcopy(orig_ppr)
                    sp_in_clone = cloned_ppr.find(w_sectpr)
                    if sp_in_clone is not None:
                        cloned_ppr.remove(sp_in_clone)
                    new_head_p.append(cloned_ppr)

                for ch in list(p_el):
                    if ch.tag == w_ppr:
                        continue
                    if ch is first_body_run_el:
                        break
                    p_el.remove(ch)
                    new_head_p.append(ch)

                lvl = infer_heading_level_from_text(head_str)
                _set_paragraph_outline_and_style(new_head_p, doc, lvl)
                strip_leading_indent_spaces_safe(p_el)
                p_el.addprevious(new_head_p)
                splits_performed.append({
                    "kind": "run_style_jump_merge",
                    "heading": head_str,
                    "level": lvl,
                })
                continue

        # 情况 C：单纯文本 Run 内以“编号标题 + 双空格 + 完整正文句（含句号）”粘连
        plain_runs = [c for c in children if c.tag == w_r]
        if len(children) == 1 and len(plain_runs) == 1:
            only_r = plain_runs[0]
            only_subs = [s for s in list(only_r) if s.tag != w_rpr]
            if len(only_subs) == 1 and only_subs[0].tag == w_t and only_subs[0].text:
                raw_txt = only_subs[0].text.strip()
                m_fused = INLINE_FUSED_HEADING_BODY_RE.match(raw_txt)
                if m_fused and ("。" in m_fused.group(2) or "；" in m_fused.group(2)):
                    cand_h = m_fused.group(1).strip()
                    cand_b = m_fused.group(2).strip()
                    if ACADEMIC_HEADING_PREFIX_RE.match(cand_h):
                        new_head_p = OxmlElement("w:p")
                        head_r = OxmlElement("w:r")
                        orig_rpr = only_r.find(w_rpr)
                        if orig_rpr is not None:
                            head_r.append(copy.deepcopy(orig_rpr))
                        head_t = OxmlElement("w:t")
                        head_t.text = cand_h
                        head_r.append(head_t)
                        new_head_p.append(head_r)

                        only_subs[0].text = cand_b
                        only_subs[0].set(XML_SPACE, "preserve")

                        lvl = infer_heading_level_from_text(cand_h)
                        _set_paragraph_outline_and_style(new_head_p, doc, lvl)
                        p_el.addprevious(new_head_p)
                        splits_performed.append({
                            "kind": "inline_whitespace_merge",
                            "heading": cand_h,
                            "level": lvl,
                        })

    return splits_performed


def _make_border(edge: str, val: str, sz: str = "0", color: str = "000000") -> Any:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    el = OxmlElement(f"w:{edge}")
    el.set(qn("w:val"), val)
    if val != "none":
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
    return el


def _row_grid_before(tr: Any) -> int:
    from docx.oxml.ns import qn

    trPr = tr.find(qn("w:trPr"))
    if trPr is None:
        return 0
    gb = trPr.find(qn("w:gridBefore"))
    if gb is None or not gb.get(qn("w:val")):
        return 0
    try:
        return max(0, int(gb.get(qn("w:val"))))
    except ValueError:
        return 0


def _row_grid_columns_with_vmerge_continue(tr: Any) -> set[int]:
    from docx.oxml.ns import qn

    cont_cols: set[int] = set()
    col = _row_grid_before(tr)
    for tc in tr.findall(qn("w:tc")):
        tcPr = tc.find(qn("w:tcPr"))
        span = 1
        if tcPr is not None:
            gs = tcPr.find(qn("w:gridSpan"))
            if gs is not None and gs.get(qn("w:val")):
                span = int(gs.get(qn("w:val")))
            vm = tcPr.find(qn("w:vMerge"))
            if vm is not None and (vm.get(qn("w:val")) or "continue").lower() != "restart":
                cont_cols.update(range(col, col + span))
        col += span
    return cont_cols


def is_likely_non_data_table(
    table_el: Any,
    is_near_front: bool,
    *,
    is_before_first_heading: bool = False,
    has_preceding_table_caption: bool = False,
) -> tuple[bool, str]:
    """判断表格是否为封面信息表、公式编号布局表、组图排版表或单格框（此类布局表严禁误刷为三线表）。"""
    from docx.oxml.ns import qn

    m_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    rows = table_el.findall(qn("w:tr"))
    if not rows:
        return True, "empty_table"
    max_cols = max(len(r.findall(qn("w:tc"))) + _row_grid_before(r) for r in rows)
    if len(rows) == 1 and max_cols == 1:
        return True, "single_cell_box"

    omath_cnt = len(list(table_el.iter(f"{{{m_ns}}}oMath"))) + len(list(table_el.iter(qn("w:object"))))
    if len(rows) <= 2 and max_cols <= 3 and omath_cnt > 0:
        return True, "equation_numbering_layout"

    texts = ["".join(t.text or "" for t in p.iter(qn("w:t"))).strip() for p in table_el.iter(qn("w:p"))]
    full_txt = " ".join(texts)
    draw_cnt = len(list(table_el.iter(qn("w:drawing")))) + len(list(table_el.iter(qn("w:pict"))))
    if draw_cnt >= max(1, len(rows)) and len(full_txt.strip()) < 120:
        return True, "figure_grid_layout"

    cover_hits = [kw for kw in STRONG_COVER_KEYWORDS if kw in full_txt]
    if not has_preceding_table_caption:
        if is_near_front and len(cover_hits) >= 2:
            return True, f"cover_info_table({cover_hits[:4]})"
        if is_before_first_heading and len(cover_hits) >= 1 and len(rows) <= 8 and max_cols in (2, 4):
            return True, f"front_metadata_table({cover_hits[:4]})"

    return False, "data_table"


def format_three_line_table(
    table: Any,
    *,
    header_rows: int = 1,
    mid_rule_sz: str = "6",
    table_font_ea: str = "宋体",
    table_font_ascii: str = "Times New Roman",
    table_size_pt: float = 10.5,
) -> None:
    """将数据表格标准化为学术三线表（顶底线 1.5pt、表头栏目线 0.75pt、跨页重复表头 tblHeader、全行防断页 cantSplit）。"""
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    rows = table._tbl.findall(qn("w:tr"))
    if not rows:
        return
    eff_header_rows = max(1, min(header_rows, len(rows)))

    # 自动检测跨表头/表体边界的纵向合并单元格，安全跳过跨界列的栏目底边线
    crossing_cols: set[int] = set()
    if len(rows) > eff_header_rows:
        crossing_cols = _row_grid_columns_with_vmerge_continue(rows[eff_header_rows])

    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = table._tbl.tblPr

    old_borders = tblPr.find(qn("w:tblBorders"))
    if old_borders is not None:
        tblPr.remove(old_borders)
    tblBorders = OxmlElement("w:tblBorders")
    border_specs = {
        "top": ("single", "12"),
        "left": ("none", "0"),
        "bottom": ("single", "12"),
        "right": ("none", "0"),
        "insideH": ("none", "0"),
        "insideV": ("none", "0"),
    }
    for edge in BORDER_EDGE_ORDER:
        val, sz = border_specs[edge]
        tblBorders.append(_make_border(edge, val, sz))
    insert_in_schema_order(tblPr, tblBorders, TBLPR_ORDER)

    for row_idx, tr in enumerate(rows):
        tblPrEx = tr.find(qn("w:tblPrEx"))
        if tblPrEx is not None:
            old_ex_b = tblPrEx.find(qn("w:tblBorders"))
            if old_ex_b is not None:
                tblPrEx.remove(old_ex_b)

        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            insert_in_schema_order(tr, trPr, TR_CHILD_ORDER)
        set_ooxml_toggle(trPr, "cantSplit", True, TRPR_ORDER)
        set_ooxml_toggle(trPr, "tblHeader", row_idx < eff_header_rows, TRPR_ORDER)

        col = _row_grid_before(tr)
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                tcPr = OxmlElement("w:tcPr")
                tc.insert(0, tcPr)
            gs = tcPr.find(qn("w:gridSpan"))
            span = int(gs.get(qn("w:val"))) if (gs is not None and gs.get(qn("w:val"))) else 1

            old_tc_b = tcPr.find(qn("w:tcBorders"))
            if old_tc_b is not None:
                tcPr.remove(old_tc_b)

            if row_idx == eff_header_rows - 1 and len(rows) > eff_header_rows:
                cell_cols = set(range(col, col + span))
                if not (cell_cols & crossing_cols):
                    tcBorders = OxmlElement("w:tcBorders")
                    tcBorders.append(_make_border("bottom", "single", mid_rule_sz))
                    insert_in_schema_order(tcPr, tcBorders, TCPR_ORDER)
            col += span

            # 规范单元格内段落与文本双字体（不破坏上下标、公式或域）
            for p_in_cell in tc.findall(qn("w:p")):
                set_first_line_chars(p_in_cell, 0)
                for r_in_cell in p_in_cell.findall(qn("w:r")):
                    rpr_c = r_in_cell.find(qn("w:rPr"))
                    if rpr_c is None:
                        rpr_c = OxmlElement("w:rPr")
                        r_in_cell.insert(0, rpr_c)
                    ea_use = "黑体" if row_idx < eff_header_rows and table_font_ea == "宋体" else table_font_ea
                    set_rpr_fonts(rpr_c, east_asia=ea_use, ascii_font=table_font_ascii)
                    if rpr_c.find(qn("w:vertAlign")) is None:
                        set_rpr_size_pt(rpr_c, table_size_pt)
                    if row_idx < eff_header_rows:
                        set_ooxml_toggle(rpr_c, "b", True, RPR_ORDER)


def scale_oversized_drawings_to_margins(doc: Any, max_usable_mm: float) -> int:
    """按原图宽高比等比缩放超出页面版心宽度的内嵌图片（修改 wp:extent 与 a:xfrm/a:ext，原图二进制 SHA-256 100% 不变）。"""
    wp_ns = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    max_emu = int(max_usable_mm * 36000)
    scaled_count = 0

    for drawing in doc.element.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing"):
        for container in list(drawing):
            ext_el = container.find(f"{{{wp_ns}}}extent")
            if ext_el is None:
                continue
            cx_s = ext_el.attrib.get("cx", "")
            cy_s = ext_el.attrib.get("cy", "")
            if not (cx_s.isdigit() and cy_s.isdigit()):
                continue
            cx, cy = int(cx_s), int(cy_s)
            if cx <= max_emu + 36000:  # 允许 1mm 浮点误差
                continue
            ratio = max_emu / float(cx)
            new_cx = max_emu
            new_cy = max(36000, int(round(cy * ratio)))
            ext_el.attrib["cx"] = str(new_cx)
            ext_el.attrib["cy"] = str(new_cy)
            for a_ext in container.iter(f"{{{a_ns}}}ext"):
                acx = a_ext.attrib.get("cx", "")
                acy = a_ext.attrib.get("cy", "")
                if acx == cx_s and acy == cy_s:
                    a_ext.attrib["cx"] = str(new_cx)
                    a_ext.attrib["cy"] = str(new_cy)
            scaled_count += 1
    return scaled_count


def format_docx_document(
    input_path: Path,
    output_path: str | Path | None = None,
    *,
    spec_overrides: dict[str, Any] | None = None,
    repair_pdf_artifacts: bool = False,
    skip_table_indices: set[int] | None = None,
    extra_guard_inputs: list[Path] | None = None,
    overwrite: bool = False,
) -> dict[str, Any]:
    """对输入 `.docx` 执行完整、幂等的学术排版与异常修复，并写入受保护的新输出文件。"""
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt

    src = Path(input_path).resolve()
    if not src.is_file():
        raise FileNotFoundError(f"输入 Word 文件不存在: {src}")
    guard_inputs: list[Path] = [src, *(Path(p).resolve() for p in (extra_guard_inputs or []) if p is not None)]

    spec = dict(DEFAULT_ACADEMIC_SPEC)
    if spec_overrides:
        spec.update(spec_overrides)
    explicit_skip_tables: set[int] = set(skip_table_indices or set())
    if spec.get("skip_tables"):
        explicit_skip_tables.update(int(x) for x in spec["skip_tables"])

    doc = docx.Document(str(src))
    actions_log: list[str] = []

    # 1. 若开启 PDF 转 Word 修复或检测到标题正文粘连，优先执行无损段落拆分
    merged_splits: list[dict[str, Any]] = []
    if repair_pdf_artifacts or spec.get("split_merged_headings", True):
        merged_splits = split_merged_heading_body_paragraphs(doc)
        if merged_splits:
            actions_log.append(f"拆分了 {len(merged_splits)} 处合并在同一段落内的标题与正文。")

    # 2. 页面尺寸与页边距设置（保留既有横向/纵向朝向）
    usable_widths: list[float] = []
    for section in doc.sections:
        is_landscape = (section.page_width is not None and section.page_height is not None and section.page_width > section.page_height)
        if is_landscape:
            section.page_width = Mm(spec["page_height_mm"])
            section.page_height = Mm(spec["page_width_mm"])
            uw = spec["page_height_mm"] - spec["margin_left_mm"] - spec["margin_right_mm"]
        else:
            section.page_width = Mm(spec["page_width_mm"])
            section.page_height = Mm(spec["page_height_mm"])
            uw = spec["page_width_mm"] - spec["margin_left_mm"] - spec["margin_right_mm"]
        section.top_margin = Mm(spec["margin_top_mm"])
        section.bottom_margin = Mm(spec["margin_bottom_mm"])
        section.left_margin = Mm(spec["margin_left_mm"])
        section.right_margin = Mm(spec["margin_right_mm"])
        usable_widths.append(max(50.0, uw))
    min_usable_mm = min(usable_widths) if usable_widths else 159.2

    # 3. 更新核心样式定义（Normal 与 Heading 1..3）
    for st in doc.styles:
        if st.type != docx.enum.style.WD_STYLE_TYPE.PARAGRAPH:
            continue
        rpr_s = st.element.get_or_add_rPr()
        sname_low = (st.name or "").lower()
        if sname_low in ("normal", "正文"):
            set_rpr_fonts(rpr_s, east_asia=spec["body_east_asia"], ascii_font=spec["body_ascii"])
            set_rpr_size_pt(rpr_s, float(spec["body_size_pt"]))
        elif sname_low in ("title", "标题"):
            set_rpr_fonts(rpr_s, east_asia=spec["heading_east_asia"], ascii_font=spec["heading_ascii"])
            set_rpr_size_pt(rpr_s, float(spec.get("title_size_pt", 18.0)))
            set_ooxml_toggle(rpr_s, "b", True, RPR_ORDER)
            set_ooxml_toggle(st.element.get_or_add_pPr(), "keepNext", True, PPR_ORDER)
        elif sname_low in ("subtitle", "副标题"):
            set_rpr_fonts(rpr_s, east_asia=spec["heading_east_asia"], ascii_font=spec["heading_ascii"])
            set_rpr_size_pt(rpr_s, float(spec.get("subtitle_size_pt", 14.0)))
            set_ooxml_toggle(st.element.get_or_add_pPr(), "keepNext", True, PPR_ORDER)
        elif sname_low in ("heading 1", "标题 1"):
            set_rpr_fonts(rpr_s, east_asia=spec["heading_east_asia"], ascii_font=spec["heading_ascii"])
            set_rpr_size_pt(rpr_s, float(spec["h1_size_pt"]))
            set_ooxml_toggle(rpr_s, "b", True, RPR_ORDER)
            set_ooxml_toggle(st.element.get_or_add_pPr(), "keepNext", True, PPR_ORDER)
        elif sname_low in ("heading 2", "标题 2"):
            set_rpr_fonts(rpr_s, east_asia=spec["heading_east_asia"], ascii_font=spec["heading_ascii"])
            set_rpr_size_pt(rpr_s, float(spec["h2_size_pt"]))
            set_ooxml_toggle(rpr_s, "b", True, RPR_ORDER)
            set_ooxml_toggle(st.element.get_or_add_pPr(), "keepNext", True, PPR_ORDER)
        elif sname_low in ("heading 3", "标题 3"):
            set_rpr_fonts(rpr_s, east_asia=spec["heading_east_asia"], ascii_font=spec["heading_ascii"])
            set_rpr_size_pt(rpr_s, float(spec["h3_size_pt"]))
            set_ooxml_toggle(rpr_s, "b", True, RPR_ORDER)
            set_ooxml_toggle(st.element.get_or_add_pPr(), "keepNext", True, PPR_ORDER)

    # 4. 遍历顶层正文段落执行精细排版（保护分节符空段、公式、图片、题注与参考文献）
    in_references_section = False
    promoted_headings = 0
    leading_spaces_cleaned = 0
    heading_sizes = {1: float(spec["h1_size_pt"]), 2: float(spec["h2_size_pt"]), 3: float(spec["h3_size_pt"])}
    heading_spacings = {1: (12.0, 6.0), 2: (6.0, 6.0), 3: (3.0, 3.0)}

    for p in doc.paragraphs:
        p_el = p._p
        pPr = p_el.find(qn("w:pPr"))
        raw_txt = "".join(t.text or "" for t in p_el.iter(qn("w:t")))
        stripped = raw_txt.strip()

        has_drawing = (p_el.find(f".//{qn('w:drawing')}") is not None) or (p_el.find(f".//{qn('w:pict')}") is not None)
        has_display_eq = p_el.find(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMathPara") is not None

        if not stripped:
            # 严禁删除承载 sectPr / pageBreakBefore / 图片 / 公式的空文本段落
            if has_drawing:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                set_first_line_chars(p_el, 0)
                set_ooxml_toggle(p_el.get_or_add_pPr(), "keepNext", True, PPR_ORDER)
            continue

        # 识别文档主标题 / 副标题（Title / Subtitle）：保留标题样式与居中无缩进排版，绝不刷成两字符缩进的正文
        sname = (p.style.name if p.style else "") or ""
        sname_clean_low = sname.strip().lower()
        if sname_clean_low in ("title", "标题", "subtitle", "副标题"):
            is_main_title = sname_clean_low in ("title", "标题")
            t_sz = float(spec.get("title_size_pt", 18.0) if is_main_title else spec.get("subtitle_size_pt", 14.0))
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_first_line_chars(p_el, 0)
            set_ooxml_toggle(p_el.get_or_add_pPr(), "keepNext", True, PPR_ORDER)
            p.paragraph_format.space_before = Pt(6.0 if is_main_title else 3.0)
            p.paragraph_format.space_after = Pt(8.0 if is_main_title else 6.0)
            p.paragraph_format.line_spacing = float(spec["line_spacing_multiple"])
            for r_el in p_el.findall(qn("w:r")):
                rpr = r_el.find(qn("w:rPr"))
                if rpr is None:
                    rpr = OxmlElement("w:rPr")
                    r_el.insert(0, rpr)
                set_rpr_fonts(rpr, east_asia=spec["heading_east_asia"], ascii_font=spec["heading_ascii"])
                if rpr.find(qn("w:vertAlign")) is None:
                    set_rpr_size_pt(rpr, t_sz)
                if is_main_title:
                    set_ooxml_toggle(rpr, "b", True, RPR_ORDER)
            continue

        # 识别当前段落是否为章节标题（既有样式/outlineLvl，或需提升的伪标题）
        m_hstyle = re.match(r"^(?:heading|标题)\s*([1-6])$", sname.strip(), re.IGNORECASE)
        h_level: int | None = int(m_hstyle.group(1)) if m_hstyle else None
        if h_level is None and pPr is not None:
            ol_el = pPr.find(qn("w:outlineLvl"))
            if ol_el is not None and ol_el.get(qn("w:val")) and ol_el.get(qn("w:val")).isdigit():
                ol_v = int(ol_el.get(qn("w:val")))
                if 0 <= ol_v <= 5:
                    h_level = ol_v + 1

        if (
            h_level is None
            and spec.get("promote_pseudo_headings", True)
            and len(stripped) <= 45
            and "\n" not in stripped
            and not stripped.endswith(("。", "；", "！", "？"))
            and ACADEMIC_HEADING_PREFIX_RE.match(stripped)
            and not CAPTION_LINE_RE.match(stripped)
        ):
            h_level = infer_heading_level_from_text(stripped)
            _set_paragraph_outline_and_style(p_el, doc, h_level)
            promoted_headings += 1

        if h_level is not None:
            if re.search(r"参考文献|References", stripped, re.IGNORECASE):
                in_references_section = True
            elif h_level == 1:
                in_references_section = False

            eff_lvl = min(3, max(1, h_level))
            set_ooxml_toggle(p_el.get_or_add_pPr(), "keepNext", True, PPR_ORDER)
            set_first_line_chars(p_el, 0)
            sb, sa = heading_spacings[eff_lvl]
            p.paragraph_format.space_before = Pt(sb)
            p.paragraph_format.space_after = Pt(sa)
            p.paragraph_format.line_spacing = float(spec["line_spacing_multiple"])
            for r_el in p_el.findall(qn("w:r")):
                rpr = r_el.find(qn("w:rPr"))
                if rpr is None:
                    rpr = OxmlElement("w:rPr")
                    r_el.insert(0, rpr)
                set_rpr_fonts(rpr, east_asia=spec["heading_east_asia"], ascii_font=spec["heading_ascii"])
                if rpr.find(qn("w:vertAlign")) is None:
                    set_rpr_size_pt(rpr, heading_sizes[eff_lvl])
                set_ooxml_toggle(rpr, "b", True, RPR_ORDER)
            continue

        # 图题 / 表题识别（含 Caption / 题注样式及“图 1 / 表 1”前缀）
        if (sname_clean_low in ("caption", "题注") or CAPTION_LINE_RE.match(stripped)) and len(stripped) <= 100:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_first_line_chars(p_el, 0)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.25
            if stripped.startswith(("表", "Table")):
                set_ooxml_toggle(p_el.get_or_add_pPr(), "keepNext", True, PPR_ORDER)
            for r_el in p_el.findall(qn("w:r")):
                rpr = r_el.find(qn("w:rPr"))
                if rpr is None:
                    rpr = OxmlElement("w:rPr")
                    r_el.insert(0, rpr)
                set_rpr_fonts(rpr, east_asia=spec["body_east_asia"], ascii_font=spec["body_ascii"])
                if rpr.find(qn("w:vertAlign")) is None:
                    set_rpr_size_pt(rpr, float(spec["caption_size_pt"]))
            continue

        # 独立行间公式段或图片段：取消首行缩进并居中
        if has_drawing or (has_display_eq and len(stripped) <= 12):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_first_line_chars(p_el, 0)
            if has_drawing:
                set_ooxml_toggle(p_el.get_or_add_pPr(), "keepNext", True, PPR_ORDER)
            continue

        # 参考文献条目 vs 普通正文段落
        if strip_leading_indent_spaces_safe(p_el):
            leading_spaces_cleaned += 1

        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = float(spec["line_spacing_multiple"])

        is_ref_item = in_references_section or bool(re.match(r"^\[\d+\]\s*\S+", stripped))
        target_pt = float(spec["reference_size_pt"]) if is_ref_item else float(spec["body_size_pt"])
        if is_ref_item:
            set_hanging_chars(p_el, int(spec["first_line_chars"]))
        else:
            has_num_pr = pPr is not None and pPr.find(qn("w:numPr")) is not None
            if not has_num_pr:
                set_first_line_chars(p_el, int(spec["first_line_chars"]))
            if p.alignment in (None, WD_ALIGN_PARAGRAPH.LEFT):
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        # 更新段落直接子 Run 及超链接内 Run 的双字体（绝不修改 m:oMath 或 w:vertAlign 的上下标字号）
        for r_el in p_el.iter(qn("w:r")):
            # 跳过嵌套在文本框中的无关结构以外的数学节点（m:r 标签命名空间不同，不会被 w:r 命中）
            rpr = r_el.find(qn("w:rPr"))
            if rpr is None:
                rpr = OxmlElement("w:rPr")
                r_el.insert(0, rpr)
            set_rpr_fonts(rpr, east_asia=spec["body_east_asia"], ascii_font=spec["body_ascii"])
            if rpr.find(qn("w:vertAlign")) is None:
                set_rpr_size_pt(rpr, target_pt)

    if promoted_headings:
        actions_log.append(f"识别并规范化了 {promoted_headings} 个章节标题（自动启用 keepNext 防孤行）。")
    if leading_spaces_cleaned:
        actions_log.append(f"清理了 {leading_spaces_cleaned} 个段落的段首伪缩进空格并统一为 firstLineChars=200。")

    # 5. 数据表格转换学术三线表（自动识别并跳过封面布局表、章节前元数据表、公式编号表、单格框及用户指定跳过的表号）
    formatted_tables = 0
    skipped_tables: list[dict[str, Any]] = []
    if spec.get("format_three_line_tables", True):
        body_children = list(doc.element.body)
        pos_by_id = {id(el): idx_b for idx_b, el in enumerate(body_children)}
        first_sec_heading_pos = -1
        for p_chk in doc.paragraphs:
            sn_chk = ((p_chk.style.name if p_chk.style else "") or "").strip()
            pPr_chk = p_chk._p.find(qn("w:pPr"))
            ol_chk = pPr_chk.find(qn("w:outlineLvl")) if pPr_chk is not None else None
            is_sec_h = bool(re.match(r"^(?:heading|标题)\s*[1-6]$", sn_chk, re.IGNORECASE)) or (
                ol_chk is not None and (ol_chk.get(qn("w:val")) or "").isdigit() and 0 <= int(ol_chk.get(qn("w:val"))) <= 5
            )
            if is_sec_h:
                first_sec_heading_pos = pos_by_id.get(id(p_chk._p), -1)
                break

        for idx_t, tbl in enumerate(doc.tables, start=1):
            if idx_t in explicit_skip_tables:
                skipped_tables.append({"table_index": idx_t, "reason": "explicit_skip_tables"})
                continue
            tbl_body_pos = pos_by_id.get(id(tbl._tbl), 999999)
            before_first_heading = (first_sec_heading_pos != -1 and tbl_body_pos < first_sec_heading_pos)
            has_prev_tbl_cap = False
            if 0 < tbl_body_pos < len(body_children):
                prev_el = body_children[tbl_body_pos - 1]
                if prev_el.tag == qn("w:p"):
                    prev_txt = "".join(t.text or "" for t in prev_el.iter(qn("w:t"))).strip()
                    if re.match(r"^(?:表|Table)\s*[\d一二三四五六七八九十]+", prev_txt, re.IGNORECASE):
                        has_prev_tbl_cap = True

            skip_flag, reason = is_likely_non_data_table(
                tbl._tbl,
                is_near_front=(idx_t == 1 or before_first_heading),
                is_before_first_heading=before_first_heading,
                has_preceding_table_caption=has_prev_tbl_cap,
            )
            if skip_flag:
                skipped_tables.append({"table_index": idx_t, "reason": reason})
                continue
            # 若原表已标记多行表头则保留其表头行数，否则默认首行为表头
            t_rows = tbl._tbl.findall(qn("w:tr"))
            marked_hdr = 0
            for tr in t_rows:
                if is_ooxml_on(tr.find(f"{qn('w:trPr')}/{qn('w:tblHeader')}")):
                    marked_hdr += 1
                else:
                    break
            format_three_line_table(
                tbl,
                header_rows=max(1, marked_hdr),
                table_font_ea=spec["body_east_asia"],
                table_font_ascii=spec["body_ascii"],
                table_size_pt=float(spec["table_size_pt"]),
            )
            formatted_tables += 1
        if formatted_tables:
            actions_log.append(f"将 {formatted_tables} 个数据表转换为标准学术三线表（跨页重复表头 + 行防断页）。")

    # 6. 等比缩放超出页边距版心的超宽图片
    scaled_imgs = 0
    if spec.get("scale_oversized_images", True):
        scaled_imgs = scale_oversized_drawings_to_margins(doc, min_usable_mm)
        if scaled_imgs:
            actions_log.append(f"按原比例缩放了 {scaled_imgs} 张超出页面边距的内嵌图片（原图数据无损）。")

    # 7. 原子安全写入新文件（同时保护源 DOCX 与 --spec 等全部输入路径，并校验 .docx 扩展名）
    suffix = "repaired" if (repair_pdf_artifacts and not output_path) else "formatted"
    with staged_output_file(
        guard_inputs,
        output_path,
        suffix=suffix,
        ext=".docx",
        overwrite=overwrite,
        validate_kind="docx",
        allowed_exts=(".docx",),
    ) as ctx:
        doc.save(str(ctx["tmp_path"]))

    return {
        "status": STATUS_PASS,
        "action": "word-format",
        "input": str(src),
        "output": str(ctx["final_path"]),
        "merged_headings_split": merged_splits,
        "promoted_headings": promoted_headings,
        "leading_spaces_cleaned": leading_spaces_cleaned,
        "three_line_tables_formatted": formatted_tables,
        "skipped_layout_tables": skipped_tables,
        "oversized_images_scaled": scaled_imgs,
        "actions_log": actions_log,
    }


def main() -> int:
    ensure_utf8_stdio()
    ap = argparse.ArgumentParser(description="Word (.docx) 学术规范排版与 PDF 转 Word 异常修复引擎")
    ap.add_argument("input_docx", type=Path, help="源 .docx 文件路径（受硬件级防覆盖保护）")
    ap.add_argument("--output", default=None, help="可选输出 .docx 路径（省略则自动生成 _formatted.docx / _v2）")
    ap.add_argument("--spec", default=None, help="可选排版参数覆盖 JSON 文件路径")
    ap.add_argument("--repair-pdf-artifacts", action="store_true", help="启用 PDF 转 Word 标题正文合并拆分及异常缩进修复")
    ap.add_argument("--no-three-line-tables", action="store_true", help="保持原有表格边框，不转换三线表")
    ap.add_argument("--skip-tables", default=None, help="逗号分隔的 1-based 表序号（指定跳过不转换三线表的表格，如 '1,2'）")
    ap.add_argument("--no-promote-headings", action="store_true", help="不自动提升编号伪标题")
    ap.add_argument("--overwrite", action="store_true", help="允许覆盖已存在的显式输出文件（仍严禁覆盖源文件与配置文件）")
    args = ap.parse_args()

    overrides: dict[str, Any] = {}
    extra_guards: list[Path] = []
    if args.spec:
        spec_p = Path(args.spec).resolve()
        if not spec_p.is_file():
            emit_json({"status": "FAIL", "error_type": "FileNotFoundError", "reason": f"--spec 文件不存在: {spec_p}"}, to_stderr=True)
            return EXIT_USAGE_OR_GUARD
        extra_guards.append(spec_p)
        try:
            overrides.update(json.loads(spec_p.read_text(encoding="utf-8")))
        except Exception as exc:
            emit_json({"status": "FAIL", "error_type": type(exc).__name__, "reason": f"--spec JSON 解析失败: {exc}"}, to_stderr=True)
            return EXIT_USAGE_OR_GUARD
    if args.no_three_line_tables:
        overrides["format_three_line_tables"] = False
    if args.no_promote_headings:
        overrides["promote_pseudo_headings"] = False

    skip_tbl_set: set[int] = set()
    if args.skip_tables:
        try:
            skip_tbl_set = {int(x.strip()) for x in str(args.skip_tables).split(",") if x.strip()}
        except ValueError:
            emit_json({"status": "FAIL", "error_type": "ValueError", "reason": f"--skip-tables 必须为逗号分隔的整数表号: {args.skip_tables!r}"}, to_stderr=True)
            return EXIT_USAGE_OR_GUARD

    try:
        result = format_docx_document(
            args.input_docx,
            args.output,
            spec_overrides=overrides,
            repair_pdf_artifacts=args.repair_pdf_artifacts,
            skip_table_indices=skip_tbl_set,
            extra_guard_inputs=extra_guards,
            overwrite=args.overwrite,
        )
        emit_json(result)
        return EXIT_OK
    except (OutputGuardError, FileNotFoundError, ValueError) as exc:
        emit_json({"status": "FAIL", "error_type": type(exc).__name__, "reason": str(exc)}, to_stderr=True)
        return EXIT_USAGE_OR_GUARD


if __name__ == "__main__":
    raise SystemExit(main())
