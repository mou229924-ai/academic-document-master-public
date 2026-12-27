#!/usr/bin/env python3
"""Forensic QA, STEM Formula Audit, Layout Inspection, and Auto-Repair Engine for `academic-document-master`.

Provides 4 deterministic QA & closed-loop repair modules imported by `pdf_ops.py`:
1. `check-stem`   : Audits math/physics symbol first-appearance definitions, physical units,
                    multi-letter subscript syntax, and formula applicability / sign conventions.
2. `check-layout` : Geometrically detects text bounding-box overlaps, page-edge clipping & margin bleed,
                    orphan headings at page bottoms, missing three-line-table rules, and abnormal whitespace.
3. `verify`       : Operation-aware forensic verification comparing per-page text, math symbols,
                    newly introduced blank pages, scanned-page ink distributions, bookmarks, links,
                    and Catalog `/AcroForm` fields + interactive widgets.
4. `auto-fix`     : Closed-loop source/PDF repair -> re-compile -> `check-layout` + `check-stem` -> re-render.
"""

from __future__ import annotations

import argparse
from collections import Counter
import difflib
import hashlib
import json
import math
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any

from pdf_ops import (
    _contains_non_ascii,
    _measure_and_plan_text_widget,
    _rebuild_cjk_widget_appearances,
    count_catalog_acroform_fields_fitz,
    find_cjk_font,
    parse_page_spec,
    staged_output_file,
)


# ---------------------------------------------------------------------------
# Helpers shared across QA modules
# ---------------------------------------------------------------------------

MATH_CHARS_RE = re.compile(
    r"[α-ωΑ-Ω∑∫∂∇±×÷≤≥≠≈∞√∝∈∉⊂⊃∪∩∆∏∘·]|"
    r"\b(?:sigma|tau|epsilon|delta|theta|omega|lambda|mu|nu|rho|phi|psi|gamma|alpha|beta|pi)\b",
    re.IGNORECASE,
)

HEADING_LINE_RE = re.compile(
    r"^(?:第[一二三四五六七八九十百\d]+[章节部分篇]|[一二三四五六七八九十]+[、.．]|\d+(?:\.\d+){0,3}(?:[\s、.．]|$))\s*\S+"
)


NUMBER_TOKEN_RE = re.compile(r"(?<![A-Za-z0-9_])[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?")
PAGE_NUM_LINE_RE = re.compile(
    r"^(?:第\s*\d+\s*页(?:\s*/\s*共\s*\d+\s*页)?|page\s*\d+(?:\s*(?:of|/)\s*\d+)?|-\s*\d+\s*-|\d{1,3})$",
    re.IGNORECASE,
)


def _norm_non_ws(s: str) -> str:
    return re.sub(r"\s+", "", s)


_PDF_MINUS_TABLE = str.maketrans({"\u2212": "-", "\uff0d": "-"})


def _extract_number_tokens(text: str, *, strip_page_num_lines: bool = False) -> list[str]:
    norm_t = text.translate(_PDF_MINUS_TABLE)
    if strip_page_num_lines:
        kept_lines = [
            ln for ln in norm_t.splitlines()
            if ln.strip() and not PAGE_NUM_LINE_RE.match(ln.strip())
        ]
        norm_t = "\n".join(kept_lines)
    return NUMBER_TOKEN_RE.findall(norm_t)


def _is_ordered_subsequence(needle: list[str], haystack: list[str]) -> bool:
    if not needle:
        return True
    it = iter(haystack)
    return all(item in it for item in needle)


def _extract_text_outside_rects(page: Any, exclude_rects: list[Any]) -> str:
    """Extract page text lines whose centers do not fall inside any rect in `exclude_rects`."""
    import pymupdf as fitz

    if not exclude_rects:
        return page.get_text("text").strip()
    padded = [fitz.Rect(r.x0 - 2.0, r.y0 - 2.0, r.x1 + 2.0, r.y1 + 2.0) for r in exclude_rects]
    out_lines: list[str] = []
    for blk in page.get_text("blocks"):
        if len(blk) >= 7 and blk[6] != 0:
            continue
        rb = fitz.Rect(blk[:4])
        cx, cy = (rb.x0 + rb.x1) / 2.0, (rb.y0 + rb.y1) / 2.0
        pt = fitz.Point(cx, cy)
        if any(pr.contains(pt) for pr in padded):
            continue
        txt = str(blk[4]).strip()
        if txt:
            out_lines.append(txt)
    return "\n".join(out_lines)


def _extract_math_symbol_counts(text: str) -> dict[str, int]:
    norm_text = unicodedata.normalize("NFKC", text)
    counts: dict[str, int] = {}
    for m in MATH_CHARS_RE.finditer(norm_text):
        tok = m.group(0)
        counts[tok] = counts.get(tok, 0) + 1
    return counts


def _page_visual_signature(page: Any, extra_rotate: int = 0) -> dict[str, Any]:
    """Render low-DPI grayscale pixmap to measure visible ink ratio and 4x4 grid density."""
    import pymupdf as fitz

    mat = fitz.Matrix(72.0 / 72.0, 72.0 / 72.0)
    if extra_rotate:
        mat = mat.prerotate(extra_rotate)
    pix = page.get_pixmap(matrix=mat, colorspace=fitz.csGRAY, alpha=False)
    samples = pix.samples
    total = max(1, len(samples))
    dark = sum(1 for b in samples if b < 242)
    ink_ratio = dark / total

    # 4x4 coarse spatial ink grid for scanned-page structural comparison
    w, h = max(1, pix.width), max(1, pix.height)
    grid = [0] * 16
    grid_tot = [0] * 16
    for y in range(0, h, 2):
        gy = min(3, (y * 4) // h)
        row_off = y * w
        for x in range(0, w, 2):
            gx = min(3, (x * 4) // w)
            idx = gy * 4 + gx
            grid_tot[idx] += 1
            if samples[row_off + x] < 235:
                grid[idx] += 1
    norm_grid = [round(grid[i] / max(1, grid_tot[i]), 4) for i in range(16)]
    return {"ink_ratio": round(ink_ratio, 5), "dark_pixels": dark, "grid": norm_grid}


def _collect_doc_forensics(pdf_path: Path) -> dict[str, Any]:
    """Extract comprehensive per-page and document-level forensic snapshot."""
    import pymupdf as fitz

    doc = fitz.open(pdf_path)
    try:
        toc = doc.get_toc() or []
        doc_form_fields = count_catalog_acroform_fields_fitz(doc)
        pages_info: list[dict[str, Any]] = []
        image_hashes: list[str] = []
        seen_img_xrefs: set[int] = set()
        all_text_parts: list[str] = []
        total_widgets = 0
        total_goto_links = 0

        for idx in range(doc.page_count):
            pg = doc.load_page(idx)
            raw_txt = pg.get_text("text")
            clean_txt = raw_txt.strip()
            non_ws = _norm_non_ws(clean_txt)
            imgs = pg.get_images(full=False)
            drws = pg.get_drawings()
            widgets = list(pg.widgets() or [])
            widget_rects = [fitz.Rect(w.rect) for w in widgets if w.rect]
            static_txt = _extract_text_outside_rects(pg, widget_rects)
            links = pg.get_links() or []
            goto_links = [lnk for lnk in links if lnk.get("kind") == fitz.LINK_GOTO]

            page_img_hashes: list[str] = []
            for im in imgs:
                xr = int(im[0])
                try:
                    base_im = doc.extract_image(xr)
                    if base_im and base_im.get("image"):
                        im_h = hashlib.sha256(base_im["image"]).hexdigest()[:16]
                        page_img_hashes.append(im_h)
                        if xr not in seen_img_xrefs:
                            seen_img_xrefs.add(xr)
                            image_hashes.append(im_h)
                except Exception:
                    seen_img_xrefs.add(xr)

            # Check visual blankness when vector/text/image counts are near zero
            structurally_empty = (len(non_ws) == 0 and len(imgs) == 0 and len(drws) == 0 and len(widgets) == 0)
            vis_sig = None
            if structurally_empty or len(non_ws) < 20:
                vis_sig = _page_visual_signature(pg)
            is_blank = structurally_empty and (vis_sig is None or vis_sig["ink_ratio"] < 0.0005)

            headings = [
                ln.strip()
                for ln in clean_txt.splitlines()
                if HEADING_LINE_RE.match(ln.strip()) and len(ln.strip()) <= 80
            ]

            total_widgets += len(widgets)
            total_goto_links += len(goto_links)
            all_text_parts.append(clean_txt)

            pages_info.append({
                "page": idx + 1,
                "chars": len(clean_txt),
                "non_ws_chars": len(non_ws),
                "text": clean_txt,
                "non_ws": non_ws,
                "numbers": _extract_number_tokens(clean_txt),
                "static_text": static_txt,
                "static_non_ws": _norm_non_ws(static_txt),
                "static_numbers": _extract_number_tokens(static_txt),
                "widget_rects": widget_rects,
                "images": len(imgs),
                "page_image_hashes": page_img_hashes,
                "drawings": len(drws),
                "widgets": len(widgets),
                "widget_values": {w.field_name: w.field_value for w in widgets if w.field_name},
                "goto_links": [(lnk.get("page"),) for lnk in goto_links],
                "rotation": pg.rotation,
                "is_blank": is_blank,
                "vis_sig": vis_sig,
                "headings": headings,
            })

        full_text = "\n".join(all_text_parts)
        full_non_ws = _norm_non_ws(full_text)
        return {
            "pages": doc.page_count,
            "chars": sum(p["chars"] for p in pages_info),
            "non_ws_chars": len(full_non_ws),
            "images": sum(p["images"] for p in pages_info),
            "unique_images": len(seen_img_xrefs),
            "image_hashes": sorted(image_hashes),
            "blank_pages": sum(1 for p in pages_info if p["is_blank"]),
            "blank_page_numbers": [p["page"] for p in pages_info if p["is_blank"]],
            "bookmarks_count": len(toc),
            "bookmarks": toc,
            "doc_form_fields": doc_form_fields,
            "page_widgets": total_widgets,
            "internal_links": total_goto_links,
            "math_symbols": _extract_math_symbol_counts(full_text),
            "size_kb": round(pdf_path.stat().st_size / 1024.0, 1),
            "pages_info": pages_info,
            "full_text": full_text,
            "full_non_ws": full_non_ws,
        }
    finally:
        doc.close()


# ---------------------------------------------------------------------------
# Module 3: Operation-Aware Forensic `verify`
# ---------------------------------------------------------------------------

def _compare_exact_or_stamped_page(
    p_src: dict[str, Any],
    p_out: dict[str, Any],
    *,
    src_pno: int,
    out_pno: int,
    mode: str,
    all_src_pages: list[dict[str, Any]],
    mod_doc: Any,
    out_idx: int,
    orig_doc_cache: list[Any],
    orig_path: Path,
    issues: list[str],
    needs_review: list[str],
    expected_angle: int = 0,
    require_exact_rotation: bool = False,
) -> bool:
    """Forensically verify a single mapped `(p_src -> p_out)` page pair for content, numbers, order, and visuals.

    Returns `True` if this page actually rotated by `expected_angle` (or non-zero when `expected_angle == 0`).
    """
    import pymupdf as fitz

    actual_delta = (p_out["rotation"] - p_src["rotation"]) % 360
    page_did_rotate = (actual_delta != 0)

    # 0. Rotation angle verification when `mode == "rotate"`
    if mode == "rotate" and expected_angle != 0:
        exp_delta = expected_angle % 360
        page_did_rotate = (actual_delta == exp_delta)
        if require_exact_rotation:
            if actual_delta != exp_delta:
                issues.append(
                    f"Page {out_pno}: specified rotation {expected_angle}deg was NOT applied (actual delta={actual_delta}deg, expected={exp_delta}deg)."
                )
        elif actual_delta not in (0, exp_delta):
            issues.append(
                f"Page {out_pno}: unexpected rotation delta {actual_delta}deg (expected {exp_delta}deg)."
            )

    # 1. Newly introduced blank page detection
    if not p_src["is_blank"] and p_out["is_blank"]:
        issues.append(
            f"Page {out_pno}: newly introduced blank page (mapped from non-blank source page {src_pno})."
        )
        return page_did_rotate

    c_src = p_src["non_ws_chars"]
    c_out = p_out["non_ws_chars"]

    # 2. Content, exact numeric sequence, and wrong-page-order detection
    if mode == "stamp":
        # Stamping only ADDS watermark/header/footer text; every original line and number must remain in order!
        src_lines = [_norm_non_ws(ln) for ln in p_src["text"].splitlines() if _norm_non_ws(ln)]
        pos_cursor = 0
        for s_ln in src_lines:
            idx_found = p_out["non_ws"].find(s_ln, pos_cursor)
            if idx_found < 0:
                other = next(
                    (sp["page"] for sp in all_src_pages if sp["page"] != src_pno and sp["non_ws"] and sp["non_ws"] in p_out["non_ws"]),
                    None,
                )
                if other is not None:
                    issues.append(
                        f"Page {out_pno}: wrong page order! Expected source page {src_pno}, but found content of source page {other}."
                    )
                else:
                    issues.append(
                        f"Page {out_pno} (source page {src_pno}): original text altered or missing after stamp ({s_ln[:40]!r})."
                    )
                break
            pos_cursor = idx_found + len(s_ln)
        if not _is_ordered_subsequence(p_src["numbers"], p_out["numbers"]):
            issues.append(
                f"Page {out_pno} (source page {src_pno}): numeric values altered/lost after stamp "
                f"(expected subsequence {p_src['numbers'][:10]}, got {p_out['numbers'][:12]})."
            )

    elif mode == "forms":
        # Mask out original widget rectangles on BOTH source and output so static text & numbers are checked strictly
        out_static = _extract_text_outside_rects(mod_doc.load_page(out_idx), p_src["widget_rects"])
        out_static_nw = _norm_non_ws(out_static)
        out_static_nums = _extract_number_tokens(out_static)
        if p_src["static_numbers"] != out_static_nums:
            issues.append(
                f"Page {out_pno} (source page {src_pno}): static numeric values outside form fields changed "
                f"({p_src['static_numbers'][:10]} -> {out_static_nums[:10]})."
            )
        if p_src["static_non_ws"] != out_static_nw:
            sim = difflib.SequenceMatcher(None, p_src["static_non_ws"], out_static_nw).ratio()
            if sim < 0.985:
                issues.append(
                    f"Page {out_pno} (source page {src_pno}): static page text outside form fields changed or wrong page order."
                )

    else:
        # Strict modes: `lossless`, `rotate`, `reorder`, `split`, `merge`, `crop`, `compress`, `auto`
        if p_src["numbers"] != p_out["numbers"]:
            other = next(
                (
                    sp["page"]
                    for sp in all_src_pages
                    if sp["page"] != src_pno and sp["non_ws"] and sp["non_ws"] == p_out["non_ws"]
                ),
                None,
            )
            if other is not None:
                issues.append(
                    f"Page {out_pno}: wrong page order! Expected source page {src_pno}, found content of source page {other}."
                )
            else:
                issues.append(
                    f"Page {out_pno} (source page {src_pno}): numeric content changed "
                    f"({p_src['numbers'][:10]} -> {p_out['numbers'][:10]})."
                )
        elif p_src["non_ws"] != p_out["non_ws"]:
            other = next(
                (
                    sp["page"]
                    for sp in all_src_pages
                    if sp["page"] != src_pno and sp["non_ws"] and sp["non_ws"] == p_out["non_ws"]
                ),
                None,
            )
            if other is not None:
                issues.append(
                    f"Page {out_pno}: wrong page order! Expected source page {src_pno}, found content of source page {other}."
                )
            elif c_src > 0 and c_out == 0:
                issues.append(
                    f"Page {out_pno} (source page {src_pno}): all {c_src} extractable character(s) disappeared."
                )
            else:
                sim = difflib.SequenceMatcher(None, p_src["non_ws"], p_out["non_ws"]).ratio()
                if sim < 0.995 or abs(c_src - c_out) >= 3:
                    drop_pct = ((c_src - c_out) / max(1, c_src)) * 100.0
                    issues.append(
                        f"Page {out_pno} (source page {src_pno}): text content modified or lost "
                        f"({c_src} -> {c_out} chars, similarity={sim:.3f}, delta={-drop_pct:+.1f}%)."
                    )

    # 3. Scanned / low-text page image-hash order & visual ink / spatial grid verification
    if c_src < 20 and not p_src["is_blank"]:
        if (
            mode not in ("compress", "crop", "stamp", "forms")
            and p_src.get("page_image_hashes")
            and p_out.get("page_image_hashes")
            and p_src["page_image_hashes"] != p_out["page_image_hashes"]
        ):
            other_scan = next(
                (
                    sp["page"]
                    for sp in all_src_pages
                    if sp["page"] != src_pno and sp.get("page_image_hashes") == p_out["page_image_hashes"]
                ),
                None,
            )
            if other_scan is not None:
                issues.append(
                    f"Page {out_pno}: wrong scanned page order! Expected source page {src_pno}, found image stream of source page {other_scan}."
                )
                return page_did_rotate

        rot_delta = (p_out["rotation"] - p_src["rotation"]) % 360
        src_sig = p_src["vis_sig"]
        if rot_delta != 0 or src_sig is None:
            if not orig_doc_cache:
                orig_doc_cache.append(fitz.open(orig_path))
            src_sig = _page_visual_signature(orig_doc_cache[0].load_page(src_pno - 1), extra_rotate=rot_delta)
        out_sig = p_out["vis_sig"]
        if out_sig is None:
            out_sig = _page_visual_signature(mod_doc.load_page(out_idx))

        if src_sig["ink_ratio"] >= 0.003 and out_sig["ink_ratio"] < src_sig["ink_ratio"] * 0.40:
            issues.append(
                f"Page {out_pno} (source page {src_pno}): visible scan/vector ink dropped sharply "
                f"({src_sig['ink_ratio']:.4f} -> {out_sig['ink_ratio']:.4f})."
            )
        elif mode not in ("crop", "stamp", "forms"):
            mean_grid_diff = sum(abs(a - b) for a, b in zip(src_sig["grid"], out_sig["grid"])) / 16.0
            if mean_grid_diff > 0.10:
                issues.append(
                    f"Page {out_pno} (source page {src_pno}): scanned/vector visual grid mismatch "
                    f"(diff={mean_grid_diff:.3f}; possible wrong page order or corrupted image)."
                )
            elif mean_grid_diff > 0.05:
                needs_review.append(
                    f"Page {out_pno}: minor visual grid shift (diff={mean_grid_diff:.3f}); inspect rendered PNG."
                )

    return page_did_rotate


def cmd_verify(args: argparse.Namespace) -> int:
    import pymupdf as fitz

    orig = Path(args.original).resolve()
    mod = Path(args.modified).resolve()
    if not orig.is_file():
        print(json.dumps({"status": "FAIL", "reason": f"Original PDF not found: {orig}"}, ensure_ascii=False))
        return 1
    if not mod.is_file() or mod.stat().st_size == 0:
        print(json.dumps({"status": "FAIL", "reason": f"Modified PDF missing or empty: {mod}"}, ensure_ascii=False))
        return 1

    s1 = _collect_doc_forensics(orig)
    s2 = _collect_doc_forensics(mod)

    mode = args.mode
    if mode == "auto":
        if args.expect_same_pages:
            mode = "lossless"
        elif args.pages:
            mode = "reorder"
        elif s1["pages"] == s2["pages"]:
            mode = "lossless"

    issues: list[str] = []
    warnings: list[str] = []
    needs_review: list[str] = []

    if s2["pages"] == 0:
        issues.append("Modified PDF has 0 pages.")

    # Handle `reformat` mode (page count allowed to change; strictly verify prose, section order, math, numbers, tail)
    if mode == "reformat":
        if s1["non_ws_chars"] >= 30:
            ratio = s2["non_ws_chars"] / max(1, s1["non_ws_chars"])
            if ratio < 0.88:
                issues.append(
                    f"Reformatted text dropped sharply: {s1['non_ws_chars']} -> {s2['non_ws_chars']} non-whitespace chars ({ratio * 100:.1f}%)."
                )
            elif ratio < 0.94:
                needs_review.append(
                    f"Reformatted text slightly shorter ({ratio * 100:.1f}% retained); verify no paragraphs were omitted."
                )

        # Check headings preservation AND relative ordering
        orig_headings = [h for p in s1["pages_info"] for h in p["headings"]]
        last_h_pos = -1
        for h in orig_headings[:30]:
            key = _norm_non_ws(h)[:18]
            if len(key) >= 4:
                pos = s2["full_non_ws"].find(key)
                if pos < 0:
                    issues.append(f"Heading missing after reformat: {h!r}")
                else:
                    if pos < last_h_pos:
                        issues.append(f"Heading/section order inverted after reformat at {h!r}.")
                    last_h_pos = max(last_h_pos, pos)

        # Check paragraph/page anchor ordering even when document has no formal headings!
        anchors: list[tuple[int, str]] = []
        for p_info in s1["pages_info"]:
            cand_lines = [
                _norm_non_ws(ln)
                for ln in p_info["text"].splitlines()
                if len(_norm_non_ws(ln)) >= 10 and not PAGE_NUM_LINE_RE.match(ln.strip())
            ]
            if cand_lines:
                anchors.append((p_info["page"], cand_lines[0][:20]))
        prev_anchor_pos = -1
        prev_anchor_page = 0
        for pno, anc in anchors:
            # Skip duplicate repeated running headers
            if sum(1 for _, a2 in anchors if a2 == anc) > 1:
                continue
            apos = s2["full_non_ws"].find(anc)
            if apos < 0:
                issues.append(f"Anchor sentence from source page {pno} missing after reformat: {anc!r}.")
            else:
                if apos < prev_anchor_pos:
                    issues.append(
                        f"Page/section order inverted after reformat: source page {pno} content appears before source page {prev_anchor_page}."
                    )
                prev_anchor_pos = apos
                prev_anchor_page = pno

        # Check math symbol preservation
        for sym, cnt in s1["math_symbols"].items():
            new_cnt = s2["math_symbols"].get(sym, 0)
            if new_cnt < cnt:
                issues.append(f"Math symbol {sym!r} count decreased: {cnt} -> {new_cnt}")

        # Strict numeric multiset audit (excluding standalone header/footer page-number lines)
        nums1 = _extract_number_tokens(s1["full_text"], strip_page_num_lines=True)
        nums2 = _extract_number_tokens(s2["full_text"], strip_page_num_lines=True)
        c1 = Counter(nums1)
        c2 = Counter(nums2)
        missing_nums: list[str] = []
        for tok, cnt in c1.items():
            if c2[tok] < cnt:
                missing_nums.append(f"{tok} (x{cnt - c2[tok]})")
        if missing_nums:
            issues.append(
                f"Numeric value(s) missing or altered after reformat: {missing_nums[:10]}."
            )

        # Check tail paragraph presence (detects premature truncation!)
        orig_lines = [
            _norm_non_ws(ln)
            for ln in s1["full_text"].splitlines()
            if len(_norm_non_ws(ln)) >= 8 and not PAGE_NUM_LINE_RE.match(ln.strip())
        ]
        if orig_lines:
            tail_probe = orig_lines[-1][-20:]
            if tail_probe not in s2["full_non_ws"]:
                issues.append(f"Tail paragraph content missing in reformatted PDF (expected ending {tail_probe!r}).")

        if s2["blank_pages"] > s1["blank_pages"]:
            issues.append(
                f"Unexpected blank page(s) introduced in reformatted PDF at page(s): {s2['blank_page_numbers']}."
            )

    elif mode == "merge":
        # Merge verification across primary + optional `--extra-originals` IN EXACT INPUT ORDER
        orig_paths = [orig]
        all_orig = [s1]
        if args.extra_originals:
            for ep in args.extra_originals:
                ep_path = Path(ep).resolve()
                if not ep_path.is_file():
                    issues.append(f"Extra original PDF not found: {ep_path}")
                else:
                    orig_paths.append(ep_path)
                    all_orig.append(_collect_doc_forensics(ep_path))

        exp_pages = sum(x["pages"] for x in all_orig)
        if args.extra_originals and s2["pages"] != exp_pages:
            issues.append(f"Merged page count {s2['pages']} != sum of inputs ({exp_pages}).")
        elif not args.extra_originals and s2["pages"] <= s1["pages"]:
            issues.append(
                f"Merge verification failed: output has {s2['pages']} page(s) vs first input {s1['pages']} page(s) (no second input merged or missing input file; pass --extra-originals)."
            )

        # Verify page-by-page content, numbers, order, and scan visuals across concatenated inputs!
        flat_expected: list[tuple[Path, dict[str, Any], list[dict[str, Any]]]] = []
        for o_path, o_forensics in zip(orig_paths, all_orig):
            for pg_info in o_forensics["pages_info"]:
                flat_expected.append((o_path, pg_info, o_forensics["pages_info"]))

        mod_doc = fitz.open(mod)
        try:
            for out_idx in range(min(len(flat_expected), s2["pages"])):
                o_path, p_src, doc_pages = flat_expected[out_idx]
                p_out = s2["pages_info"][out_idx]
                cache_holder: list[Any] = []
                try:
                    _compare_exact_or_stamped_page(
                        p_src,
                        p_out,
                        src_pno=p_src["page"],
                        out_pno=out_idx + 1,
                        mode="merge",
                        all_src_pages=doc_pages,
                        mod_doc=mod_doc,
                        out_idx=out_idx,
                        orig_doc_cache=cache_holder,
                        orig_path=o_path,
                        issues=issues,
                        needs_review=needs_review,
                    )
                finally:
                    if cache_holder:
                        cache_holder[0].close()
        finally:
            mod_doc.close()

        exp_bookmarks = sum(x["bookmarks_count"] for x in all_orig)
        if s2["bookmarks_count"] < exp_bookmarks:
            issues.append(f"Merged bookmarks lost: expected >= {exp_bookmarks}, got {s2['bookmarks_count']}.")

        exp_fields = sum(x["doc_form_fields"] for x in all_orig)
        if s2["doc_form_fields"] < exp_fields and not args.allow_flattened:
            issues.append(f"Merged Catalog /AcroForm fields lost: expected >= {exp_fields}, got {s2['doc_form_fields']}.")

        exp_links = sum(x["internal_links"] for x in all_orig)
        if s2["internal_links"] < exp_links:
            issues.append(f"Merged internal links lost: expected >= {exp_links}, got {s2['internal_links']}.")

    else:
        # Page-mapped modes: `lossless`, `rotate`, `reorder`, `split`, `stamp`, `crop`, `compress`, `forms`, `auto`
        same_page_modes = {"lossless", "rotate", "stamp", "crop", "compress", "forms"}
        if (mode in same_page_modes or args.expect_same_pages) and s1["pages"] != s2["pages"]:
            issues.append(f"Page count changed unexpectedly for mode '{mode}': {s1['pages']} -> {s2['pages']}.")

        # Build `(src_0_idx, out_0_idx)` mapping
        page_pairs: list[tuple[int, int]] = []
        kept_src_set: set[int] = set()
        rotate_target_indices: set[int] | None = None

        if mode in same_page_modes:
            limit_n = min(s1["pages"], s2["pages"])
            page_pairs = [(i, i) for i in range(limit_n)]
            kept_src_set = set(range(limit_n))
            if mode == "rotate" and args.pages:
                try:
                    rotate_target_indices = set(parse_page_spec(args.pages, s1["pages"]))
                except ValueError as exc:
                    issues.append(f"Invalid --pages target for rotate: {exc}")
        elif args.pages:
            try:
                mapped_src = parse_page_spec(args.pages, s1["pages"])
                if len(mapped_src) != s2["pages"]:
                    issues.append(
                        f"--pages spec selects {len(mapped_src)} page(s), but modified PDF has {s2['pages']} page(s)."
                    )
                for out_idx, src_idx in enumerate(mapped_src[: s2["pages"]]):
                    page_pairs.append((src_idx, out_idx))
                    kept_src_set.add(src_idx)
            except ValueError as exc:
                issues.append(f"Invalid --pages mapping: {exc}")
        elif s1["pages"] == s2["pages"] and mode not in ("reorder", "split"):
            limit_n = min(s1["pages"], s2["pages"])
            page_pairs = [(i, i) for i in range(limit_n)]
            kept_src_set = set(range(limit_n))
        elif mode in ("split", "reorder", "auto"):
            # Fingerprint-match output pages back to source pages by exact text+numbers (or visual grid for scans)
            used_src: set[int] = set()
            unmatched_out: list[int] = []
            for out_idx, out_p in enumerate(s2["pages_info"]):
                best_src = None
                if out_p["non_ws_chars"] > 0:
                    for src_idx, src_p in enumerate(s1["pages_info"]):
                        if src_p["non_ws"] == out_p["non_ws"] and src_p["numbers"] == out_p["numbers"] and src_idx not in used_src:
                            best_src = src_idx
                            break
                    if best_src is None:
                        for src_idx, src_p in enumerate(s1["pages_info"]):
                            if src_p["non_ws"] == out_p["non_ws"] and src_p["numbers"] == out_p["numbers"]:
                                best_src = src_idx
                                break
                elif out_p["is_blank"]:
                    for src_idx, src_p in enumerate(s1["pages_info"]):
                        if src_p["is_blank"] and src_idx not in used_src:
                            best_src = src_idx
                            break
                elif out_p["vis_sig"] is not None:
                    for src_idx, src_p in enumerate(s1["pages_info"]):
                        if src_p["vis_sig"] is not None and src_idx not in used_src:
                            diff = sum(abs(a - b) for a, b in zip(src_p["vis_sig"]["grid"], out_p["vis_sig"]["grid"])) / 16.0
                            if diff <= 0.05:
                                best_src = src_idx
                                break
                if best_src is not None:
                    used_src.add(best_src)
                    page_pairs.append((best_src, out_idx))
                    kept_src_set.add(best_src)
                else:
                    unmatched_out.append(out_idx + 1)

            if unmatched_out:
                issues.append(
                    f"Output page(s) {unmatched_out} do not match any source page (content/numbers modified or corrupted)."
                )
            else:
                matched_seq = [src_i + 1 for src_i, _ in page_pairs]
                is_strictly_increasing = all(matched_seq[k] < matched_seq[k + 1] for k in range(len(matched_seq) - 1))
                if mode in ("split", "auto") and not is_strictly_increasing:
                    issues.append(
                        f"Wrong page order detected ({matched_seq}); pass explicit `--mode reorder --pages <spec>` if reordering was intended."
                    )
                elif mode == "reorder" and matched_seq != list(range(1, len(matched_seq) + 1)):
                    needs_review.append(
                        f"Reordered page sequence detected as {matched_seq}, but `--pages` was not passed to confirm intended target order."
                    )

        # Per-page forensic comparisons across `page_pairs`
        orig_doc_cache: list[Any] = []
        mod_doc = fitz.open(mod)
        rotated_pages_confirmed = 0
        try:
            for src_idx, out_idx in page_pairs:
                req_rot = False
                if mode == "rotate" and rotate_target_indices is not None:
                    if src_idx in rotate_target_indices:
                        req_rot = True
                    else:
                        non_target_delta = (s2["pages_info"][out_idx]["rotation"] - s1["pages_info"][src_idx]["rotation"]) % 360
                        if non_target_delta != 0:
                            issues.append(
                                f"Page {out_idx + 1}: non-target page rotated unexpectedly by {non_target_delta}deg."
                            )
                elif mode == "rotate" and args.pages and args.pages.strip().lower() == "all" and args.angle != 0:
                    # Note: `--pages` defaults to None in `verify`; only when explicitly passed as "all" require every page
                    pass

                did_rot = _compare_exact_or_stamped_page(
                    s1["pages_info"][src_idx],
                    s2["pages_info"][out_idx],
                    src_pno=src_idx + 1,
                    out_pno=out_idx + 1,
                    mode=mode,
                    all_src_pages=s1["pages_info"],
                    mod_doc=mod_doc,
                    out_idx=out_idx,
                    orig_doc_cache=orig_doc_cache,
                    orig_path=orig,
                    issues=issues,
                    needs_review=needs_review,
                    expected_angle=args.angle,
                    require_exact_rotation=req_rot,
                )
                if did_rot:
                    rotated_pages_confirmed += 1
        finally:
            mod_doc.close()
            if orig_doc_cache:
                orig_doc_cache[0].close()

        # Catch mode=='stamp' where 0 pages gained any watermark/header/footer/page-number text or vector/image overlay!
        if mode == "stamp" and len(page_pairs) > 0:
            any_stamp_added = False
            for src_idx, out_idx in page_pairs:
                ps_i = s1["pages_info"][src_idx]
                po_i = s2["pages_info"][out_idx]
                if (
                    po_i["non_ws"] != ps_i["non_ws"]
                    or po_i["drawings"] > ps_i["drawings"]
                    or po_i["images"] > ps_i["images"]
                ):
                    any_stamp_added = True
                    break
            if not any_stamp_added:
                issues.append(
                    "Stamp verification failed: modified PDF contains no added watermark, header/footer, page numbers, or graphic overlay relative to original PDF."
                )

        # Catch Bug #3: mode=='rotate' (with or without --angle) where 0 pages actually rotated!
        if mode == "rotate" and len(page_pairs) > 0 and rotated_pages_confirmed == 0:
            if args.angle != 0:
                issues.append(
                    f"Rotation verification failed: specified rotation angle {args.angle}deg, but 0 pages were actually rotated."
                )
            else:
                issues.append(
                    "Rotation verification failed: mode 'rotate' specified, but 0 pages changed rotation relative to original PDF."
                )

        # 4. Interactive structure checks (Bookmarks, Internal Links, Catalog `/AcroForm` Fields, Page Widgets)
        if mode in same_page_modes or (s1["pages"] == s2["pages"] and len(page_pairs) == s1["pages"] and [s for s, _ in page_pairs] == list(range(s1["pages"]))):
            if s1["bookmarks_count"] > 0 and s2["bookmarks_count"] < s1["bookmarks_count"]:
                issues.append(
                    f"Bookmarks lost: {s1['bookmarks_count']} -> {s2['bookmarks_count']}."
                )
            if s1["internal_links"] > 0 and s2["internal_links"] < s1["internal_links"]:
                issues.append(
                    f"Internal links lost: {s1['internal_links']} -> {s2['internal_links']}."
                )
            if not args.allow_flattened:
                if s1["doc_form_fields"] > 0 and s2["doc_form_fields"] < s1["doc_form_fields"]:
                    issues.append(
                        f"Document-level Catalog /AcroForm fields lost: {s1['doc_form_fields']} -> {s2['doc_form_fields']}."
                    )
                if s1["page_widgets"] > 0 and s2["page_widgets"] < s1["page_widgets"]:
                    issues.append(
                        f"Interactive page widgets lost: {s1['page_widgets']} -> {s2['page_widgets']} (pass --allow-flattened if intentionally baked)."
                    )
            else:
                for p_idx, p_src in enumerate(s1["pages_info"]):
                    if p_idx >= len(s2["pages_info"]):
                        break
                    for fname, fval in p_src["widget_values"].items():
                        s_val = str(fval or "").strip()
                        if s_val and s_val.lower() not in ("off", "false", "yes", "true"):
                            if _norm_non_ws(s_val) not in s2["pages_info"][p_idx]["non_ws"]:
                                issues.append(
                                    f"Page {p_idx + 1}: flattened form value {s_val!r} (field '{fname}') missing from baked page text."
                                )
        elif kept_src_set:
            # Subset / reorder / duplicate-page mode: check bookmarks, links, & widgets across `page_pairs`!
            kept_1based = {i + 1 for i in kept_src_set}
            exp_toc = sum(1 for _lvl, _title, pno in s1["bookmarks"] if pno in kept_1based)
            if exp_toc > 0 and s2["bookmarks_count"] < exp_toc:
                issues.append(
                    f"Bookmarks targeting kept pages lost: expected >= {exp_toc}, got {s2['bookmarks_count']}."
                )
            exp_links = sum(
                1
                for src_idx, _out_idx in page_pairs
                for (tgt_p,) in s1["pages_info"][src_idx]["goto_links"]
                if tgt_p is not None and tgt_p in kept_src_set
            )
            if exp_links > 0 and s2["internal_links"] < exp_links:
                issues.append(
                    f"Internal links between kept pages lost: expected >= {exp_links}, got {s2['internal_links']}."
                )
            exp_widgets = sum(s1["pages_info"][src_idx]["widgets"] for src_idx, _out_idx in page_pairs)
            if not args.allow_flattened:
                if exp_widgets > 0 and s2["page_widgets"] < exp_widgets:
                    issues.append(
                        f"Interactive widgets on kept pages lost: expected >= {exp_widgets}, got {s2['page_widgets']}."
                    )
                if exp_widgets > 0 and s1["doc_form_fields"] > 0 and s2["doc_form_fields"] < exp_widgets:
                    issues.append(
                        f"Document-level Catalog /AcroForm fields incomplete after {mode}: expected >= {exp_widgets}, got {s2['doc_form_fields']}."
                    )

        # 5. Global math symbol retention for full-document operations
        if kept_src_set == set(range(s1["pages"])) and mode != "crop":
            for sym, cnt in s1["math_symbols"].items():
                new_cnt = s2["math_symbols"].get(sym, 0)
                if new_cnt < cnt:
                    issues.append(f"Math symbol {sym!r} count decreased: {cnt} -> {new_cnt}.")

    if issues:
        status = "FAIL"
    elif needs_review:
        status = "NEEDS_REVIEW"
    else:
        status = "PASS"

    summary_orig = {k: v for k, v in s1.items() if k not in ("pages_info", "full_text", "full_non_ws", "bookmarks")}
    summary_mod = {k: v for k, v in s2.items() if k not in ("pages_info", "full_text", "full_non_ws", "bookmarks")}

    print(json.dumps({
        "status": status,
        "mode_used": mode,
        "original": summary_orig,
        "modified": summary_mod,
        "issues": issues,
        "needs_review": needs_review,
        "warnings": warnings,
    }, ensure_ascii=False, indent=2))

    if status == "PASS":
        return 0
    if status == "NEEDS_REVIEW" and args.allow_review:
        return 0
    return 1


# ---------------------------------------------------------------------------
# Module 2: Automated Geometric Layout QA (`check-layout`)
# ---------------------------------------------------------------------------

def analyze_pdf_layout(
    pdf_path: Path,
    *,
    safe_margin_mm: float = 10.0,
    bleed_mm: float = 3.0,
) -> dict[str, Any]:
    """Inspect a PDF for text overlaps, margin bleed/clipping, orphan headings, table rules, and abnormal gaps."""
    import pymupdf as fitz

    bleed_pt = bleed_mm * 72.0 / 25.4
    safe_pt = safe_margin_mm * 72.0 / 25.4

    doc = fitz.open(pdf_path)
    text_overlaps: list[dict[str, Any]] = []
    margin_bleeds: list[dict[str, Any]] = []
    orphan_headings: list[dict[str, Any]] = []
    table_issues: list[dict[str, Any]] = []
    whitespace_anomalies: list[dict[str, Any]] = []
    hf_conflicts: list[dict[str, Any]] = []
    font_issues: list[dict[str, Any]] = []
    merged_heading_body: list[dict[str, Any]] = []

    try:
        total_pages = doc.page_count
        prev_page_had_bottom_table = False

        for idx in range(total_pages):
            pg = doc.load_page(idx)
            pno = idx + 1
            rect = pg.rect
            w_pt, h_pt = rect.width, rect.height

            d_dict = pg.get_text("dict")
            lines_meta: list[dict[str, Any]] = []
            for blk in d_dict.get("blocks", []):
                if blk.get("type") != 0:
                    continue
                for ln in blk.get("lines", []):
                    spans = ln.get("spans", [])
                    txt = "".join(sp.get("text", "") for sp in spans).strip()
                    if not txt:
                        continue
                    lb = fitz.Rect(ln["bbox"])
                    if lb.is_empty or lb.width < 1.0 or lb.height < 1.0:
                        continue
                    max_sz = max((float(sp.get("size") or 10.0) for sp in spans), default=10.0)
                    is_bold = any("bold" in str(sp.get("font", "")).lower() or "hei" in str(sp.get("font", "")).lower() for sp in spans)
                    if "\ufffd" in txt or "\uf000" in txt:
                        font_issues.append({
                            "page": pno,
                            "kind": "tofu_or_garbled_glyph",
                            "text": txt[:60],
                        })
                    lines_meta.append({
                        "bbox": lb,
                        "text": txt,
                        "size": max_sz,
                        "bold": is_bold,
                    })

            lines_meta.sort(key=lambda x: (x["bbox"].y0, x["bbox"].x0))
            raw_drws = pg.get_drawings()
            short_fraction_bars: list[tuple[float, float, float]] = []
            for d in raw_drws:
                dr = d.get("rect")
                if dr:
                    rr = fitz.Rect(dr)
                    if 3.0 <= rr.width <= 240.0 and rr.height <= 3.0:
                        short_fraction_bars.append(((rr.y0 + rr.y1) / 2.0, rr.x0, rr.x1))

            # 1. Pairwise text line collision / overlap detection
            for i in range(len(lines_meta)):
                a = lines_meta[i]
                ra = a["bbox"]
                # Shrink vertical bbox by 18% top/bottom to account for normal CJK/Latin font ascender/descender leading overlap
                ya_pad = ra.height * 0.18
                ra_core = fitz.Rect(ra.x0 + 0.5, ra.y0 + ya_pad, ra.x1 - 0.5, ra.y1 - ya_pad)
                if ra_core.is_empty or ra_core.width <= 1 or ra_core.height <= 1:
                    continue

                for j in range(i + 1, len(lines_meta)):
                    b = lines_meta[j]
                    rb = b["bbox"]
                    if rb.y0 > ra.y1 + 2.0:
                        break
                    yb_pad = rb.height * 0.18
                    rb_core = fitz.Rect(rb.x0 + 0.5, rb.y0 + yb_pad, rb.x1 - 0.5, rb.y1 - yb_pad)
                    if rb_core.is_empty or rb_core.width <= 1 or rb_core.height <= 1:
                        continue

                    inter = ra_core & rb_core
                    if inter.is_empty or inter.width <= 1.0 or inter.height <= 1.0:
                        continue

                    # Exclude legitimate sub/superscripts (noticeably smaller font adjacent to math symbol)
                    sz_ratio = min(a["size"], b["size"]) / max(a["size"], b["size"], 0.1)
                    if sz_ratio < 0.78 and min(len(a["text"]), len(b["text"])) <= 4:
                        continue

                    # Exclude vertical math fractions (numerator above horizontal fraction bar, denominator below)
                    cy_a = (ra.y0 + ra.y1) / 2.0
                    cy_b = (rb.y0 + rb.y1) / 2.0
                    if abs(cy_b - cy_a) >= 4.0 and any(
                        min(cy_a, cy_b) - 1.5 <= fy <= max(cy_a, cy_b) + 1.5
                        and fx0 <= inter.x1 + 4.0
                        and fx1 >= inter.x0 - 4.0
                        for fy, fx0, fx1 in short_fraction_bars
                    ):
                        continue

                    min_area = min(ra_core.width * ra_core.height, rb_core.width * rb_core.height)
                    ov_ratio = (inter.width * inter.height) / max(1.0, min_area)
                    if ov_ratio > 0.35:
                        text_overlaps.append({
                            "page": pno,
                            "overlap_ratio": round(ov_ratio, 2),
                            "text_a": a["text"][:50],
                            "text_b": b["text"][:50],
                            "bbox": [round(inter.x0, 1), round(inter.y0, 1), round(inter.x1, 1), round(inter.y1, 1)],
                        })

            # 2. Page-edge clipping & margin bleed detection (lines + images + vector drawings) & header/footer collision
            hf_band = 44.0
            top_hf_lines = [lm for lm in lines_meta if lm["bbox"].y1 <= hf_band]
            bot_hf_lines = [lm for lm in lines_meta if lm["bbox"].y0 >= h_pt - hf_band]
            for lm in lines_meta:
                rb = lm["bbox"]
                in_hf = (rb.y1 <= hf_band) or (rb.y0 >= h_pt - hf_band)
                if not in_hf:
                    for hf_lm in top_hf_lines + bot_hf_lines:
                        inter_hf = rb & hf_lm["bbox"]
                        if not inter_hf.is_empty and inter_hf.width > 2.0 and inter_hf.height > 1.5:
                            hf_conflicts.append({
                                "page": pno,
                                "body_text": lm["text"][:50],
                                "hf_text": hf_lm["text"][:50],
                            })
                    # Check if a single visual line fuses a numbered section heading with a full body sentence
                    m_fused = re.match(
                        r"^((?:第[一二三四五六七八九十百\d]+[章节]|[一二三四五六七八九十]+[、.．]|\d+(?:\.\d+){0,2}[、.．\s])\s*[\u4e00-\u9fffA-Za-z0-9]{2,18})\s{2,}(\S.{14,}[。；])$",
                        lm["text"].strip(),
                    )
                    if m_fused:
                        merged_heading_body.append({
                            "page": pno,
                            "heading_part": m_fused.group(1),
                            "body_preview": m_fused.group(2)[:50],
                        })
                if rb.x0 < rect.x0 + bleed_pt or rb.x1 > rect.x1 - bleed_pt or rb.y0 < rect.y0 + bleed_pt or rb.y1 > rect.y1 - bleed_pt:
                    margin_bleeds.append({
                        "page": pno,
                        "severity": "error",
                        "kind": "page_edge_clipping",
                        "text": lm["text"][:60],
                        "bbox": [round(rb.x0, 1), round(rb.y0, 1), round(rb.x1, 1), round(rb.y1, 1)],
                        "page_size": [round(w_pt, 1), round(h_pt, 1)],
                    })
                elif not in_hf and (rb.x0 < rect.x0 + safe_pt or rb.x1 > rect.x1 - safe_pt):
                    margin_bleeds.append({
                        "page": pno,
                        "severity": "warning",
                        "kind": "safe_margin_overflow",
                        "text": lm["text"][:60],
                        "bbox": [round(rb.x0, 1), round(rb.y0, 1), round(rb.x1, 1), round(rb.y1, 1)],
                    })

            # Check embedded image bounding boxes against page edges / margins (skip full-page scanned background images)
            for im_info in pg.get_image_info(xrefs=False):
                ib = fitz.Rect(im_info["bbox"])
                is_full_bleed_scan = (ib.width >= w_pt * 0.96 and ib.height >= h_pt * 0.96)
                if is_full_bleed_scan:
                    continue
                if ib.x0 < rect.x0 - 1.0 or ib.x1 > rect.x1 + 1.0 or ib.y0 < rect.y0 - 1.0 or ib.y1 > rect.y1 + 1.0:
                    margin_bleeds.append({
                        "page": pno,
                        "severity": "error",
                        "kind": "image_page_edge_overflow",
                        "bbox": [round(ib.x0, 1), round(ib.y0, 1), round(ib.x1, 1), round(ib.y1, 1)],
                    })
                elif ib.x0 < rect.x0 + safe_pt - 2.0 or ib.x1 > rect.x1 - safe_pt + 2.0:
                    margin_bleeds.append({
                        "page": pno,
                        "severity": "warning",
                        "kind": "image_margin_overflow",
                        "bbox": [round(ib.x0, 1), round(ib.y0, 1), round(ib.x1, 1), round(ib.y1, 1)],
                    })

            # Inspect horizontal rules for three-line tables & drawing bleed
            drws = raw_drws
            h_rules: list[tuple[float, float, float, float]] = []  # (y, x0, x1, stroke_width)
            for d in drws:
                dr = d.get("rect")
                if not dr:
                    continue
                r_obj = fitz.Rect(dr)
                if r_obj.x0 < rect.x0 - 1.0 or r_obj.x1 > rect.x1 + 1.0:
                    margin_bleeds.append({
                        "page": pno,
                        "severity": "error",
                        "kind": "drawing_overflow",
                        "bbox": [round(r_obj.x0, 1), round(r_obj.y0, 1), round(r_obj.x1, 1), round(r_obj.y1, 1)],
                    })
                if r_obj.width >= 60.0 and r_obj.height <= 3.5:
                    y_mid = (r_obj.y0 + r_obj.y1) / 2.0
                    sw = float(d.get("width") or max(0.4, r_obj.height))
                    # Deduplicate nearly identical y rules within 1.5pt
                    if not any(abs(y_mid - ey) <= 1.5 and abs(r_obj.x0 - ex0) <= 5.0 for ey, ex0, _ex1, _esw in h_rules):
                        h_rules.append((y_mid, r_obj.x0, r_obj.x1, sw))

            h_rules.sort(key=lambda t: t[0])

            # 3. Three-line table & cross-page table checks
            # Group horizontal rules sharing similar [x0, x1] span into table candidates
            used_r: set[int] = set()
            page_has_bottom_table = False
            page_has_top_table_rule = False
            for r_i, (y0, x0, x1, sw0) in enumerate(h_rules):
                if y0 <= 115.0:
                    page_has_top_table_rule = True
                if y0 >= h_pt - 115.0:
                    page_has_bottom_table = True
                if r_i in used_r:
                    continue
                grp = [(y0, x0, x1, sw0)]
                used_r.add(r_i)
                for r_j in range(r_i + 1, len(h_rules)):
                    yj, x0j, x1j, swj = h_rules[r_j]
                    if abs(x0j - x0) <= 8.0 and abs(x1j - x1) <= 8.0 and (yj - grp[-1][0]) <= 260.0:
                        grp.append((yj, x0j, x1j, swj))
                        used_r.add(r_j)
                # If a table span has >= 2 text rows inside [grp[0].y, grp[-1].y] (header + data)
                # yet ONLY 2 horizontal rules (top & bottom, missing header divider!), flag it!
                if len(grp) == 2 and (grp[1][0] - grp[0][0]) >= 34.0:
                    rows_inside = {
                        round(lm["bbox"].y0 / 6.0)
                        for lm in lines_meta
                        if grp[0][0] - 2.0 <= lm["bbox"].y0 <= grp[1][0] + 2.0
                        and lm["bbox"].x0 >= x0 - 10.0
                        and lm["bbox"].x1 <= x1 + 10.0
                    }
                    if len(rows_inside) >= 2 and not (prev_page_had_bottom_table and grp[0][0] <= 115.0):
                        table_issues.append({
                            "page": pno,
                            "kind": "missing_header_divider_rule",
                            "detail": f"Three-line table between y={grp[0][0]:.1f}..{grp[1][0]:.1f} has {len(rows_inside)} rows but only 2 horizontal rules (missing 0.6pt header bottom line).",
                        })

            if prev_page_had_bottom_table and not page_has_top_table_rule:
                # Check if top of current page continues tabular columns without a top rule
                top_body = [lm for lm in lines_meta if hf_band < lm["bbox"].y0 < 120.0]
                if len(top_body) >= 3 and len({round(lm["bbox"].y0 / 4.0) for lm in top_body}) == 1:
                    table_issues.append({
                        "page": pno,
                        "kind": "unframed_cross_page_table_continuation",
                        "detail": "Cross-page table continuation at top of page lacks a top horizontal rule / repeated header.",
                    })
            prev_page_had_bottom_table = page_has_bottom_table

            # 4. Orphan heading at bottom of page
            body_lines = [lm for lm in lines_meta if hf_band < lm["bbox"].y0 and lm["bbox"].y1 < h_pt - hf_band]
            if body_lines and idx < total_pages - 1:
                median_sz = sorted(lm["size"] for lm in body_lines)[len(body_lines) // 2]
                last_ln = body_lines[-1]
                is_heading = (
                    (last_ln["size"] >= median_sz + 1.3 or last_ln["bold"])
                    and HEADING_LINE_RE.match(last_ln["text"]) is not None
                    and len(last_ln["text"]) <= 75
                )
                if is_heading and last_ln["bbox"].y0 >= h_pt * 0.75:
                    orphan_headings.append({
                        "page": pno,
                        "heading": last_ln["text"],
                        "y_pt": round(last_ln["bbox"].y0, 1),
                        "page_height_pt": round(h_pt, 1),
                    })

            # 5. Blank page & abnormal vertical whitespace gap check
            imgs = pg.get_images(full=False)
            widgets = list(pg.widgets() or [])
            if not lines_meta and not imgs and not drws and not widgets:
                whitespace_anomalies.append({
                    "page": pno,
                    "kind": "blank_page",
                    "detail": "Page contains no text, images, drawings, or widgets.",
                })
            elif len(body_lines) >= 2 and idx < total_pages - 1:
                # Merge overlapping/same-row intervals and check max empty vertical gap
                intervals = sorted((lm["bbox"].y0, lm["bbox"].y1) for lm in body_lines)
                for d in drws:
                    if d.get("rect"):
                        rr = fitz.Rect(d["rect"])
                        if hf_band < rr.y0 and rr.y1 < h_pt - hf_band:
                            intervals.append((rr.y0, rr.y1))
                for im_info in pg.get_image_info(xrefs=False):
                    rr = fitz.Rect(im_info["bbox"])
                    intervals.append((rr.y0, rr.y1))
                intervals.sort()
                merged_iv: list[list[float]] = []
                for s_y, e_y in intervals:
                    if not merged_iv or s_y > merged_iv[-1][1] + 2.0:
                        merged_iv.append([s_y, e_y])
                    else:
                        merged_iv[-1][1] = max(merged_iv[-1][1], e_y)
                for k in range(len(merged_iv) - 1):
                    gap = merged_iv[k + 1][0] - merged_iv[k][1]
                    if gap > h_pt * 0.42:
                        whitespace_anomalies.append({
                            "page": pno,
                            "kind": "large_midpage_gap",
                            "gap_pt": round(gap, 1),
                            "gap_ratio": round(gap / h_pt, 2),
                        })
    finally:
        doc.close()

    hard_bleeds = [b for b in margin_bleeds if b["severity"] == "error"]
    blank_anoms = [w for w in whitespace_anomalies if w["kind"] == "blank_page"]
    has_errors = bool(
        text_overlaps or hard_bleeds or orphan_headings or table_issues
        or blank_anoms or hf_conflicts or font_issues or merged_heading_body
    )
    has_warnings = bool(margin_bleeds or whitespace_anomalies)

    status = "FAIL" if has_errors else ("WARN" if has_warnings else "PASS")
    return {
        "status": status,
        "file": str(pdf_path),
        "text_overlaps": text_overlaps,
        "margin_bleeds": margin_bleeds,
        "orphan_headings": orphan_headings,
        "table_issues": table_issues,
        "whitespace_anomalies": whitespace_anomalies,
        "hf_conflicts": hf_conflicts,
        "font_issues": font_issues,
        "merged_heading_body": merged_heading_body,
    }


def cmd_check_layout(args: argparse.Namespace) -> int:
    pdf_path = Path(args.input).resolve()
    if not pdf_path.is_file():
        print(f"ERROR: PDF not found: {pdf_path}", file=sys.stderr)
        return 2
    report = analyze_pdf_layout(
        pdf_path,
        safe_margin_mm=args.safe_margin_mm,
        bleed_mm=args.bleed_mm,
    )
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["status"] in ("PASS", "WARN") else 1


# ---------------------------------------------------------------------------
# Module 1: STEM Math & Physics Formula & Pedagogy QA (`check-stem`)
# ---------------------------------------------------------------------------

TYPST_RESERVED_WORDS = {
    "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
    "sinh", "cosh", "tanh", "ln", "log", "lg", "exp", "lim", "sup", "inf", "max", "min",
    "det", "dim", "gcd", "hom", "ker", "Pr", "arg", "deg",
    "sum", "prod", "int", "oint", "sqrt", "root", "frac", "vec", "mat", "cases",
    "quad", "wide", "thin", "med", "thick", "space", "dif", "partial", "nabla",
    "upright", "italic", "bold", "serif", "sans", "mono", "cal", "frak", "bb",
    "in", "notin", "subset", "supset", "cup", "cap", "approx", "equiv", "prop",
    "times", "div", "cdot", "dots", "cdots", "ldots", "vdots", "pm", "mp", "le", "ge",
    "leq", "geq", "neq", "to", "arrow", "rightarrow", "leftarrow", "Rightarrow",
    "infinity", "infty", "oo", "hat", "bar", "tilde", "dot", "ddot", "overline", "underline",
    "perp", "parallel", "star", "ast", "prime", "ell", "hbar", "emptyset", "nothing",
    "plus", "minus", "circ", "bullet", "oplus", "ominus", "otimes",
    "ii", "jj", "kk", "NN", "ZZ", "QQ", "RR", "CC",
    "text", "abs", "norm", "floor", "ceil", "round", "and", "or", "if", "else",
    "true", "false", "auto", "none",
}

KNOWN_GREEK_NAMES = {
    "alpha", "beta", "gamma", "delta", "epsilon", "varepsilon", "zeta", "eta",
    "theta", "vartheta", "iota", "kappa", "lambda", "mu", "nu", "xi", "pi",
    "rho", "sigma", "tau", "upsilon", "phi", "varphi", "chi", "psi", "omega",
    "Alpha", "Beta", "Gamma", "Delta", "Theta", "Lambda", "Xi", "Pi", "Sigma",
    "Upsilon", "Phi", "Psi", "Omega",
}

UNIT_KEYWORDS = {
    "m", "mm", "cm", "km", "nm", "um", "μm", "s", "ms", "min", "h", "Hz", "kHz", "MHz",
    "kg", "g", "mg", "t", "N", "kN", "MN", "Pa", "kPa", "MPa", "GPa", "bar", "atm",
    "J", "kJ", "MJ", "eV", "W", "kW", "MW", "K", "℃", "°C", "mol", "A", "mA", "V", "kV",
    "Ω", "ohm", "C", "F", "T", "Wb", "H", "rad", "deg", "°", "N·m", "kN·m", "J/K",
}

DIMENSIONAL_NOUNS = (
    "跨度", "长度", "宽度", "高度", "厚度", "直径", "半径", "距离", "位移", "挠度",
    "面积", "体积", "二次矩", "惯性矩", "截面模量", "载荷", "集中力", "分布力", "剪力", "轴力",
    "弯矩", "扭矩", "力矩", "应力", "正应力", "切应力", "压强", "压力", "弹性模量", "切变模量",
    "速度", "角速度", "加速度", "质量", "密度", "温度", "热量", "内能", "焓", "熵",
    "功", "功率", "能量", "动能", "势能", "玻尔兹曼常数", "气体常数", "普朗克常数",
    "刚度", "阻尼", "频率", "周期", "电压", "电流", "电阻", "电容", "电感", "磁感应强度",
)

DIMENSIONLESS_HINTS = ("无量纲", "系数", "泊松比", "应变", "效率", "比值", "编号", "序号", "次数", "个数", "绝热指数", "比热比")

# 理工科标准物理量符号参考知识库（仅用于提示精确规范释义及校验已知错误单位，绝不凭空篡改原文！）
STANDARD_STEM_SYMBOLS: dict[str, tuple[str, tuple[str, ...]]] = {
    "k_B": ("玻尔兹曼常量（或玻尔兹曼常数）", ("J/K", "J·K", "eV/K")),
    "C_V,m": ("定容摩尔热容", ("J/(mol·K)", "J·mol", "J/mol")),
    "C_p,m": ("定压摩尔热容", ("J/(mol·K)", "J·mol", "J/mol")),
    "p_ext": ("外界压强（或外压）", ("Pa", "kPa", "MPa", "atm", "bar")),
    "γ": ("比热比（或绝热指数）", ("无量纲",)),
    "gamma": ("比热比（或绝热指数）", ("无量纲",)),
    "N_A": ("阿伏伽德罗常量", ("mol", "1/mol")),
    "ε_0": ("真空介电常量", ("F/m", "C^2")),
    "varepsilon_0": ("真空介电常量", ("F/m", "C^2")),
    "μ_0": ("真空磁导率", ("H/m", "N/A", "T·m/A")),
    "mu_0": ("真空磁导率", ("H/m", "N/A", "T·m/A")),
}

TENSOR_INDEX_PAIRS = {"ij", "ji", "jk", "kj", "kl", "lk", "mn", "nm", "pq", "qp"}

UNQUOTED_SUB_RE = re.compile(
    r"\b([A-Za-z]+)_([A-Za-z]{2,})\b(?!\s*\()"
)


def _extract_docx_stem_source(docx_path: Path) -> str:
    """零依赖从 Word (.docx) 中提取正文段落、表格表头及完整还原的 OMML (<m:oMath>) 公式表达式（转为 $...$ 供 STEM 审计）。"""
    import xml.etree.ElementTree as ET
    import zipfile

    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    m_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"

    def _lname(tag: str) -> str:
        return tag.rsplit("}", 1)[-1] if "}" in tag else tag

    def _omml_to_math_str(el: ET.Element) -> str:
        ln = _lname(el.tag)
        if ln == "t" and el.tag.startswith(f"{{{m_ns}}}"):
            return el.text or ""
        if ln == "f":
            num = el.find(f"{{{m_ns}}}num")
            den = el.find(f"{{{m_ns}}}den")
            n_s = _omml_to_math_str(num).strip() if num is not None else ""
            d_s = _omml_to_math_str(den).strip() if den is not None else ""
            return f" ({n_s}) / ({d_s}) "
        if ln == "sSub":
            e = el.find(f"{{{m_ns}}}e")
            sub = el.find(f"{{{m_ns}}}sub")
            b_s = _omml_to_math_str(e).strip() if e is not None else ""
            s_s = _omml_to_math_str(sub).strip() if sub is not None else ""
            return f" {b_s}_{{{s_s}}} " if len(s_s) > 1 else f" {b_s}_{s_s} "
        if ln == "sSup":
            e = el.find(f"{{{m_ns}}}e")
            sup = el.find(f"{{{m_ns}}}sup")
            b_s = _omml_to_math_str(e).strip() if e is not None else ""
            p_s = _omml_to_math_str(sup).strip() if sup is not None else ""
            return f" {b_s}^{{{p_s}}} "
        if ln == "sSubSup":
            e = el.find(f"{{{m_ns}}}e")
            sub = el.find(f"{{{m_ns}}}sub")
            sup = el.find(f"{{{m_ns}}}sup")
            b_s = _omml_to_math_str(e).strip() if e is not None else ""
            s_s = _omml_to_math_str(sub).strip() if sub is not None else ""
            p_s = _omml_to_math_str(sup).strip() if sup is not None else ""
            sub_part = f"{{{s_s}}}" if len(s_s) > 1 else s_s
            return f" {b_s}_{sub_part}^{{{p_s}}} "
        if ln == "rad":
            e = el.find(f"{{{m_ns}}}e")
            return f" sqrt({_omml_to_math_str(e).strip() if e is not None else ''}) "
        if ln == "nary":
            chr_el = el.find(f"{{{m_ns}}}naryPr/{{{m_ns}}}chr")
            op = chr_el.attrib.get(f"{{{m_ns}}}val", "∫") if chr_el is not None else "∫"
            sub = el.find(f"{{{m_ns}}}sub")
            sup = el.find(f"{{{m_ns}}}sup")
            e = el.find(f"{{{m_ns}}}e")
            return f"{op}_{{{_omml_to_math_str(sub) if sub is not None else ''}}}^{{{_omml_to_math_str(sup) if sup is not None else ''}}} {_omml_to_math_str(e) if e is not None else ''}"
        if ln == "d":
            e = el.find(f"{{{m_ns}}}e")
            return f"({_omml_to_math_str(e) if e is not None else ''})"
        if ln.endswith("Pr"):
            return ""
        return "".join(_omml_to_math_str(ch) for ch in el)

    out_lines: list[str] = []
    with zipfile.ZipFile(docx_path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            return ""
        root = ET.fromstring(zf.read("word/document.xml"))
        body = root.find(f"{{{w_ns}}}body")
        if body is None:
            return ""

        def _walk_p(p_el: ET.Element) -> str:
            chunks: list[str] = []
            has_omath_para = p_el.find(f"{{{m_ns}}}oMathPara") is not None
            for ch in p_el:
                cln = _lname(ch.tag)
                if cln == "oMathPara":
                    for om in ch.findall(f"{{{m_ns}}}oMath"):
                        m_str = _omml_to_math_str(om).strip()
                        if m_str:
                            chunks.append(f"$$ {m_str} $$")
                elif cln == "oMath":
                    m_str = _omml_to_math_str(ch).strip()
                    if m_str:
                        delim = "$$" if has_omath_para else "$"
                        chunks.append(f"{delim} {m_str} {delim}")
                else:
                    for t_el in ch.iter(f"{{{w_ns}}}t"):
                        if t_el.text:
                            chunks.append(t_el.text)
            return "".join(chunks).strip()

        for child in body:
            cln = _lname(child.tag)
            if cln == "p":
                s = _walk_p(child)
                if s:
                    out_lines.append(s)
            elif cln == "tbl":
                rows = child.findall(f"{{{w_ns}}}tr")
                for r_idx, tr in enumerate(rows):
                    cells = [" ".join(_walk_p(p) for p in tc.findall(f"{{{w_ns}}}p")).strip() for tc in tr.findall(f"{{{w_ns}}}tc")]
                    if any(cells):
                        if r_idx == 0:
                            out_lines.append(", ".join(f"[*{c}*]" for c in cells if c))
                        else:
                            out_lines.append(" | ".join(cells))
    return "\n".join(out_lines)


def _extract_typst_bound_identifiers(typ_text: str) -> tuple[set[str], dict[str, str]]:
    """Collect Typst user-bound identifiers (`#let`, `#for`, `#import`, function args) and simple literal values."""
    bound: set[str] = set()
    literal_vals: dict[str, str] = {}

    # `#let name = ...` or `#let fn(arg1, arg2: val) = ...`
    for m in re.finditer(
        r"#let\s+([A-Za-z_][A-Za-z0-9_-]*)\s*(?:\(([^)]*)\))?\s*(?:=\s*([^\n;]+))?",
        typ_text,
    ):
        name = m.group(1)
        bound.add(name)
        params = m.group(2)
        rhs = (m.group(3) or "").strip()
        if params:
            for raw_p in params.split(","):
                p_name = raw_p.split(":", 1)[0].strip().lstrip(".")
                if re.match(r"^[A-Za-z_][A-Za-z0-9_-]*$", p_name):
                    bound.add(p_name)
        elif rhs:
            lit_m = re.match(r'^(?:(-?\d+(?:\.\d+)?)|"([^"]+)")\s*$', rhs)
            if lit_m:
                literal_vals[name] = lit_m.group(1) if lit_m.group(1) is not None else lit_m.group(2)

    # `#for k in ...` or `#for (i, v) in ...`
    for m in re.finditer(r"#for\s+\(?([A-Za-z0-9_,\s-]+)\)?\s+in\b", typ_text):
        for v in m.group(1).split(","):
            vn = v.strip()
            if re.match(r"^[A-Za-z_][A-Za-z0-9_-]*$", vn):
                bound.add(vn)

    # `#import "pkg": a, b, c`
    for m in re.finditer(r"#import\b[^:\n]*:\s*([^\n]+)", typ_text):
        for part in m.group(1).split(","):
            alias = part.split(" as ")[-1].strip()
            if re.match(r"^[A-Za-z_][A-Za-z0-9_-]*$", alias):
                bound.add(alias)

    return bound, literal_vals


def _extract_math_spans_with_lines(source_text: str, ext: str) -> list[dict[str, Any]]:
    """Extract math expressions `(expr, line_no, start_idx, end_idx, is_display)` from `.typ`, `.md`/`.tex`, or `.pdf` text."""
    spans: list[dict[str, Any]] = []
    if ext in (".typ", ".md", ".tex", ".docx"):
        # Match $$...$$ or $...$ (skipping escaped \$)
        pattern = re.compile(r"(?<!\\)\$\$(.+?)(?<!\\)\$\$|(?<!\\)\$(.+?)(?<!\\)\$", re.DOTALL)
        for m in pattern.finditer(source_text):
            raw_expr = m.group(1) if m.group(1) is not None else m.group(2)
            is_disp = (m.group(1) is not None) or (
                ext == ".typ" and m.group(0).startswith("$ ") and m.group(0).endswith(" $")
            )
            line_no = source_text.count("\n", 0, m.start()) + 1
            spans.append({
                "expr": raw_expr.strip(),
                "line": line_no,
                "start": m.start(),
                "end": m.end(),
                "is_display": is_disp,
            })
    else:
        # Plain/PDF extracted text: detect lines containing `=` with physics/math identifiers
        pos = 0
        for idx, ln in enumerate(source_text.splitlines(), start=1):
            if "=" in ln and (MATH_CHARS_RE.search(ln) or re.search(r"\b[A-Za-z](?:_[A-Za-z0-9]+)?\s*=", ln)):
                spans.append({
                    "expr": ln.strip(),
                    "line": idx,
                    "start": pos,
                    "end": pos + len(ln),
                    "is_display": True,
                })
            pos += len(ln) + 1
    return spans


def _extract_symbols_from_math_expr(
    expr: str,
    ext: str,
    *,
    bound_vars: set[str] | None = None,
    literal_vals: dict[str, str] | None = None,
) -> list[tuple[str, str]]:
    """Return list of `(canonical_symbol, raw_token)` appearing as physical/math variables in `expr`."""
    bound_vars = bound_vars or set()
    literal_vals = literal_vals or {}
    # Scan every `"..."` pair left-to-right: keep `_"sub"` subscripts intact, replace standalone `"unit"` literals with space
    expr_scan = (
        re.sub(r'(_\s*)?"([^"]*)"', lambda m: f"_{m.group(2)}" if m.group(1) else " ", expr)
        if ext == ".typ"
        else expr
    )
    # Match compound subscripted symbols first: e.g. `M_"max"`, `C_"V,m"`, `C_{V,m}`, `C_V,m`, `p_ext`, `k_B`, `I_z`
    compound_re = re.compile(
        r"(\\?[A-Za-zα-ωΑ-Ω]+)\s*_\s*(?:\"([^\"]+)\"|\{([^}]+)\}|\(([^)]+)\)|([A-Za-z0-9,]+))"
    )
    found: list[tuple[str, str]] = []
    occupied: list[tuple[int, int]] = []

    for m in compound_re.finditer(expr_scan):
        base = m.group(1).lstrip("\\")
        sub = (m.group(2) or m.group(3) or m.group(4) or m.group(5) or "").lstrip("\\").strip()
        if base in TYPST_RESERVED_WORDS or base in bound_vars:
            continue
        # If subscript is a Typst variable bound to a literal (e.g. `#let idx = 3` -> `$x_idx$`),
        # resolve `idx -> 3` so `$x_idx$` is evaluated as `$x_3$` instead of literal `x_idx`!
        if ext == ".typ" and sub in literal_vals:
            sub = literal_vals[sub]
        canon = f"{base}_{sub}"
        found.append((canon, m.group(0).strip()))
        occupied.append((m.start(), m.end()))

    # Match standalone single-letter variables or Greek symbols outside occupied spans
    single_re = re.compile(r"\\?([A-Za-zα-ωΑ-Ω]+)")
    for m in single_re.finditer(expr_scan):
        if any(s <= m.start() < e for s, e in occupied):
            continue
        tok = m.group(1)
        if tok in TYPST_RESERVED_WORDS or tok in UNIT_KEYWORDS or tok in bound_vars:
            continue
        if len(tok) == 1 and tok not in ("d", "e", "i"):
            found.append((tok, m.group(0)))
        elif tok in KNOWN_GREEK_NAMES:
            found.append((tok, m.group(0)))
    return found


def _symbol_is_explained_in_context(canon_sym: str, raw_tok: str, full_text: str, first_pos: int) -> bool:
    """Check whether `canon_sym` has a Chinese/prose definition near its first occurrence or in a symbol block."""
    win_start = max(0, first_pos - 360)
    win_end = min(len(full_text), first_pos + 680)
    window = full_text[win_start:win_end]

    # Build candidate surface forms of the symbol in prose (e.g., `$M_"max"$`, `$k_B$`, `k_B`, `σ_max`)
    base, _, sub = canon_sym.partition("_")
    variants = {canon_sym, raw_tok}
    if sub:
        variants.update({
            f'{base}_"{sub}"',
            f"{base}_{{{sub}}}",
            f"{base}_{sub}",
            f"\\{base}_{{\\{sub}}}",
            f"\\{base}_{{{sub}}}",
        })
        # If symbol is numerically indexed (e.g. `x_3` from `$x_3$` or `#let idx = 3; $x_idx$`),
        # also accept explanation of the base variable family `$x$` / `$x_i$`!
        if sub.isdigit():
            variants.update({base, f"{base}_i", f"{base}_k", f"{base}_n"})
    else:
        variants.update({base, f"\\{base}"})

    for v in variants:
        if not v:
            continue
        esc = re.escape(v)
        # Pattern A: Chinese noun phrase immediately preceding `$sym$` (e.g. `跨度为 $L$`, `集中载荷 $P$`, `截面二次矩 $I_z$`)
        pat_before = re.compile(r"[\u4e00-\u9fff]{2,14}\s*(?:为|是|记为|设为)?\s*\$?\s*" + esc + r"\s*\$?")
        # Pattern B: `$sym$` followed by definition verb/punctuation (`$k_B$ 为...`, `$I_z$ 表示...`, `$y_"max"$：...`, `$L$ (mm)`)
        pat_after = re.compile(
            r"\$?\s*" + esc + r"\s*\$?\s*(?:为|表示|代表|指|是|称为|——|—|:|：|=[^=].{0,25}[\u4e00-\u9fff]|\([\u4e00-\u9fffA-Za-z·/]+\)|（[\u4e00-\u9fffA-Za-z·/]+）)"
        )
        # Check excluding the display equation itself by testing prose around `$v$`
        if pat_before.search(window) or pat_after.search(window):
            return True
    return False


def analyze_stem_content(path: Path) -> dict[str, Any]:
    """Run STEM formula, symbol definition, unit, syntax, vector/scalar, consistency, and applicability checks."""
    ext = path.suffix.lower()
    if ext == ".pdf":
        import pymupdf as fitz

        d = fitz.open(path)
        try:
            lines_with_pages = []
            for idx in range(d.page_count):
                lines_with_pages.append(f"<!-- Page {idx + 1} -->\n" + d.load_page(idx).get_text("text"))
            source_text = "\n".join(lines_with_pages)
        finally:
            d.close()
    elif ext == ".docx":
        source_text = _extract_docx_stem_source(path)
    else:
        source_text = path.read_text(encoding="utf-8")

    # Strip single-line `//` comments in `.typ` before analyzing so comments don't trigger false positives
    analysis_text = (
        "\n".join("" if ln.lstrip().startswith("//") else ln for ln in source_text.splitlines())
        if ext == ".typ"
        else source_text
    )

    spans = _extract_math_spans_with_lines(analysis_text, ext)
    undefined_symbols: list[dict[str, Any]] = []
    syntax_issues: list[dict[str, Any]] = []
    unit_issues: list[dict[str, Any]] = []
    pedagogy_warnings: list[dict[str, Any]] = []
    symbol_consistency_issues: list[dict[str, Any]] = []
    vector_scalar_issues: list[dict[str, Any]] = []
    semantic_review_items: list[dict[str, Any]] = []

    bound_typst_vars: set[str] = set()
    typst_literal_vals: dict[str, str] = {}
    if ext == ".typ":
        bound_typst_vars, typst_literal_vals = _extract_typst_bound_identifiers(analysis_text)
        unescaped_dollars = len(re.findall(r"(?<!\\)\$", analysis_text))
        if unescaped_dollars % 2 != 0:
            syntax_issues.append({
                "line": analysis_text.count("\n") + 1,
                "kind": "unbalanced_math_dollar",
                "detail": f"Odd number ({unescaped_dollars}) of unescaped `$` math delimiters in Typst file.",
            })

    seen_symbols: dict[str, int] = {}
    for sp in spans:
        expr = sp["expr"]
        line_no = sp["line"]

        if ext == ".typ":
            # Flag unquoted multi-letter subscripts ONLY when `sub_w` is NOT a bound Typst variable (`#let idx = 3`),
            # NOT a built-in Typst math symbol/operator (`perp`, `star`, `prime`, etc.), and NOT a Greek symbol.
            # (Note: `max`/`min` compile in Typst as operators, while unbound words like `allow`/`total` fail compilation!)
            expr_no_str = re.sub(r'"[^"]*"', '""', expr)
            for m in UNQUOTED_SUB_RE.finditer(expr_no_str):
                base_w, sub_w = m.group(1), m.group(2)
                if (
                    base_w not in TYPST_RESERVED_WORDS
                    and sub_w not in KNOWN_GREEK_NAMES
                    and sub_w not in bound_typst_vars
                    and (sub_w not in TYPST_RESERVED_WORDS or sub_w in ("max", "min"))
                ):
                    syntax_issues.append({
                        "line": line_no,
                        "kind": "unquoted_multiletter_subscript",
                        "token": m.group(0),
                        "suggestion": f'{base_w}_"{sub_w}"',
                        "detail": f"Bare `{sub_w}` in `{m.group(0)}` is not a bound Typst variable; quote text subscripts as `{base_w}_\"{sub_w}\"`.",
                    })

        if "\ufffd" in expr or "□" in expr:
            syntax_issues.append({
                "line": line_no,
                "kind": "missing_math_glyph_tofu",
                "detail": f"Replacement/tofu glyph detected in formula: {expr[:60]!r}",
            })

        # Operator legality checks: unbalanced parentheses, empty fraction operands, integral missing differential
        expr_unquoted = re.sub(r'"[^"]*"', '""', expr)
        if expr_unquoted.count("(") != expr_unquoted.count(")"):
            syntax_issues.append({
                "line": line_no,
                "kind": "unbalanced_math_parentheses",
                "detail": f"Unbalanced parentheses '(' vs ')' in formula: {expr[:70]!r}",
            })
        if re.search(r"(?:^\s*/|/\s*$|/\s*/)", expr_unquoted):
            syntax_issues.append({
                "line": line_no,
                "kind": "malformed_fraction_operator",
                "detail": f"Fraction operator '/' missing numerator or denominator: {expr[:70]!r}",
            })
        if re.search(r"(?:\bint\b|\\int|∫)", expr_unquoted) and not re.search(r"(?:\bdif\b|\\mathrm\{d\}|\bd\s*[A-Za-zα-ωΑ-Ω]|d[xyztrθφ]|∂)", expr_unquoted):
            semantic_review_items.append({
                "line": line_no,
                "kind": "integral_missing_differential_review",
                "detail": f"Integral detected without obvious differential element (e.g. `dif x` / `dx`): {expr[:70]!r}; please review.",
            })

        # Vector vs scalar equation check: LHS has explicit `vec(...)` / `\vec` while RHS has none
        if "=" in expr_unquoted:
            lhs_part, rhs_part = expr_unquoted.split("=", 1)
            vec_pat = re.compile(r"(?:\bvec\s*\(|\\vec\b|\barrow\s*\(|\\mathbf\b)")
            lhs_has_vec = bool(vec_pat.search(lhs_part))
            rhs_has_vec = bool(vec_pat.search(rhs_part)) or bool(re.search(r"\b0\b", rhs_part.strip()))
            if lhs_has_vec and not rhs_has_vec:
                vector_scalar_issues.append({
                    "line": line_no,
                    "kind": "vector_equated_to_scalar_expression",
                    "formula": expr[:80],
                    "detail": "Equation LHS uses explicit vector notation while RHS lacks vector/unit-vector notation; verify vector vs scalar distinction.",
                })

        # 2. First-appearance symbol definition check
        for canon, raw_tok in _extract_symbols_from_math_expr(
            expr, ext, bound_vars=bound_typst_vars, literal_vals=typst_literal_vals
        ):
            if canon in seen_symbols:
                continue
            seen_symbols[canon] = line_no
            if not _symbol_is_explained_in_context(canon, raw_tok, analysis_text, sp["start"]):
                std_hint = STANDARD_STEM_SYMBOLS.get(canon)
                if std_hint:
                    sug = f"首次出现未定义 `{raw_tok}`：在标准理工科规范中通常应说明为“{std_hint[0]}”（参考单位：{std_hint[1][0]}），请人工确认并补充释义（严禁自动捏造）。"
                else:
                    sug = f"Define `{raw_tok}` on first appearance (Chinese name, SI unit, and physical meaning)."
                undefined_symbols.append({
                    "symbol": canon,
                    "raw_token": raw_tok,
                    "first_line": line_no,
                    "formula_context": re.sub(r"\s+", " ", expr)[:80],
                    "standard_hint": std_hint[0] if std_hint else None,
                    "suggestion": sug,
                })

    # 3. Unit & dimensional checks on definitions and table headers
    unit_token_re = re.compile(
        r"(?:单位|无量纲|[(\[（]\s*(?:N|kN|MN|Pa|kPa|MPa|GPa|m|mm|cm|km|kg|g|s|ms|Hz|J|kJ|W|kW|K|℃|°C|mol|rad|V|A|Ω)[·/\^\-\dA-Za-z]*\s*[)\]）]|"
        r"\b(?:N·m|kN·m|MPa|GPa|kPa|Pa|mm\^4|m\^4|mm\^2|m\^2|J/K|J·K|m/s)\b)"
    )
    for idx, ln in enumerate(analysis_text.splitlines(), start=1):
        s_ln = ln.strip()
        if not s_ln:
            continue
        # Check bullet/prose symbol definition lines like `- $I_z$ 为截面二次矩` missing units
        if ("为" in s_ln or "表示" in s_ln or "：" in s_ln) and "$" in s_ln and len(s_ln) <= 120:
            if any(noun in s_ln for noun in DIMENSIONAL_NOUNS) and not any(dh in s_ln for dh in DIMENSIONLESS_HINTS):
                if not unit_token_re.search(s_ln):
                    unit_issues.append({
                        "line": idx,
                        "kind": "definition_missing_unit",
                        "text": s_ln[:90],
                        "suggestion": "Specify SI or engineering unit alongside physical quantity definition (e.g. `m^4` or `mm^4`, `Pa` or `MPa`, `J/K`).",
                    })
        # Check Typst/Word table header cells `[ *跨度* ]` for dimensional nouns without unit parentheses
        if ext in (".typ", ".docx") and "[*" in s_ln and "*]" in s_ln:
            for cell in re.findall(r"\[\*([^*]+)\*\]", s_ln):
                if any(noun in cell for noun in DIMENSIONAL_NOUNS) and not any(dh in cell for dh in DIMENSIONLESS_HINTS):
                    if not re.search(r"[(\[/（]|/\s*[A-Za-z]", cell):
                        unit_issues.append({
                            "line": idx,
                            "kind": "table_header_missing_unit",
                            "header_cell": cell.strip(),
                            "suggestion": f"Include physical unit in table header `{cell.strip()}` (e.g. `(mm)`, `(N)`, `(MPa)`).",
                        })

        # Check standard constant unit contradiction (e.g., Boltzmann constant k_B defined with Pa or N instead of J/K)
        for std_sym, (std_cn, expected_units) in STANDARD_STEM_SYMBOLS.items():
            if expected_units == ("无量纲",):
                continue
            if std_sym in s_ln and ("单位" in s_ln or "(" in s_ln or "（" in s_ln) and ("为" in s_ln or "表示" in s_ln or "常量" in s_ln or "热容" in s_ln):
                if unit_token_re.search(s_ln) and not any(eu in s_ln for eu in expected_units):
                    unit_issues.append({
                        "line": idx,
                        "kind": "standard_symbol_unit_mismatch",
                        "symbol": std_sym,
                        "text": s_ln[:90],
                        "suggestion": f"物理量 `{std_sym}` ({std_cn}) 的量纲/单位疑似异常，标准参考单位为 {expected_units}。",
                    })

    # 3b. Symbol consistency check: detect same Chinese quantity name bound to conflicting symbols
    quantity_to_symbols: dict[str, set[str]] = {}
    for m_def in re.finditer(r"([\u4e00-\u9fff]{3,10})(?:为|记为|设为)\s*\$\s*([^$]{1,18}?)\s*\$", analysis_text):
        q_name, sym_raw = m_def.group(1).strip(), m_def.group(2).strip()
        # Strip leading filler prefixes like "其中平均", "设截面"
        q_clean = re.sub(r"^(?:其中|设|令|式中|此处|则)", "", q_name)
        if len(q_clean) >= 3 and any(dn in q_clean for dn in DIMENSIONAL_NOUNS):
            quantity_to_symbols.setdefault(q_clean, set()).add(sym_raw)
    for q_clean, syms_set in quantity_to_symbols.items():
        if len(syms_set) >= 2:
            symbol_consistency_issues.append({
                "quantity_name": q_clean,
                "conflicting_symbols": sorted(syms_set),
                "detail": f"同一物理量“{q_clean}”在文中使用了不一致的符号表示: {sorted(syms_set)}。",
            })

    # 4. Formula applicability conditions & sign conventions check when display equations exist
    display_eq_count = sum(1 for sp in spans if sp["is_display"])
    if display_eq_count > 0:
        applicability_re = re.compile(r"适用条件|适用范围|基本假设|线弹性|小变形|平截面|各向同性|理想气体|稳态|准静态|忽略|圣维南|欧拉")
        sign_conv_re = re.compile(r"正方向|符号规定|受拉为正|受压为负|顺时针|逆时针|右手定则|坐标轴|向下为正|向上为正")
        if not applicability_re.search(analysis_text):
            pedagogy_warnings.append({
                "kind": "missing_applicability_conditions",
                "detail": "Document contains display equations but no explicit applicability conditions or model assumptions (e.g., 线弹性、小变形、理想气体、稳态假设).",
            })
        if any(k in analysis_text for k in ("弯矩", "应力", "剪力", "扭矩", "位移", "载荷", "电势", "功", "热量")) and not sign_conv_re.search(analysis_text):
            pedagogy_warnings.append({
                "kind": "missing_sign_or_direction_convention",
                "detail": "Mechanics/physics quantities appear without explicit sign or positive-direction convention (e.g., 受拉为正、顺时针为正).",
            })

    has_hard_issues = bool(undefined_symbols or syntax_issues)
    has_review = bool(semantic_review_items or vector_scalar_issues or symbol_consistency_issues)
    has_warnings = bool(unit_issues or pedagogy_warnings)
    if has_hard_issues:
        status = "FAIL"
    elif has_review:
        status = "NEEDS_REVIEW"
    elif has_warnings:
        status = "WARN"
    else:
        status = "PASS"

    return {
        "status": status,
        "file": str(path),
        "equations_scanned": len(spans),
        "symbols_checked": sorted(seen_symbols.keys()),
        "undefined_symbols": undefined_symbols,
        "unit_issues": unit_issues,
        "syntax_issues": syntax_issues,
        "symbol_consistency_issues": symbol_consistency_issues,
        "vector_scalar_issues": vector_scalar_issues,
        "pedagogy_warnings": pedagogy_warnings,
        "deterministic_checks": {
            "undefined_symbols_count": len(undefined_symbols),
            "syntax_issues_count": len(syntax_issues),
            "unit_issues_count": len(unit_issues),
        },
        "semantic_review_items": semantic_review_items + vector_scalar_issues + symbol_consistency_issues,
    }


def cmd_check_stem(args: argparse.Namespace) -> int:
    target = Path(args.input).resolve()
    if not target.is_file():
        print(f"ERROR: File not found: {target}", file=sys.stderr)
        return 2
    report = analyze_stem_content(target)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if report["status"] == "FAIL":
        return 1
    if report["status"] == "WARN" and args.strict:
        return 1
    return 0


# ---------------------------------------------------------------------------
# Module 4: Closed-Loop Auto-Repair & Re-Verification (`auto-fix`)
# ---------------------------------------------------------------------------

LEGACY_THREE_LINE_RE = re.compile(
    r"#let\s+three_line_table\s*\(\s*columns:\s*auto\s*,\s*\.\.cells\s*\)\s*=\s*\{\s*align\(center\)\[\s*#table\(\s*columns:\s*columns\s*,\s*stroke:\s*\(x,\s*y\)\s*=>\s*\([\s\S]*?table\.hline\(stroke:\s*1\.2pt\)\s*,\s*\)\s*\]\s*\}",
    re.MULTILINE,
)

FIXED_THREE_LINE_HELPER = """#let three_line_table(columns: auto, ..cells) = {
  align(center)[
    #table(
      columns: columns,
      stroke: none,
      inset: (x: 10pt, y: 6pt),
      align: center + horizon,
      table.hline(y: 0, stroke: 1.2pt),
      table.hline(y: 1, stroke: 0.6pt),
      ..cells,
      table.hline(stroke: 1.2pt),
    )
  ]
}"""


def _quote_specific_subscript_ident_in_math(code: str, ident: str) -> tuple[str, int]:
    """Quote ONLY `_<ident>` or `^<ident>` inside `$ ... $` math blocks (never touching `#let` bound variables or `"..."` strings)."""
    count = 0
    sub_pat = re.compile(r"([_^])\s*" + re.escape(ident) + r"(?![A-Za-z0-9_])(?!\s*\()")

    def _fix_block(match: re.Match[str]) -> str:
        nonlocal count
        full = match.group(0)
        # Mask existing quoted string literals inside `$ ... $` so `"file_max"` is NEVER corrupted!
        str_literals: list[str] = []

        def _mask_str(sm_str: re.Match[str]) -> str:
            str_literals.append(sm_str.group(0))
            return f"\x00STRLIT{len(str_literals) - 1}\x00"

        masked = re.sub(r'"[^"]*"', _mask_str, full)

        def _repl(sm: re.Match[str]) -> str:
            nonlocal count
            count += 1
            if ident in TENSOR_INDEX_PAIRS and len(ident) == 2:
                return f"{sm.group(1)}({ident[0]} {ident[1]})"
            return f'{sm.group(1)}"{ident}"'

        updated = sub_pat.sub(_repl, masked)
        for idx_s, orig_lit in enumerate(str_literals):
            updated = updated.replace(f"\x00STRLIT{idx_s}\x00", orig_lit)
        return updated

    new_code = re.sub(r"(?<!\\)\$(.+?)(?<!\\)\$", _fix_block, code, flags=re.DOTALL)
    return new_code, count


def _repair_typst_source_pass1(src_code: str) -> tuple[str, list[str]]:
    """Apply safe structural Typst fixes WITHOUT touching bound Typst variables in subscripts!

    - Never blindly quotes `x_idx` (which could turn `#let idx = 3; $x_idx$` = $x_3$ into $x_{\text{idx}}$!).
    - Only quotes explicit unbound operator subscripts `max`/`min` when NOT bound by `#let`/`#for`/`#import`;
      any other unbound subscript words (`allow`, `total`, `eff`) are quoted ONLY if `typst.compile`
      actually reports `unknown variable: <ident>` during compilation!
    """
    fixes: list[str] = []
    code = src_code

    # 1. Upgrade broken Typst 0.15 cell-stroke `three_line_table` to explicit `table.hline`
    if LEGACY_THREE_LINE_RE.search(code):
        code = LEGACY_THREE_LINE_RE.sub(FIXED_THREE_LINE_HELPER, code)
        fixes.append("Replaced cell-stroke `three_line_table` with explicit `table.hline(y: 0/1/end)` three-line recipe.")

    # 2. Only quote `_max` / `_min` if `max` / `min` are NOT user-bound identifiers in the Typst document!
    bound_vars, _ = _extract_typst_bound_identifiers(code)
    total_quoted = 0
    for op_sub in ("max", "min"):
        if op_sub not in bound_vars:
            code, cnt = _quote_specific_subscript_ident_in_math(code, op_sub)
            total_quoted += cnt
    if total_quoted > 0:
        fixes.append(f"Quoted {total_quoted} unbound `max`/`min` subscript(s) (`_max` -> `_\"max\"`).")

    # 3. Ensure headings stick to following paragraph (`#show heading: set block(sticky: true)`) against orphan headings
    if "sticky: true" not in code and "#show heading" in code:
        code = "#show heading: set block(sticky: true)\n" + code
        fixes.append("Injected `#show heading: set block(sticky: true)` to prevent orphan headings at page bottoms.")

    return code, fixes


def _compile_typst_with_unknown_subscript_recovery(
    typ_path: Path,
    pdf_path: Path,
    code: str,
    font_paths: list[str] | None,
    fixes: list[str],
) -> str:
    """Compile `typ_path` -> `pdf_path`, quoting `_<var>` ONLY when Typst compiler reports `unknown variable: <var>`."""
    import typst

    cur_code = code
    quoted_unknowns: list[str] = []
    for _ in range(16):
        typ_path.write_text(cur_code, encoding="utf-8")
        try:
            typst.compile(str(typ_path), output=str(pdf_path), font_paths=font_paths or None)
            break
        except Exception as exc:
            m = re.search(r"unknown variable:\s*([A-Za-z][A-Za-z0-9_]*)", str(exc))
            if not m:
                raise
            unk_ident = m.group(1)
            next_code, cnt = _quote_specific_subscript_ident_in_math(cur_code, unk_ident)
            if cnt == 0 or next_code == cur_code:
                raise
            cur_code = next_code
            quoted_unknowns.append(unk_ident)

    if quoted_unknowns:
        fixes.append(f"Quoted compiler-confirmed unbound subscript identifier(s): {quoted_unknowns}.")
    return cur_code


def _render_preview_pngs(pdf_path: Path, render_dir: Path, overwrite: bool = False) -> list[str]:
    import pymupdf as fitz

    render_dir.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(pdf_path)
    out_pngs: list[str] = []
    try:
        limit = min(5, doc.page_count)
        mat = fitz.Matrix(150.0 / 72.0, 150.0 / 72.0)
        for idx in range(limit):
            pix = doc.load_page(idx).get_pixmap(matrix=mat, alpha=False)
            tag = f"page_{idx + 1:03d}"
            explicit = str(render_dir / f"{pdf_path.stem}_{tag}.png") if overwrite else None
            with staged_output_file(
                [pdf_path],
                explicit,
                default_dir=render_dir,
                default_stem=pdf_path.stem,
                suffix=tag,
                ext=".png",
                overwrite=overwrite,
                validate_kind="binary",
            ) as ctx:
                pix.save(ctx["tmp_path"])
            out_pngs.append(str(ctx["final_path"]))
    finally:
        doc.close()
    return out_pngs


def cmd_auto_fix(args: argparse.Namespace) -> int:
    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input file not found: {src}", file=sys.stderr)
        return 2

    ext = src.suffix.lower()
    if ext == ".typ":
        import typst

        orig_code = src.read_text(encoding="utf-8")
        fixed_code, fixes = _repair_typst_source_pass1(orig_code)

        font_paths = [p for p in (r"C:\Windows\Fonts", "/System/Library/Fonts", "/usr/share/fonts") if Path(p).is_dir()]

        # Commit repaired `.typ` and compiled `.pdf` safely
        with staged_output_file(
            [src],
            args.output,
            suffix="autofixed",
            ext=".typ",
            overwrite=args.overwrite,
            validate_kind="text",
        ) as typ_ctx:
            typ_ctx["tmp_path"].write_text(fixed_code, encoding="utf-8")
            with staged_output_file(
                [src, typ_ctx["final_path"]],
                args.pdf_output,
                default_dir=typ_ctx["final_path"].parent,
                default_stem=typ_ctx["final_path"].stem,
                suffix="compiled",
                ext=".pdf",
                overwrite=args.overwrite,
                validate_kind="pdf",
            ) as pdf_ctx:
                fixed_code = _compile_typst_with_unknown_subscript_recovery(
                    typ_ctx["tmp_path"], pdf_ctx["tmp_path"], fixed_code, font_paths, fixes
                )
                passes_run = 1
                layout_rep = analyze_pdf_layout(pdf_ctx["tmp_path"])

                # Pass 2: If wide display equation or table overflowed right page margin, inject responsive math/text rule & recompile!
                hard_bleeds = [b for b in layout_rep["margin_bleeds"] if b["severity"] == "error"]
                if args.max_passes >= 2 and hard_bleeds and "math.equation.where(block: true)" not in fixed_code:
                    fixed_code = (
                        "#show math.equation.where(block: true): set text(size: 0.88em)\n"
                        + fixed_code
                    )
                    typ_ctx["tmp_path"].write_text(fixed_code, encoding="utf-8")
                    typst.compile(str(typ_ctx["tmp_path"]), output=str(pdf_ctx["tmp_path"]), font_paths=font_paths or None)
                    passes_run = 2
                    fixes.append("Pass 2: Scaled wide block equations (`0.88em`) after layout check detected page-edge overflow.")
                    layout_rep = analyze_pdf_layout(pdf_ctx["tmp_path"])

        final_typ = typ_ctx["final_path"]
        final_pdf = pdf_ctx["final_path"]
        layout_rep["file"] = str(final_pdf)
        stem_rep = analyze_stem_content(final_typ)
        previews = _render_preview_pngs(final_pdf, Path(args.render_dir).resolve(), overwrite=args.overwrite) if args.render_dir else []

        unresolved_issues: list[str] = []
        if layout_rep["status"] == "FAIL":
            unresolved_issues.append("Layout check returned FAIL (inspect `layout_check` for overlaps, bleeds, orphan headings, or table issues).")
        if stem_rep["status"] == "FAIL":
            undef_names = [u["symbol"] for u in stem_rep["undefined_symbols"]]
            syn_kinds = [s["kind"] for s in stem_rep["syntax_issues"]]
            unresolved_issues.append(
                f"STEM formula check returned FAIL (undefined_symbols={undef_names}, syntax_issues={syn_kinds})."
            )

        # Total status MUST require BOTH layout_check AND stem_check to pass without FAIL or NEEDS_REVIEW!
        overall_ok = (layout_rep["status"] not in ("FAIL", "NEEDS_REVIEW")) and (stem_rep["status"] not in ("FAIL", "NEEDS_REVIEW"))
        if layout_rep["status"] == "FAIL" or stem_rep["status"] == "FAIL":
            unified_st = "FAIL"
        elif layout_rep["status"] == "NEEDS_REVIEW" or stem_rep["status"] == "NEEDS_REVIEW":
            unified_st = "NEEDS_REVIEW"
        elif layout_rep["status"] == "WARN" or stem_rep["status"] == "WARN":
            unified_st = "WARN"
        else:
            unified_st = "PASS"
        print(json.dumps({
            "status": "ok" if overall_ok else "needs_manual_edit",
            "unified_status": unified_st,
            "action": "auto-fix",
            "passes_run": passes_run,
            "fixes_applied": fixes,
            "unresolved_issues": unresolved_issues,
            "output_typ": str(final_typ),
            "output_pdf": str(final_pdf),
            "layout_check": layout_rep,
            "stem_check": stem_rep,
            "rendered_previews": previews,
        }, ensure_ascii=False, indent=2))
        return 0 if overall_ok else 1

    elif ext == ".pdf":
        import pymupdf as fitz

        font_file, font_label = find_cjk_font()
        fixes = []
        with staged_output_file(
            [src],
            args.output,
            suffix="autofixed",
            ext=".pdf",
            overwrite=args.overwrite,
            validate_kind="pdf",
        ) as ctx:
            doc = fitz.open(src)
            try:
                cjk_queue: list[dict[str, Any]] = []
                for idx in range(doc.page_count):
                    pg = doc.load_page(idx)
                    for w in list(pg.widgets() or []):
                        s_val = str(w.field_value or "")
                        if w.field_type == fitz.PDF_WIDGET_TYPE_TEXT and _contains_non_ascii(s_val) and font_file:
                            is_ml = bool(w.field_flags & getattr(fitz, "PDF_TX_FIELD_IS_MULTILINE", 1 << 12))
                            w_rect = fitz.Rect(w.rect)
                            orig_fs = float(w.text_fontsize or 0.0)
                            fits, chosen_fs, _need_ap, _err = _measure_and_plan_text_widget(
                                s_val, w_rect, orig_fs, is_ml, font_file
                            )
                            cjk_queue.append({
                                "page": idx + 1,
                                "name": w.field_name or f"xref_{w.xref}",
                                "xref": w.xref,
                                "rect": w_rect,
                                "text": s_val,
                                "fontsize": orig_fs,
                                "chosen_fontsize": chosen_fs if fits else max(5.5, orig_fs or 9.0),
                                "color": w.text_color,
                                "is_multiline": is_ml,
                            })
                if cjk_queue and font_file:
                    _rebuild_cjk_widget_appearances(doc, cjk_queue, font_file)
                    fixes.append(f"Rebuilt CJK appearance streams for {len(cjk_queue)} form widget(s) using {font_label}.")
                doc.save(ctx["tmp_path"], garbage=4, deflate=True, clean=True)
            finally:
                doc.close()

        final_pdf = ctx["final_path"]
        layout_rep = analyze_pdf_layout(final_pdf)
        stem_rep = analyze_stem_content(final_pdf)
        previews = _render_preview_pngs(final_pdf, Path(args.render_dir).resolve(), overwrite=args.overwrite) if args.render_dir else []
        overall_ok = (layout_rep["status"] != "FAIL") and (stem_rep["status"] != "FAIL")
        unresolved_pdf: list[str] = []
        if layout_rep["status"] == "FAIL":
            unresolved_pdf.append("Layout check returned FAIL; use Route E reformatting.")
        if stem_rep["status"] == "FAIL":
            unresolved_pdf.append("STEM formula check returned FAIL; undefined symbols or formula issues remain.")
        print(json.dumps({
            "status": "ok" if overall_ok else "needs_reformat_route_e",
            "action": "auto-fix",
            "fixes_applied": fixes,
            "unresolved_issues": unresolved_pdf,
            "output_pdf": str(final_pdf),
            "layout_check": layout_rep,
            "stem_check": stem_rep,
            "rendered_previews": previews,
        }, ensure_ascii=False, indent=2))
        return 0 if overall_ok else 1

    else:
        print(f"ERROR: auto-fix supports .typ or .pdf files, got '{ext}'.", file=sys.stderr)
        return 2
