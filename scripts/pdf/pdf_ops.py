#!/usr/bin/env python3
"""All-in-one deterministic PDF CLI for the `academic-document-master` Agent Skill.

Run with `uv` (zero manual venv setup):
    uv run --no-project --with pypdf --with pymupdf --with pdfplumber --with typst \
        python pdf_ops.py <command> [args...]

Core Reliability Guarantees:
- Unified atomic output guard across EVERY file-writing subcommand:
  * Never overwrites any input file (canonical path + `os.path.samefile` identity check).
  * Default output names auto-increment (`_v2`, `_v3`, ...) without clobbering existing work.
  * Explicit output paths fail by default if the target already exists (unless `--overwrite`).
  * Writes to a sibling temporary staging file, validates output readability, and commits atomically.
- Structure-preserving `rotate`, `reorder`, `split`, `merge` (retaining bookmarks, internal links,
  and document-level `/AcroForm` fields + interactive page widgets).
- Rotation- & CropBox-aware `crop` and `stamp` across 0°/90°/180°/270° with overflow protection.
- Pre- & post-validated AcroForm filling with full Simplified/Traditional Chinese glyph appearance streams.
- Built-in forensic QA modules (`verify`, `check-layout`, `check-stem`, `auto-fix`) via `pdf_qa.py`.
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
import uuid
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator

# Ensure sibling (`pdf_qa.py`) and shared (`../common`, `../word`) modules are importable from any working directory
SCRIPT_DIR = Path(__file__).resolve().parent
COMMON_DIR = SCRIPT_DIR.parent / "common"
WORD_DIR = SCRIPT_DIR.parent / "word"
for _p in (SCRIPT_DIR, COMMON_DIR, WORD_DIR):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

from file_guard import (
    OutputGuardError,
    allocate_output_path,
    check_not_same_as_inputs,
    paths_refer_to_same_file as _paths_refer_to_same_file,
    staged_output_file,
    validate_staged_artifact as _validate_staged_artifact,
)

# Ensure UTF-8 stdout/stderr on Windows consoles
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8")
        except Exception:
            pass


def parse_page_spec(spec: str | None, total_pages: int) -> list[int]:
    """Parse 1-based page spec like '1-3,5,8-10' or 'end' into 0-based indices."""
    if total_pages <= 0:
        raise ValueError("Document has 0 pages.")
    if not spec or spec.strip().lower() == "all":
        return list(range(total_pages))
    indices: list[int] = []
    for raw_part in spec.split(","):
        part = raw_part.strip()
        if not part:
            continue
        if "-" in part:
            a_str, b_str = part.split("-", 1)
            a = total_pages if a_str.strip().lower() == "end" else int(a_str.strip())
            b = total_pages if b_str.strip().lower() == "end" else int(b_str.strip())
            step = 1 if a <= b else -1
            for p in range(a, b + step, step):
                if 1 <= p <= total_pages:
                    indices.append(p - 1)
                else:
                    raise ValueError(f"Page {p} out of range (1..{total_pages})")
        else:
            p = total_pages if part.lower() == "end" else int(part)
            if 1 <= p <= total_pages:
                indices.append(p - 1)
            else:
                raise ValueError(f"Page {p} out of range (1..{total_pages})")
    if not indices:
        raise ValueError(f"Empty page specification: {spec!r}")
    return indices


def find_cjk_font() -> tuple[str | None, str]:
    """Return `(font_file_path, friendly_name)` for Chinese rendering in PyMuPDF."""
    candidates = [
        (r"C:\Windows\Fonts\msyh.ttc", "Microsoft YaHei"),
        (r"C:\Windows\Fonts\simhei.ttf", "SimHei"),
        (r"C:\Windows\Fonts\simsun.ttc", "SimSun"),
        (r"C:\Windows\Fonts\msyhbd.ttc", "Microsoft YaHei Bold"),
        ("/System/Library/Fonts/PingFang.ttc", "PingFang SC"),
        ("/System/Library/Fonts/STHeiti Light.ttc", "STHeiti"),
        ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "Noto Sans CJK"),
        ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", "WenQuanYi Zen Hei"),
    ]
    for path_str, label in candidates:
        if Path(path_str).is_file():
            return path_str, label
    return None, "helv"


def page_size_label(w_pt: float, h_pt: float) -> str:
    w_mm, h_mm = round(w_pt * 25.4 / 72.0, 1), round(h_pt * 25.4 / 72.0, 1)
    orient = "portrait" if h_mm >= w_mm else "landscape"
    lo, hi = min(w_mm, h_mm), max(w_mm, h_mm)
    standard = ""
    if abs(lo - 210) <= 3 and abs(hi - 297) <= 3:
        standard = "A4 "
    elif abs(lo - 215.9) <= 3 and abs(hi - 279.4) <= 3:
        standard = "Letter "
    elif abs(lo - 297) <= 3 and abs(hi - 420) <= 3:
        standard = "A3 "
    return f"{standard}{w_mm}x{h_mm}mm ({orient})"


def count_catalog_acroform_fields_fitz(doc: Any) -> int:
    """Count document-level `/Catalog -> /AcroForm -> /Fields` entries using pure PyMuPDF."""
    try:
        cat = doc.pdf_catalog()
        af = doc.xref_get_key(cat, "AcroForm")
        if af[0] == "null":
            return 0
        if af[0] == "xref":
            f_key = doc.xref_get_key(int(af[1].split()[0]), "Fields")
        else:
            f_key = doc.xref_get_key(cat, "AcroForm/Fields")
        if f_key[0] != "array":
            return 0
        refs = [int(m) for m in re.findall(r"(\d+)\s+0\s+R", f_key[1])]
        terminal_fields: set[tuple[int, str]] = set()
        stack = list(refs)
        seen: set[int] = set()
        while stack:
            xr = stack.pop()
            if xr in seen:
                continue
            seen.add(xr)
            t_key = doc.xref_get_key(xr, "T")
            kids_key = doc.xref_get_key(xr, "Kids")
            kid_refs = [int(m) for m in re.findall(r"(\d+)\s+0\s+R", kids_key[1])] if kids_key[0] == "array" else []
            # A field with /T and no named child subfields (only widget kids or no kids) is a logical field
            has_named_child = False
            for kr in kid_refs:
                kt = doc.xref_get_key(kr, "T")
                if kt[0] == "string" and kt[1]:
                    has_named_child = True
                stack.append(kr)
            if t_key[0] == "string" and not has_named_child:
                terminal_fields.add((xr, t_key[1]))
        return len(terminal_fields)
    except Exception:
        return 0


def _summarize_pypdf_structure(reader_or_writer: Any) -> dict[str, int]:
    """Count pages, outline bookmarks, document-level AcroForm fields, and page widgets via pypdf."""
    def _count_outline(items: Any) -> int:
        total = 0
        for it in items or []:
            if isinstance(it, list):
                total += _count_outline(it)
            else:
                total += 1
        return total

    pages = len(reader_or_writer.pages)
    try:
        outline_count = _count_outline(getattr(reader_or_writer, "outline", []))
    except Exception:
        outline_count = 0
    try:
        fields = reader_or_writer.get_fields() or {}
        doc_fields = len(fields)
    except Exception:
        doc_fields = 0

    widgets = 0
    links = 0
    for pg in reader_or_writer.pages:
        annots = pg.get("/Annots")
        if not annots:
            continue
        try:
            annot_list = annots.get_object() if hasattr(annots, "get_object") else annots
            for a_ref in annot_list:
                a_obj = a_ref.get_object() if hasattr(a_ref, "get_object") else a_ref
                sub = str(a_obj.get("/Subtype", ""))
                if sub == "/Widget":
                    widgets += 1
                elif sub == "/Link":
                    links += 1
        except Exception:
            pass
    return {
        "pages": pages,
        "bookmarks": outline_count,
        "doc_form_fields": doc_fields,
        "page_widgets": widgets,
        "links": links,
    }


def _namespace_colliding_acroform_fields(src_path: Path, seen_names: set[str], doc_idx: int) -> tuple[Any, dict[str, str]]:
    """Clone `src_path` in memory via pypdf and rename colliding top-level AcroForm field `/T` names."""
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import NameObject, TextStringObject

    reader = PdfReader(src_path)
    fields = reader.get_fields() or {}
    collisions = {name for name in fields.keys() if name in seen_names}
    if not collisions:
        seen_names.update(fields.keys())
        return str(src_path), {}

    cloned = PdfWriter(clone_from=src_path)
    renamed: dict[str, str] = {}
    root = cloned._root_object
    acro = root.get("/AcroForm")
    if acro:
        acro_obj = acro.get_object() if hasattr(acro, "get_object") else acro
        f_arr = acro_obj.get("/Fields")
        if f_arr:
            f_list = f_arr.get_object() if hasattr(f_arr, "get_object") else f_arr
            for f_ref in f_list:
                f_obj = f_ref.get_object() if hasattr(f_ref, "get_object") else f_ref
                orig_t = str(f_obj.get("/T", ""))
                if orig_t in collisions or orig_t in seen_names:
                    cand = f"doc{doc_idx}_{orig_t}"
                    k = 2
                    while cand in seen_names:
                        cand = f"doc{doc_idx}_{k}_{orig_t}"
                        k += 1
                    f_obj[NameObject("/T")] = TextStringObject(cand)
                    renamed[orig_t] = cand
                    seen_names.add(cand)
                elif orig_t:
                    seen_names.add(orig_t)
    return cloned, renamed


# ---------------------------------------------------------------------------
# Subcommands
# ---------------------------------------------------------------------------

def cmd_inspect(args: argparse.Namespace) -> int:
    import pymupdf as fitz

    pdf_path = Path(args.input).resolve()
    if not pdf_path.is_file():
        print(f"ERROR: File not found: {pdf_path}", file=sys.stderr)
        return 2

    doc = fitz.open(pdf_path)
    try:
        encrypted = doc.is_encrypted
        needs_pass = doc.needs_pass

        if needs_pass:
            report = {
                "file": str(pdf_path),
                "size_kb": round(pdf_path.stat().st_size / 1024, 1),
                "encrypted": True,
                "needs_password": True,
                "recommended_route": "Decrypt first with `pdf_ops.py decrypt`",
            }
            print(json.dumps(report, ensure_ascii=False, indent=2))
            return 0

        page_count = doc.page_count
        meta = doc.metadata or {}
        toc = doc.get_toc() or []
        doc_form_fields_count = count_catalog_acroform_fields_fitz(doc)

        born_digital_pages: list[int] = []
        ocr_needed_pages: list[int] = []
        vector_only_pages: list[int] = []
        blank_pages: list[int] = []
        page_classifications: list[dict[str, Any]] = []

        total_chars = 0
        total_images = 0
        total_widgets = 0
        total_links = 0
        widget_names: list[str] = []
        size_counter: dict[str, int] = {}
        rotations_found: dict[str, int] = {}
        previews: list[dict[str, Any]] = []

        for idx in range(page_count):
            page = doc.load_page(idx)
            pno = idx + 1
            rect = page.rect
            sz = page_size_label(rect.width, rect.height)
            size_counter[sz] = size_counter.get(sz, 0) + 1
            rot_key = f"{page.rotation}deg"
            rotations_found[rot_key] = rotations_found.get(rot_key, 0) + 1

            txt = page.get_text("text").strip()
            imgs = page.get_images(full=False)
            drws = page.get_drawings()
            widgets = list(page.widgets() or [])
            links = page.get_links() or []

            n_chars = len(txt)
            n_imgs = len(imgs)
            n_drws = len(drws)
            n_wid = len(widgets)

            total_chars += n_chars
            total_images += n_imgs
            total_widgets += n_wid
            total_links += len(links)

            for w in widgets:
                if w.field_name and len(widget_names) < 30:
                    widget_names.append(f"{w.field_name} ({w.field_type_string})")

            if n_chars >= 30 or (n_chars > 0 and n_imgs == 0):
                p_type = "born-digital"
                born_digital_pages.append(pno)
            elif n_imgs > 0:
                p_type = "scanned-image"
                ocr_needed_pages.append(pno)
            elif n_drws > 0 or n_wid > 0:
                p_type = "vector-only"
                vector_only_pages.append(pno)
            else:
                p_type = "blank"
                blank_pages.append(pno)

            if page_count <= 60:
                page_classifications.append({
                    "page": pno,
                    "type": p_type,
                    "chars": n_chars,
                    "images": n_imgs,
                    "drawings": n_drws,
                    "widgets": n_wid,
                    "rotation": page.rotation,
                })

            if idx < args.preview_pages:
                snippet = re.sub(r"\s+", " ", txt)[:160]
                previews.append({
                    "page": pno,
                    "type": p_type,
                    "chars": n_chars,
                    "images": n_imgs,
                    "snippet": snippet,
                })

        if page_count == 0 or len(blank_pages) == page_count:
            pdf_type = "blank"
        elif len(ocr_needed_pages) == page_count:
            pdf_type = "scanned-image-only"
        elif len(ocr_needed_pages) > 0 and len(born_digital_pages) > 0:
            pdf_type = "hybrid-text-and-scan"
        elif len(ocr_needed_pages) > 0:
            pdf_type = "scanned-with-blank-or-vector"
        elif len(born_digital_pages) == 0 and len(vector_only_pages) > 0:
            pdf_type = "vector-only"
        else:
            pdf_type = "born-digital"

        routes: list[str] = []
        if total_widgets > 0 or doc_form_fields_count > 0:
            routes.append("Interactive AcroForm detected -> use `forms-list` / `forms-fill` (keep editable by default)")
        if pdf_type == "scanned-image-only" or pdf_type == "scanned-with-blank-or-vector":
            routes.append(
                f"Scanned PDF (OCR needed on pages {ocr_needed_pages}) -> render PNGs via `render --pages all` for VLM reading, or run MinerU/Docling OCR"
            )
        elif pdf_type == "hybrid-text-and-scan":
            routes.append(
                f"Hybrid PDF detected: plain text extraction will MISS scanned pages {ocr_needed_pages}! "
                "Extract born-digital pages directly, run VLM/OCR ONLY on `ocr_needed_pages`, and merge results in original page order."
            )
        elif pdf_type == "vector-only":
            routes.append(
                f"Vector-only PDF (0 extractable text chars; drawings/outlines on pages {vector_only_pages}) -> render PNGs with `render` for visual reading/OCR"
            )
        elif pdf_type == "blank":
            routes.append("Blank PDF (no extractable text, images, vector drawings, or form widgets)")
        else:
            routes.append(
                "Text layer intact -> `extract-text`/`extract-tables` for reading; `pdf_ops.py` for structure-preserving page/stamp edits; "
                "`document_ops.py convert pdf-reformat` for layout reformatting"
            )

        report = {
            "file": str(pdf_path),
            "size_kb": round(pdf_path.stat().st_size / 1024, 1),
            "pages": page_count,
            "encrypted": encrypted,
            "pdf_type": pdf_type,
            "text_pages": len(born_digital_pages),
            "scan_like_pages": len(ocr_needed_pages),
            "vector_only_pages": vector_only_pages,
            "blank_pages": blank_pages,
            "ocr_needed_pages": ocr_needed_pages,
            "total_chars": total_chars,
            "total_images": total_images,
            "doc_form_fields_count": doc_form_fields_count,
            "form_fields_count": total_widgets,
            "form_fields_sample": widget_names,
            "internal_links_count": total_links,
            "page_sizes": size_counter,
            "page_rotations": rotations_found,
            "bookmarks_count": len(toc),
            "bookmarks_sample": [[lvl, title, p] for lvl, title, p in toc[:15]],
            "metadata": {k: v for k, v in meta.items() if v},
            "page_classifications": page_classifications,
            "previews": previews,
            "recommended_routes": routes,
        }
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0
    finally:
        doc.close()


def cmd_merge(args: argparse.Namespace) -> int:
    import io
    from pypdf import PdfReader, PdfWriter

    in_paths: list[Path] = []
    for item in args.inputs:
        p = Path(item).resolve()
        if not p.is_file():
            print(f"ERROR: Input not found: {p}", file=sys.stderr)
            return 2
        in_paths.append(p)

    with staged_output_file(
        in_paths,
        args.output,
        suffix="merged",
        ext=".pdf",
        overwrite=args.overwrite,
        validate_kind="pdf",
    ) as ctx:
        writer = PdfWriter()
        seen_field_names: set[str] = set()
        renamed_fields_report: dict[str, dict[str, str]] = {}
        page_offset = 0

        for doc_idx, p in enumerate(in_paths, start=1):
            reader_check = PdfReader(p)
            page_len = len(reader_check.pages)

            if args.share_duplicate_fields:
                append_source: Any = str(p)
            else:
                cloned_or_path, renamed_map = _namespace_colliding_acroform_fields(p, seen_field_names, doc_idx)
                if renamed_map:
                    renamed_fields_report[p.name] = renamed_map
                    buf = io.BytesIO()
                    cloned_or_path.write(buf)
                    buf.seek(0)
                    append_source = buf
                else:
                    append_source = str(p)

            # `writer.append(..., import_outline=True)` preserves original bookmark hierarchies,
            # internal links (shifted to new page offset), and document-level `/AcroForm` fields!
            writer.append(append_source, import_outline=True)
            if args.add_bookmarks:
                writer.add_outline_item(title=f"[{p.stem}]", page_number=page_offset)
            page_offset += page_len

        with open(ctx["tmp_path"], "wb") as f:
            writer.write(f)

    out_reader = PdfReader(ctx["final_path"])
    out_struct = _summarize_pypdf_structure(out_reader)
    print(json.dumps({
        "status": "ok",
        "action": "merge",
        "output": str(ctx["final_path"]),
        "total_pages": out_struct["pages"],
        "structure_preserved": out_struct,
        "renamed_duplicate_fields": renamed_fields_report,
    }, ensure_ascii=False))
    return 0


def _append_selected_pages_preserving_structure(src: Path, indices: list[int]) -> tuple[Any, list[str]]:
    """Build a `PdfWriter` containing `indices` (0-based) from `src` while preserving outlines, links, & AcroForms."""
    import copy
    import io
    from pypdf import PdfWriter
    from pypdf.generic import ArrayObject, NameObject, NumberObject, TextStringObject

    warnings: list[str] = []
    if len(set(indices)) == len(indices):
        writer = PdfWriter()
        writer.append(str(src), pages=indices, import_outline=True)
        return writer, warnings

    # Duplicate pages requested (e.g. `1,1,2,3` or `3,1,1,3`):
    # 1. Append `unique_ordered` in a single batch so pypdf preserves ALL cross-page internal `/Link`
    #    destinations among kept pages as well as bookmarks and primary `/AcroForm` fields!
    unique_ordered = list(dict.fromkeys(indices))
    base_writer = PdfWriter()
    base_writer.append(str(src), pages=unique_ordered, import_outline=True)
    primary_page_for_src = {s_idx: base_writer.pages[pos] for pos, s_idx in enumerate(unique_ordered)}

    # 2. For repeated occurrences (`occ >= 2`) of any page, clone with collision-free namespaced AcroForm `/T` names,
    #    append the single page, copy resolved `/Subtype /Link` annotations from `primary_page_for_src[s_idx]`,
    #    and reorder `/Pages /Kids` to match `indices` exactly.
    from pypdf import PdfReader as _DupReader
    used_dup_field_names: set[str] = set((_DupReader(src).get_fields() or {}).keys())
    seen_occ: dict[int, int] = {}
    slot_pages: list[Any] = []
    for s_idx in indices:
        occ = seen_occ.get(s_idx, 0) + 1
        seen_occ[s_idx] = occ
        if occ == 1:
            slot_pages.append(primary_page_for_src[s_idx])
        else:
            cw = PdfWriter(clone_from=src)
            renamed_here: dict[str, str] = {}
            acro = cw._root_object.get("/AcroForm")
            if acro:
                acro_obj = acro.get_object() if hasattr(acro, "get_object") else acro
                f_arr = acro_obj.get("/Fields")
                if f_arr:
                    f_list = f_arr.get_object() if hasattr(f_arr, "get_object") else f_arr
                    for f_ref in f_list:
                        fo = f_ref.get_object() if hasattr(f_ref, "get_object") else f_ref
                        orig_t = str(fo.get("/T", ""))
                        if orig_t:
                            new_t = f"dup{occ}_{orig_t}"
                            k_try = 2
                            while new_t in used_dup_field_names:
                                new_t = f"dup{occ}_{k_try}_{orig_t}"
                                k_try += 1
                            fo[NameObject("/T")] = TextStringObject(new_t)
                            renamed_here[orig_t] = new_t
                            used_dup_field_names.add(new_t)
            if renamed_here:
                warnings.append(f"Duplicated page {s_idx + 1} (copy #{occ}): namespaced form fields {renamed_here}")
            buf = io.BytesIO()
            cw.write(buf)
            buf.seek(0)
            before_len = len(base_writer.pages)
            base_writer.append(buf, pages=[s_idx], import_outline=False)
            dup_pg = base_writer.pages[before_len]

            prim_pg = primary_page_for_src[s_idx]
            if "/Annots" in prim_pg:
                prim_annots = prim_pg["/Annots"].get_object()
                dup_annots = dup_pg.get("/Annots")
                dup_list = dup_annots.get_object() if dup_annots else ArrayObject()
                for a_ref in prim_annots:
                    ao = a_ref.get_object() if hasattr(a_ref, "get_object") else a_ref
                    if str(ao.get("/Subtype", "")) == "/Link":
                        cloned_link = copy.copy(ao)
                        if "/P" in cloned_link:
                            cloned_link[NameObject("/P")] = dup_pg.indirect_reference
                        dup_list.append(base_writer._add_object(cloned_link))
                if len(dup_list) > 0:
                    dup_pg[NameObject("/Annots")] = dup_list
            slot_pages.append(dup_pg)

    pages_root = base_writer._pages.get_object()
    pages_root[NameObject("/Kids")] = ArrayObject([pg.indirect_reference for pg in slot_pages])
    pages_root[NameObject("/Count")] = NumberObject(len(slot_pages))
    for pg in slot_pages:
        pg[NameObject("/Parent")] = base_writer._pages
    return base_writer, warnings


def cmd_split(args: argparse.Namespace) -> int:
    from pypdf import PdfReader

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2
    reader = PdfReader(src)
    src_struct = _summarize_pypdf_structure(reader)
    total = len(reader.pages)
    out_dir = Path(args.out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    outputs: list[str] = []
    warnings: list[str] = []
    structure_summaries: list[dict[str, Any]] = []

    if args.pages:
        indices = parse_page_spec(args.pages, total)
        # Note: when `args.output` is None, allocate_output_path treats it as a DEFAULT path inside `out_dir`,
        # auto-incrementing `<stem>_extract.pdf` -> `<stem>_extract_v2.pdf` on subsequent runs!
        with staged_output_file(
            [src],
            args.output,
            default_dir=out_dir,
            default_stem=src.stem,
            suffix="extract",
            ext=".pdf",
            overwrite=args.overwrite,
            validate_kind="pdf",
        ) as ctx:
            writer, w_list = _append_selected_pages_preserving_structure(src, indices)
            warnings.extend(w_list)
            with open(ctx["tmp_path"], "wb") as f:
                writer.write(f)
        out_path = ctx["final_path"]
        outputs.append(str(out_path))
        out_struct = _summarize_pypdf_structure(PdfReader(out_path))
        if out_struct["bookmarks"] < src_struct["bookmarks"]:
            warnings.append(
                f"Dropped {src_struct['bookmarks'] - out_struct['bookmarks']} bookmark(s) targeting excluded pages."
            )
        if out_struct["doc_form_fields"] < src_struct["doc_form_fields"]:
            warnings.append(
                f"Excluded {src_struct['doc_form_fields'] - out_struct['doc_form_fields']} form field(s) located on unextracted pages."
            )
        structure_summaries.append(out_struct)
    else:
        for idx in range(total):
            page_tag = f"p{idx + 1:03d}"
            explicit_target = str(out_dir / f"{src.stem}_{page_tag}.pdf") if args.overwrite else None
            with staged_output_file(
                [src],
                explicit_target,
                default_dir=out_dir,
                default_stem=src.stem,
                suffix=page_tag,
                ext=".pdf",
                overwrite=args.overwrite,
                validate_kind="pdf",
            ) as ctx:
                writer, w_list = _append_selected_pages_preserving_structure(src, [idx])
                warnings.extend(w_list)
                with open(ctx["tmp_path"], "wb") as f:
                    writer.write(f)
            outputs.append(str(ctx["final_path"]))

    print(json.dumps({
        "status": "ok",
        "action": "split",
        "files_created": len(outputs),
        "outputs": outputs[:20],
        "source_structure": src_struct,
        "output_structure": structure_summaries[0] if len(structure_summaries) == 1 else None,
        "warnings": warnings,
    }, ensure_ascii=False))
    return 0


def cmd_reorder(args: argparse.Namespace) -> int:
    from pypdf import PdfReader

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2
    reader = PdfReader(src)
    src_struct = _summarize_pypdf_structure(reader)
    indices = parse_page_spec(args.pages, len(reader.pages))

    with staged_output_file(
        [src],
        args.output,
        suffix="reordered",
        ext=".pdf",
        overwrite=args.overwrite,
        validate_kind="pdf",
    ) as ctx:
        writer, warnings = _append_selected_pages_preserving_structure(src, indices)
        with open(ctx["tmp_path"], "wb") as f:
            writer.write(f)

    out_struct = _summarize_pypdf_structure(PdfReader(ctx["final_path"]))
    if out_struct["bookmarks"] < src_struct["bookmarks"]:
        warnings.append(
            f"Dropped {src_struct['bookmarks'] - out_struct['bookmarks']} bookmark(s) targeting deleted pages."
        )
    if out_struct["doc_form_fields"] < src_struct["doc_form_fields"]:
        warnings.append(
            f"Dropped {src_struct['doc_form_fields'] - out_struct['doc_form_fields']} form field(s) located on deleted pages."
        )
    if out_struct["links"] < src_struct["links"]:
        warnings.append(
            f"Dropped {src_struct['links'] - out_struct['links']} link(s) from/to deleted pages."
        )

    print(json.dumps({
        "status": "ok",
        "action": "reorder",
        "output": str(ctx["final_path"]),
        "pages": len(indices),
        "source_structure": src_struct,
        "output_structure": out_struct,
        "warnings": warnings,
    }, ensure_ascii=False))
    return 0


def cmd_rotate(args: argparse.Namespace) -> int:
    from pypdf import PdfReader, PdfWriter

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2
    src_reader = PdfReader(src)
    src_struct = _summarize_pypdf_structure(src_reader)
    targets = set(parse_page_spec(args.pages, len(src_reader.pages)))

    with staged_output_file(
        [src],
        args.output,
        suffix="rotated",
        ext=".pdf",
        overwrite=args.overwrite,
        validate_kind="pdf",
    ) as ctx:
        # Clone full document tree so 100% of outlines, internal links, and Catalog `/AcroForm` survive
        writer = PdfWriter(clone_from=src)
        for idx in sorted(targets):
            writer.pages[idx].rotate(args.angle)
        with open(ctx["tmp_path"], "wb") as f:
            writer.write(f)

    out_struct = _summarize_pypdf_structure(PdfReader(ctx["final_path"]))
    print(json.dumps({
        "status": "ok",
        "action": "rotate",
        "output": str(ctx["final_path"]),
        "rotated_pages": len(targets),
        "angle": args.angle,
        "source_structure": src_struct,
        "output_structure": out_struct,
    }, ensure_ascii=False))
    return 0


def cmd_crop(args: argparse.Namespace) -> int:
    import pymupdf as fitz

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2

    with staged_output_file(
        [src],
        args.output,
        suffix="cropped",
        ext=".pdf",
        overwrite=args.overwrite,
        validate_kind="pdf",
    ) as ctx:
        doc = fitz.open(src)
        cropped_count = 0
        try:
            targets = sorted(set(parse_page_spec(args.pages, doc.page_count)))
            margin_pt = args.margin_mm * 72.0 / 25.4
            for idx in targets:
                page = doc.load_page(idx)
                mb = page.mediabox
                cb = page.cropbox

                if args.coord_space == "raw":
                    # Operate directly in unrotated MediaBox/CropBox space
                    if args.box:
                        l_pt, t_pt, r_pt, b_pt = [float(x) * 72.0 / 25.4 for x in args.box.split(",")]
                        cand_mb = fitz.Rect(cb.x0 + l_pt, cb.y0 + t_pt, cb.x1 - r_pt, cb.y1 - b_pt)
                    else:
                        raise ValueError("--coord-space raw requires explicit --box left,top,right,bottom.")
                else:
                    # Visual reading orientation (`page.rect` is always `(0, 0, W_vis, H_vis)`)
                    vis = page.rect
                    if args.box:
                        parts = [float(x) * 72.0 / 25.4 for x in args.box.split(",")]
                        if len(parts) != 4:
                            raise ValueError("--box must have 4 comma-separated mm values: left,top,right,bottom")
                        l_pt, t_pt, r_pt, b_pt = parts
                        vis_crop = fitz.Rect(vis.x0 + l_pt, vis.y0 + t_pt, vis.x1 - r_pt, vis.y1 - b_pt)
                    else:
                        bbox = fitz.Rect()
                        for b in page.get_text("blocks"):
                            bbox |= fitz.Rect(b[:4])
                        for img in page.get_image_info(xrefs=False):
                            bbox |= fitz.Rect(img["bbox"])
                        for drw in page.get_drawings():
                            if drw.get("rect"):
                                bbox |= fitz.Rect(drw["rect"])
                        for w in page.widgets() or []:
                            if w.rect:
                                bbox |= fitz.Rect(w.rect)
                        if bbox.is_empty or bbox.width < 10 or bbox.height < 10:
                            continue
                        vis_crop = fitz.Rect(
                            max(vis.x0, bbox.x0 - margin_pt),
                            max(vis.y0, bbox.y0 - margin_pt),
                            min(vis.x1, bbox.x1 + margin_pt),
                            min(vis.y1, bbox.y1 + margin_pt),
                        )

                    if vis_crop.is_empty or vis_crop.width <= 20 or vis_crop.height <= 20:
                        raise ValueError(f"Page {idx + 1}: requested crop leaves <= 20pt width/height ({vis_crop}).")

                    # Map visual `page.rect` space -> unrotated CropBox-local space -> MediaBox space
                    local_unrot = (vis_crop * page.derotation_matrix).normalize()
                    cand_mb = fitz.Rect(
                        cb.x0 + local_unrot.x0,
                        cb.y0 + local_unrot.y0,
                        cb.x0 + local_unrot.x1,
                        cb.y0 + local_unrot.y1,
                    )

                # Clamp strictly within MediaBox so `CropBox not in MediaBox` never occurs
                clamped = fitz.Rect(
                    max(mb.x0, cand_mb.x0),
                    max(mb.y0, cand_mb.y0),
                    min(mb.x1, cand_mb.x1),
                    min(mb.y1, cand_mb.y1),
                )
                if clamped.width > 20 and clamped.height > 20:
                    page.set_cropbox(clamped)
                    cropped_count += 1

            doc.save(ctx["tmp_path"], garbage=4, deflate=True)
        finally:
            doc.close()

    print(json.dumps({
        "status": "ok",
        "action": "crop",
        "output": str(ctx["final_path"]),
        "coord_space": args.coord_space,
        "cropped_pages": cropped_count,
    }, ensure_ascii=False))
    return 0


def _collect_image_stats(doc: Any, dpi_threshold: int = 0) -> dict[str, Any]:
    """Collect unique embedded image dimensions and effective page-rendered DPI estimates."""
    images_by_xref: dict[int, tuple[int, int]] = {}
    eligible_high_dpi = 0
    for idx in range(doc.page_count):
        pg = doc.load_page(idx)
        for info in pg.get_image_info(xrefs=True):
            xr = int(info.get("xref") or 0)
            w_px = int(info.get("width") or 0)
            h_px = int(info.get("height") or 0)
            if xr > 0:
                images_by_xref[xr] = (w_px, h_px)
            bbox = info.get("bbox")
            if dpi_threshold > 0 and bbox and w_px > 0 and h_px > 0:
                bw = abs(float(bbox[2]) - float(bbox[0]))
                bh = abs(float(bbox[3]) - float(bbox[1]))
                if bw > 1 and bh > 1:
                    eff_dpi = max(w_px * 72.0 / bw, h_px * 72.0 / bh)
                    if eff_dpi >= dpi_threshold:
                        eligible_high_dpi += 1
    total_pixels = sum(w * h for w, h in images_by_xref.values())
    sample_dims = [f"{w}x{h}" for w, h in list(images_by_xref.values())[:10]]
    return {
        "unique_images": len(images_by_xref),
        "total_pixels": total_pixels,
        "eligible_above_threshold": eligible_high_dpi,
        "dims_by_xref": images_by_xref,
        "sample_dimensions": sample_dims,
    }


def cmd_compress(args: argparse.Namespace) -> int:
    import pymupdf as fitz

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2
    orig_kb = src.stat().st_size / 1024.0
    dpi_threshold = (args.image_dpi + 30) if (args.image_dpi and args.image_dpi > 0) else 0

    downsample_status = "not_requested"
    downsample_error: str | None = None
    warnings: list[str] = []

    with staged_output_file(
        [src],
        args.output,
        suffix="compressed",
        ext=".pdf",
        overwrite=args.overwrite,
        validate_kind="pdf",
    ) as ctx:
        doc = fitz.open(src)
        try:
            before_imgs = _collect_image_stats(doc, dpi_threshold=dpi_threshold)
            if args.image_dpi and args.image_dpi > 0:
                if not hasattr(doc, "rewrite_images"):
                    downsample_status = "unsupported_in_pymupdf_version"
                    warnings.append(
                        f"PyMuPDF {getattr(fitz, '__version__', 'unknown')} lacks `Document.rewrite_images`; only lossless stream compression applied."
                    )
                else:
                    try:
                        doc.rewrite_images(
                            dpi_threshold=dpi_threshold,
                            dpi_target=args.image_dpi,
                            quality=args.quality,
                        )
                    except Exception as exc:
                        downsample_status = "error"
                        downsample_error = f"{type(exc).__name__}: {exc}"
                        warnings.append(f"Image downsampling raised {downsample_error}; saved stream-compressed PDF.")
            doc.save(ctx["tmp_path"], garbage=4, deflate=True, clean=True)
        finally:
            doc.close()

    # Re-open committed output to verify actual image pixel changes
    out_doc = fitz.open(ctx["final_path"])
    try:
        after_imgs = _collect_image_stats(out_doc, dpi_threshold=dpi_threshold)
    finally:
        out_doc.close()

    if args.image_dpi and args.image_dpi > 0 and downsample_status not in ("unsupported_in_pymupdf_version", "error"):
        if before_imgs["unique_images"] == 0 or before_imgs["eligible_above_threshold"] == 0:
            downsample_status = "no_images_above_threshold"
        elif after_imgs["total_pixels"] < before_imgs["total_pixels"]:
            downsample_status = "applied"
        else:
            downsample_status = "unchanged_by_backend"
            warnings.append(
                f"PyMuPDF {getattr(fitz, '__version__', 'unknown')} kept image dimensions unchanged ({before_imgs['sample_dimensions']})."
            )

    new_kb = ctx["final_path"].stat().st_size / 1024.0
    ratio = round((1.0 - new_kb / orig_kb) * 100, 1) if orig_kb > 0 else 0.0
    ok_flag = not (
        args.require_downsample
        and args.image_dpi
        and args.image_dpi > 0
        and downsample_status in ("unsupported_in_pymupdf_version", "error", "unchanged_by_backend")
    )

    payload = {
        "status": "ok" if ok_flag else "error",
        "action": "compress",
        "output": str(ctx["final_path"]),
        "orig_kb": round(orig_kb, 1),
        "new_kb": round(new_kb, 1),
        "saved_percent": ratio,
        "stream_compression": {"applied": True, "garbage": 4, "deflate": True},
        "image_downsampling": {
            "requested_dpi": args.image_dpi,
            "status": downsample_status,
            "error": downsample_error,
            "images_before": before_imgs["unique_images"],
            "eligible_high_dpi_images": before_imgs["eligible_above_threshold"],
            "sample_dimensions_before": before_imgs["sample_dimensions"],
            "sample_dimensions_after": after_imgs["sample_dimensions"],
            "pixels_before": before_imgs["total_pixels"],
            "pixels_after": after_imgs["total_pixels"],
        },
        "warnings": warnings,
    }
    print(json.dumps(payload, ensure_ascii=False))
    return 0 if ok_flag else 1


def cmd_encrypt(args: argparse.Namespace) -> int:
    import pymupdf

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2
    with staged_output_file(
        [src],
        args.output,
        suffix="encrypted",
        ext=".pdf",
        overwrite=args.overwrite,
        validate_kind="pdf",
    ) as ctx:
        doc = pymupdf.open(src)
        try:
            perm = int(
                pymupdf.PDF_PERM_ACCESSIBILITY
                | pymupdf.PDF_PERM_PRINT
                | pymupdf.PDF_PERM_COPY
            )
            doc.save(
                ctx["tmp_path"],
                encryption=pymupdf.PDF_ENCRYPT_AES_256,
                user_pw=args.user_pw,
                owner_pw=args.owner_pw or args.user_pw,
                permissions=perm,
                garbage=4,
                deflate=True,
            )
        finally:
            doc.close()
    print(json.dumps({"status": "ok", "action": "encrypt", "output": str(ctx["final_path"]), "algorithm": "AES-256"}, ensure_ascii=False))
    return 0


def cmd_decrypt(args: argparse.Namespace) -> int:
    import pymupdf

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2
    with staged_output_file(
        [src],
        args.output,
        suffix="decrypted",
        ext=".pdf",
        overwrite=args.overwrite,
        validate_kind="pdf",
    ) as ctx:
        doc = pymupdf.open(src)
        try:
            if doc.needs_pass:
                ok = doc.authenticate(args.password)
                if not ok:
                    print("ERROR: Incorrect PDF password.", file=sys.stderr)
                    return 3
            doc.save(ctx["tmp_path"], encryption=pymupdf.PDF_ENCRYPT_NONE, garbage=4, deflate=True)
        finally:
            doc.close()
    print(json.dumps({"status": "ok", "action": "decrypt", "output": str(ctx["final_path"])}, ensure_ascii=False))
    return 0


def _wrap_text_to_width(text: str, font_obj: Any, fontsize: float, max_width: float) -> str:
    """Wrap long lines (including continuous no-space Chinese strings) so `insert_textbox` can break lines cleanly."""
    out_lines: list[str] = []
    for raw_line in text.splitlines() or [""]:
        if not raw_line:
            out_lines.append("")
            continue
        if font_obj.text_length(raw_line, fontsize=fontsize) <= max_width:
            out_lines.append(raw_line)
            continue
        cur = ""
        for ch in raw_line:
            cand = cur + ch
            if cur and font_obj.text_length(cand, fontsize=fontsize) > max_width:
                out_lines.append(cur)
                cur = ch
            else:
                cur = cand
        if cur:
            out_lines.append(cur)
    return "\n".join(out_lines)


def _fit_and_draw_hf_box(
    ov_page: Any,
    *,
    is_header: bool,
    vis_w: float,
    vis_h: float,
    text: str,
    font_name: str,
    font_file: str | None,
    font_obj: Any,
    start_size: float,
    min_size: float,
    color: tuple[float, float, float],
) -> tuple[bool, float]:
    """Draw a header or footer in visual coordinates, auto-wrapping & shrinking font if needed.

    Returns `(succeeded, used_fontsize)`. Never silently drops overflowing text.
    """
    import pymupdf as fitz

    x_pad = min(36.0, max(12.0, vis_w * 0.06))
    avail_w = max(20.0, vis_w - 2 * x_pad)

    # Probe descending font sizes on a disposable scratch page first so failed attempts leave zero ink
    cur_size = float(start_size)
    floor_size = max(5.0, min(float(min_size), cur_size))
    chosen_size: float | None = None
    chosen_text = text
    chosen_rect: Any = None

    while cur_size >= floor_size - 1e-6:
        wrapped = _wrap_text_to_width(text, font_obj, cur_size, avail_w - 4.0)
        n_lines = max(1, wrapped.count("\n") + 1)
        box_h = min(max(24.0, cur_size * 1.55 * n_lines + 4.0), max(34.0, vis_h * 0.14))
        if is_header:
            rect = fitz.Rect(x_pad, 8.0, vis_w - x_pad, 8.0 + box_h)
        else:
            rect = fitz.Rect(x_pad, vis_h - 8.0 - box_h, vis_w - x_pad, vis_h - 8.0)

        probe_doc = fitz.open()
        try:
            pp = probe_doc.new_page(width=vis_w, height=vis_h)
            if font_file:
                pp.insert_font(fontname=font_name, fontfile=font_file)
            rc = pp.insert_textbox(
                rect,
                wrapped,
                fontname=font_name,
                fontsize=cur_size,
                color=color,
                align=fitz.TEXT_ALIGN_CENTER,
            )
        finally:
            probe_doc.close()

        if rc >= 0:
            chosen_size = round(cur_size, 2)
            chosen_text = wrapped
            chosen_rect = rect
            break
        cur_size -= 0.5

    if chosen_size is None or chosen_rect is None:
        return False, 0.0

    rc_real = ov_page.insert_textbox(
        chosen_rect,
        chosen_text,
        fontname=font_name,
        fontsize=chosen_size,
        color=color,
        align=fitz.TEXT_ALIGN_CENTER,
        overlay=True,
    )
    return (rc_real >= 0), chosen_size


def cmd_stamp(args: argparse.Namespace) -> int:
    import pymupdf as fitz

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2
    font_file, font_label = find_cjk_font()
    font_name = "cjkfont" if font_file else "helv"
    font_obj = fitz.Font(fontfile=font_file) if font_file else fitz.Font("helv")

    stamped_pages: list[int] = []
    shrunk_pages: list[dict[str, Any]] = []
    failed_pages: list[dict[str, Any]] = []

    with staged_output_file(
        [src],
        args.output,
        suffix="stamped",
        ext=".pdf",
        overwrite=args.overwrite,
        validate_kind="pdf",
    ) as ctx:
        doc = fitz.open(src)
        ov_builder = fitz.open()
        ov_final = None
        try:
            total = doc.page_count
            targets = sorted(set(parse_page_spec(args.pages, total)))
            ov_map: list[tuple[int, int]] = []  # (doc_page_idx, ov_page_idx)

            for idx in targets:
                page = doc.load_page(idx)
                vis = page.rect
                page_num = idx + 1
                ov_page = ov_builder.new_page(width=vis.width, height=vis.height)
                if font_file:
                    ov_page.insert_font(fontname=font_name, fontfile=font_file)

                page_ok = True
                page_shrink_notes: dict[str, float] = {}

                # 1. Diagonal semi-transparent watermark centered in visual reading space
                if args.watermark:
                    wm_text = args.watermark
                    wm_size = float(args.watermark_size)
                    max_diag = math.hypot(vis.width, vis.height) * 0.72
                    tw = font_obj.text_length(wm_text, fontsize=wm_size)
                    if tw > max_diag and tw > 0:
                        wm_size = max(12.0, wm_size * (max_diag / tw))
                        tw = font_obj.text_length(wm_text, fontsize=wm_size)
                    cx, cy = vis.width / 2.0, vis.height / 2.0
                    p_start = fitz.Point(cx - tw / 2.0, cy + wm_size / 3.0)
                    pivot = fitz.Point(cx, cy)
                    mat = fitz.Matrix(args.watermark_angle)
                    ov_page.insert_text(
                        p_start,
                        wm_text,
                        fontname=font_name,
                        fontsize=wm_size,
                        color=(0.55, 0.55, 0.55),
                        fill_opacity=args.watermark_opacity,
                        morph=(pivot, mat),
                        overlay=True,
                    )

                # 2. Header in visual top margin
                if args.header:
                    h_text = args.header.format(n=page_num, total=total)
                    ok_h, used_h_sz = _fit_and_draw_hf_box(
                        ov_page,
                        is_header=True,
                        vis_w=vis.width,
                        vis_h=vis.height,
                        text=h_text,
                        font_name=font_name,
                        font_file=font_file,
                        font_obj=font_obj,
                        start_size=args.hf_size,
                        min_size=args.min_hf_size,
                        color=(0.35, 0.35, 0.35),
                    )
                    if not ok_h:
                        page_ok = False
                        failed_pages.append({"page": page_num, "part": "header", "reason": "Header text overflowed even after wrapping and shrinking to min-hf-size."})
                    elif used_h_sz < args.hf_size - 0.01:
                        page_shrink_notes["header_fontsize"] = used_h_sz

                # 3. Footer / Page numbers in visual bottom margin
                footer_text = ""
                if args.footer:
                    footer_text = args.footer.format(n=page_num, total=total)
                elif args.page_numbers:
                    footer_text = args.page_num_format.format(n=page_num, total=total)

                if footer_text:
                    ok_f, used_f_sz = _fit_and_draw_hf_box(
                        ov_page,
                        is_header=False,
                        vis_w=vis.width,
                        vis_h=vis.height,
                        text=footer_text,
                        font_name=font_name,
                        font_file=font_file,
                        font_obj=font_obj,
                        start_size=args.hf_size,
                        min_size=args.min_hf_size,
                        color=(0.25, 0.25, 0.25),
                    )
                    if not ok_f:
                        page_ok = False
                        failed_pages.append({"page": page_num, "part": "footer", "reason": "Footer text overflowed even after wrapping and shrinking to min-hf-size."})
                    elif used_f_sz < args.hf_size - 0.01:
                        page_shrink_notes["footer_fontsize"] = used_f_sz

                if page_ok:
                    stamped_pages.append(page_num)
                    ov_map.append((idx, ov_builder.page_count - 1))
                    if page_shrink_notes:
                        shrunk_pages.append({"page": page_num, **page_shrink_notes})

            if failed_pages and not args.allow_overflow:
                raise RuntimeError(
                    f"Stamp failed due to overflowing header/footer on page(s): {failed_pages}"
                )

            if ov_map:
                try:
                    ov_builder.subset_fonts()
                except Exception:
                    pass
                ov_final = fitz.open("pdf", ov_builder.tobytes())
                for doc_p_idx, ov_p_idx in ov_map:
                    pg = doc.load_page(doc_p_idx)
                    mb = pg.mediabox
                    cb = pg.cropbox
                    # Exact PDF-coordinate CropBox mapped through `pg.transformation_matrix`
                    # guarantees 1-to-1 alignment across 0°/90°/180°/270° and asymmetric CropBoxes!
                    pdf_cb = fitz.Rect(cb.x0, mb.y1 - cb.y1 + mb.y0, cb.x1, mb.y1 - cb.y0 + mb.y0)
                    tar_rect = (pdf_cb * pg.transformation_matrix).normalize()
                    pg.show_pdf_page(
                        tar_rect,
                        ov_final,
                        ov_p_idx,
                        keep_proportion=False,
                        rotate=pg.rotation,
                        overlay=True,
                    )

            doc.save(ctx["tmp_path"], garbage=4, deflate=True)
        except RuntimeError as exc:
            if failed_pages and not args.allow_overflow:
                print(json.dumps({
                    "status": "error",
                    "action": "stamp",
                    "reason": str(exc),
                    "stamped_pages": len(stamped_pages),
                    "failed_pages": failed_pages,
                }, ensure_ascii=False))
                return 1
            raise
        finally:
            if ov_final is not None:
                ov_final.close()
            ov_builder.close()
            doc.close()

    print(json.dumps({
        "status": "ok" if not failed_pages else "partial",
        "action": "stamp",
        "output": str(ctx["final_path"]),
        "font_used": font_label,
        "stamped_pages": len(stamped_pages),
        "auto_shrunk_pages": shrunk_pages,
        "failed_pages": failed_pages,
        "size_kb": round(ctx["final_path"].stat().st_size / 1024.0, 1),
    }, ensure_ascii=False))
    return 0


def cmd_extract_text(args: argparse.Namespace) -> int:
    import pymupdf as fitz

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2
    doc = fitz.open(src)
    try:
        indices = parse_page_spec(args.pages, doc.page_count)
        chunks = []
        for idx in indices:
            txt = doc.load_page(idx).get_text("text").strip()
            chunks.append(f"<!-- Page {idx + 1} -->\n{txt}")
        result = "\n\n".join(chunks)
    finally:
        doc.close()

    if args.out:
        ext = Path(args.out).suffix or ".md"
        with staged_output_file(
            [src],
            args.out,
            suffix="text",
            ext=ext,
            overwrite=args.overwrite,
            validate_kind="text",
        ) as ctx:
            # Ensure non-empty valid UTF-8 write even for blank PDFs
            content = result if result else "<!-- Empty extracted text -->\n"
            ctx["tmp_path"].write_text(content, encoding="utf-8")
        print(json.dumps({
            "status": "ok",
            "action": "extract-text",
            "output": str(ctx["final_path"]),
            "pages": len(indices),
            "chars": len(result),
        }, ensure_ascii=False))
    else:
        print(result)
    return 0


def cmd_extract_tables(args: argparse.Namespace) -> int:
    import pdfplumber

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2
    extracted: list[dict[str, Any]] = []
    with pdfplumber.open(src) as pdf:
        indices = parse_page_spec(args.pages, len(pdf.pages))
        for idx in indices:
            tables = pdf.pages[idx].extract_tables() or []
            for t_idx, rows in enumerate(tables, start=1):
                cleaned = [[(c or "").strip().replace("\n", " ") for c in row] for row in rows]
                extracted.append({"page": idx + 1, "table_index": t_idx, "rows": cleaned})

    payload = json.dumps({"status": "ok", "tables_found": len(extracted), "tables": extracted}, ensure_ascii=False, indent=2)
    if args.out:
        ext = Path(args.out).suffix or ".json"
        with staged_output_file(
            [src],
            args.out,
            suffix="tables",
            ext=ext,
            overwrite=args.overwrite,
            validate_kind="json",
        ) as ctx:
            ctx["tmp_path"].write_text(payload, encoding="utf-8")
        print(json.dumps({
            "status": "ok",
            "action": "extract-tables",
            "output": str(ctx["final_path"]),
            "tables_found": len(extracted),
        }, ensure_ascii=False))
    else:
        print(payload)
    return 0


def cmd_render(args: argparse.Namespace) -> int:
    import pymupdf as fitz

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2
    out_dir = Path(args.out_dir).resolve()
    if _paths_refer_to_same_file(out_dir, src):
        raise OutputGuardError(f"out_dir cannot match input PDF path: '{out_dir}'.")
    out_dir.mkdir(parents=True, exist_ok=True)

    doc = fitz.open(src)
    rendered: list[str] = []
    try:
        if args.pages is None:
            # Default: preview first min(5, total_pages) pages without crashing on 1..4-page docs!
            indices = list(range(min(5, doc.page_count)))
        else:
            indices = parse_page_spec(args.pages, doc.page_count)
        zoom = args.dpi / 72.0
        mat = fitz.Matrix(zoom, zoom)
        for idx in indices:
            pix = doc.load_page(idx).get_pixmap(matrix=mat, alpha=False)
            page_suffix = f"page_{idx + 1:03d}"
            explicit_png = str(out_dir / f"{src.stem}_{page_suffix}.png") if args.overwrite else None
            with staged_output_file(
                [src],
                explicit_png,
                default_dir=out_dir,
                default_stem=src.stem,
                suffix=page_suffix,
                ext=".png",
                overwrite=args.overwrite,
                validate_kind="binary",
            ) as ctx:
                pix.save(ctx["tmp_path"])
            rendered.append(str(ctx["final_path"]))
    finally:
        doc.close()

    print(json.dumps({
        "status": "ok",
        "action": "render",
        "dpi": args.dpi,
        "pages_rendered": len(rendered),
        "images": rendered,
    }, ensure_ascii=False))
    return 0


def cmd_forms_list(args: argparse.Namespace) -> int:
    import pymupdf as fitz

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2
    doc = fitz.open(src)
    fields: list[dict[str, Any]] = []
    try:
        doc_fields_count = count_catalog_acroform_fields_fitz(doc)
        for idx in range(doc.page_count):
            for w in doc.load_page(idx).widgets() or []:
                on_st = None
                try:
                    if w.field_type == fitz.PDF_WIDGET_TYPE_CHECKBOX:
                        on_st = w.on_state()
                except Exception:
                    pass
                fields.append({
                    "page": idx + 1,
                    "name": w.field_name,
                    "type": w.field_type_string,
                    "value": w.field_value,
                    "on_state": on_st,
                    "choices": getattr(w, "choice_values", None),
                    "readonly": bool(w.field_flags & getattr(fitz, "PDF_FIELD_IS_READ_ONLY", 1)),
                    "rect": [round(w.rect.x0, 1), round(w.rect.y0, 1), round(w.rect.x1, 1), round(w.rect.y1, 1)],
                })
    finally:
        doc.close()
    print(json.dumps({
        "status": "ok",
        "doc_form_fields_count": doc_fields_count,
        "field_count": len(fields),
        "fields": fields,
    }, ensure_ascii=False, indent=2))
    return 0


def _contains_non_ascii(s: str) -> bool:
    return any(ord(ch) > 127 for ch in s)


MIN_READABLE_FORM_FONTSIZE = 5.5


def _parse_strict_checkbox_value(val: Any, on_state: str | None = None) -> tuple[bool, bool]:
    """Strictly parse a checkbox value without guessing ambiguous inputs.

    Returns `(is_valid, checked_bool)`.
    Accepts ONLY:
      - bool `True` / `False`
      - exact int `1` / `0` (excluding non-0/1 ints and floats)
      - unambiguous strings: `'true'/'yes'/'on'/'1'` (or exact `on_state`) vs `'false'/'no'/'off'/'0'`.
    """
    if isinstance(val, bool):
        return True, bool(val)
    if type(val) is int:
        if val == 1:
            return True, True
        if val == 0:
            return True, False
        return False, False
    if isinstance(val, str):
        norm = val.strip().lower()
        if not norm:
            return False, False
        truthy_set = {"true", "yes", "on", "1"}
        if on_state and str(on_state).strip():
            truthy_set.add(str(on_state).strip().lower())
        falsy_set = {"false", "no", "off", "0"}
        if norm in truthy_set:
            return True, True
        if norm in falsy_set:
            return True, False
        return False, False
    return False, False


def _measure_and_plan_text_widget(
    text: str,
    rect: Any,
    orig_fs: float | None,
    is_multiline: bool,
    font_file: str | None,
) -> tuple[bool, float, bool, str | None]:
    """Check whether `text` fits inside `rect` down to `MIN_READABLE_FORM_FONTSIZE`.

    Returns `(fits, chosen_fontsize, needs_custom_ap, error_reason)`.
    """
    import pymupdf as fitz

    if not text:
        return True, float(orig_fs or 11.0), False, None

    use_cjk = _contains_non_ascii(text)
    font_obj = fitz.Font(fontfile=font_file) if (use_cjk and font_file) else fitz.Font("helv")
    w_pt = max(float(rect.width), 2.0)
    h_pt = max(float(rect.height), 2.0)
    base_fs = float(orig_fs) if (orig_fs and orig_fs > 0) else min(12.0, max(7.0, h_pt * 0.58))

    if not is_multiline:
        avail_w = w_pt - 5.0
        if avail_w <= 2.0:
            return False, 0.0, False, f"widget width ({w_pt:.1f}pt) is too narrow to render text"
        tw = font_obj.text_length(text, fontsize=base_fs)
        if tw <= avail_w:
            if h_pt < base_fs * 0.85:
                base_fs = max(MIN_READABLE_FORM_FONTSIZE, h_pt * 0.72)
            return True, round(base_fs, 2), use_cjk, None

        req_fs = base_fs * (avail_w / tw) * 0.96
        if req_fs < MIN_READABLE_FORM_FONTSIZE or h_pt < MIN_READABLE_FORM_FONTSIZE * 0.85:
            return (
                False,
                round(req_fs, 2),
                False,
                f"value ({len(text)} chars) overflows widget box ({w_pt:.1f}x{h_pt:.1f}pt); "
                f"requires {req_fs:.1f}pt < minimum readable {MIN_READABLE_FORM_FONTSIZE}pt",
            )
        # Need custom `/AP /N` Form XObject even for ASCII because `/Parent` `/DA` in PDF
        # overrides `w.text_fontsize` during `w.update()` / `doc.bake()`!
        return True, round(req_fs, 2), True, None

    # Multiline widget: test wrapped `insert_textbox` down to `MIN_READABLE_FORM_FONTSIZE`
    avail_w = max(4.0, w_pt - 4.0)
    cur_fs = min(base_fs, max(MIN_READABLE_FORM_FONTSIZE, h_pt - 2.0))
    while cur_fs >= MIN_READABLE_FORM_FONTSIZE - 1e-6:
        wrapped = _wrap_text_to_width(text, font_obj, cur_fs, avail_w)
        probe = fitz.open()
        try:
            pp = probe.new_page(width=w_pt, height=h_pt)
            fname = "cjkf" if (use_cjk and font_file) else "helv"
            if use_cjk and font_file:
                pp.insert_font(fontname="cjkf", fontfile=font_file)
            rc = pp.insert_textbox(fitz.Rect(2.0, 2.0, w_pt - 2.0, h_pt - 2.0), wrapped, fontname=fname, fontsize=cur_fs)
        finally:
            probe.close()
        if rc >= 0:
            needs_ap = use_cjk or (cur_fs < base_fs - 0.05)
            return True, round(cur_fs, 2), needs_ap, None
        cur_fs -= 0.5

    return (
        False,
        0.0,
        False,
        f"multiline value ({len(text)} chars) overflows widget box ({w_pt:.1f}x{h_pt:.1f}pt) even at {MIN_READABLE_FORM_FONTSIZE}pt",
    )


def _rebuild_cjk_widget_appearances(
    doc: Any,
    ap_updates: list[dict[str, Any]],
    font_file: str | None,
) -> list[str]:
    """Rebuild crisp `/AP /N` Form XObjects for CJK or auto-shrunk ASCII widgets and patch `/Mincho` -> `/Song`."""
    import pymupdf as fitz

    warnings: list[str] = []
    if not ap_updates:
        return warnings

    has_any_cjk = False
    for item in ap_updates:
        w_xref = item["xref"]
        rect = item["rect"]
        text = item["text"]
        fs = float(item["chosen_fontsize"])
        orig_fs = float(item["fontsize"] or 0.0)
        color = item["color"] or (0, 0, 0)
        is_multiline = item["is_multiline"]
        use_cjk = _contains_non_ascii(text) and bool(font_file)
        if use_cjk:
            has_any_cjk = True

        w_pt = max(rect.width, 4.0)
        h_pt = max(rect.height, 4.0)
        if orig_fs > 0 and fs < orig_fs - 0.2:
            warnings.append(
                f"Page {item['page']} field '{item['name']}': auto-shrunk font size {orig_fs:.1f}pt -> {fs:.1f}pt to fit all {len(text)} chars."
            )

        font_obj = fitz.Font(fontfile=font_file) if (use_cjk and font_file) else fitz.Font("helv")
        fname = "cjkf" if (use_cjk and font_file) else "helv"

        tmp = fitz.open()
        try:
            tp = tmp.new_page(width=w_pt, height=h_pt)
            if use_cjk and font_file:
                tp.insert_font(fontname="cjkf", fontfile=font_file)
            if is_multiline:
                wrapped = _wrap_text_to_width(text, font_obj, fs, max(4.0, w_pt - 4.0))
                t_rect = fitz.Rect(2.0, 2.0, w_pt - 2.0, h_pt - 2.0)
                tp.insert_textbox(t_rect, wrapped, fontname=fname, fontsize=fs, color=color)
            else:
                y_base = (h_pt + fs * 0.72) / 2.0
                tp.insert_text(fitz.Point(2.5, y_base), text, fontname=fname, fontsize=fs, color=color)
            if use_cjk:
                try:
                    tmp.subset_fonts()
                except Exception:
                    pass
            tmp_pdf = fitz.open("pdf", tmp.tobytes())
            try:
                scratch_pno = doc.page_count
                sp = doc.new_page(width=w_pt, height=h_pt)
                xobj_xref = sp.show_pdf_page(fitz.Rect(0, 0, w_pt, h_pt), tmp_pdf, 0)
                doc.delete_page(scratch_pno)
            finally:
                tmp_pdf.close()
        finally:
            tmp.close()

        doc.xref_set_key(w_xref, "AP", f"<< /N {xobj_xref} 0 R >>")

    if has_any_cjk:
        # Upgrade MuPDF's default Japanese `/Mincho` (`/UniJIS-UTF16-H`) objects to Simplified Chinese `/Song` (`GB1`)
        for xref in range(1, doc.xref_length()):
            try:
                obj = doc.xref_object(xref)
            except Exception:
                continue
            if "/BaseFont /Mincho" in obj and "/UniJIS-UTF16-H" in obj:
                doc.xref_set_key(xref, "BaseFont", "/Song")
                doc.xref_set_key(xref, "Encoding", "/UniGB-UTF16-H")
            elif "/CIDSystemInfo" in obj and "(Japan1)" in obj:
                doc.xref_set_key(xref, "CIDSystemInfo", "<< /Registry (Adobe) /Ordering (GB1) /Supplement 5 >>")
                if "/BaseFont /Mincho" in obj:
                    doc.xref_set_key(xref, "BaseFont", "/Song")

    return warnings


def _extract_visible_chars_inside_rect(page: Any, rect: Any) -> str:
    """Return exact reading-order concatenation of characters visibly inside `rect`."""
    import pymupdf as fitz

    pad = fitz.Rect(rect.x0 - 2.5, rect.y0 - 6.0, rect.x1 + 2.5, rect.y1 + 6.0)
    raw = page.get_text("rawdict", clip=pad)
    chars_out: list[str] = []
    for blk in raw.get("blocks", []):
        if blk.get("type") != 0:
            continue
        for ln in blk.get("lines", []):
            for sp in ln.get("spans", []):
                for ch_info in sp.get("chars", []):
                    c = ch_info.get("c", "")
                    cb = ch_info.get("bbox")
                    if not c or not cb:
                        continue
                    cy_mid = (cb[1] + cb[3]) / 2.0
                    # Enforce strict horizontal bounds inside widget + vertical center inside widget
                    # (MuPDF `0 Tf` auto-sized fonts have ascender/descender boxes slightly taller than rect)
                    if (
                        cb[0] >= rect.x0 - 2.2
                        and cb[2] <= rect.x1 + 2.2
                        and rect.y0 - 1.5 <= cy_mid <= rect.y1 + 1.5
                    ):
                        chars_out.append(c)
    return "".join(chars_out)


def cmd_forms_fill(args: argparse.Namespace) -> int:
    import pymupdf as fitz

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input not found: {src}", file=sys.stderr)
        return 2
    data_path = Path(args.data).resolve()
    if not data_path.is_file():
        print(f"ERROR: --data JSON not found: {data_path}", file=sys.stderr)
        return 2

    data = json.loads(data_path.read_text(encoding="utf-8"))
    if not isinstance(data, dict) or not data:
        print("ERROR: --data JSON must be a non-empty object mapping field_name -> value.", file=sys.stderr)
        return 2

    font_file, font_label = find_cjk_font()

    # Step 1: Pre-fill audit (field names, types, choices, maxlen, box fit, readonly, CJK font availability)
    pre_doc = fitz.open(src)
    available_fields: dict[str, list[dict[str, Any]]] = {}
    try:
        for idx in range(pre_doc.page_count):
            pg_pre = pre_doc.load_page(idx)
            for w in pg_pre.widgets() or []:
                if not w.field_name:
                    continue
                on_st = None
                try:
                    if w.field_type in (fitz.PDF_WIDGET_TYPE_CHECKBOX, fitz.PDF_WIDGET_TYPE_RADIOBUTTON):
                        on_st = w.on_state()
                except Exception:
                    pass
                available_fields.setdefault(w.field_name, []).append({
                    "page": idx + 1,
                    "type": w.field_type,
                    "type_str": w.field_type_string,
                    "choices": getattr(w, "choice_values", None),
                    "on_state": on_st,
                    "maxlen": int(getattr(w, "text_maxlen", 0) or 0),
                    "fontsize": float(getattr(w, "text_fontsize", 0.0) or 0.0),
                    "rect": fitz.Rect(w.rect),
                    "is_multiline": bool(w.field_flags & getattr(fitz, "PDF_TX_FIELD_IS_MULTILINE", 1 << 12)),
                    "readonly": bool(w.field_flags & getattr(fitz, "PDF_FIELD_IS_READ_ONLY", 1)),
                    "is_edit_combo": bool(w.field_flags & getattr(fitz, "PDF_CH_FIELD_IS_EDIT", 1 << 18)),
                })
    finally:
        pre_doc.close()

    unmatched_keys = [k for k in data.keys() if k not in available_fields]
    matched_keys = [k for k in data.keys() if k in available_fields]
    validation_errors: list[str] = []

    for k in matched_keys:
        val = data[k]
        metas = available_fields[k]
        # Collect radio group options if this field is a RadioButton group
        radio_options = {
            str(m["on_state"])
            for m in metas
            if m["type"] == fitz.PDF_WIDGET_TYPE_RADIOBUTTON and m["on_state"]
        }
        for meta in metas:
            if meta["readonly"]:
                validation_errors.append(f"Page {meta['page']} field '{k}' is read-only.")
            ftype = meta["type"]
            if ftype == fitz.PDF_WIDGET_TYPE_CHECKBOX:
                ok_cb, _ = _parse_strict_checkbox_value(val, meta["on_state"])
                if not ok_cb:
                    validation_errors.append(
                        f"Page {meta['page']} checkbox '{k}': ambiguous/invalid value {val!r}; "
                        "expected boolean true/false, 1/0, or 'true'/'false'/'yes'/'no'/'on'/'off'."
                    )
            elif ftype == fitz.PDF_WIDGET_TYPE_RADIOBUTTON:
                allowed_radio = radio_options | {"Off", "off", "false", "False"}
                if not isinstance(val, (str, bool)) or (isinstance(val, str) and val not in allowed_radio and val.strip() not in radio_options):
                    validation_errors.append(
                        f"Page {meta['page']} radio field '{k}': value {val!r} not in allowed states {sorted(radio_options)}."
                    )
            elif ftype in (fitz.PDF_WIDGET_TYPE_COMBOBOX, fitz.PDF_WIDGET_TYPE_LISTBOX):
                choices = meta["choices"] or []
                allowed: set[str] = set()
                for ch in choices:
                    if isinstance(ch, (list, tuple)):
                        allowed.update(str(x) for x in ch)
                    else:
                        allowed.add(str(ch))
                if allowed and not meta["is_edit_combo"] and str(val) not in allowed:
                    validation_errors.append(
                        f"Page {meta['page']} choice field '{k}': value {val!r} not in allowed options {sorted(allowed)}."
                    )
            elif ftype == fitz.PDF_WIDGET_TYPE_TEXT:
                if isinstance(val, (bool, list, dict)):
                    validation_errors.append(
                        f"Page {meta['page']} text field '{k}': expects string/number, got {type(val).__name__}."
                    )
                    continue
                s_check = "" if val is None else str(val)
                if meta["maxlen"] > 0 and len(s_check) > meta["maxlen"]:
                    validation_errors.append(
                        f"Page {meta['page']} text field '{k}': value length ({len(s_check)}) exceeds field MaxLen ({meta['maxlen']})."
                    )
                if _contains_non_ascii(s_check) and not font_file:
                    validation_errors.append(
                        f"Page {meta['page']} field '{k}': value contains CJK/non-ASCII text but no CJK font was found on this OS."
                    )
                else:
                    fits, _fs, _need_ap, fit_err = _measure_and_plan_text_widget(
                        s_check, meta["rect"], meta["fontsize"], meta["is_multiline"], font_file
                    )
                    if not fits:
                        validation_errors.append(f"Page {meta['page']} text field '{k}': {fit_err}.")

            if ftype != fitz.PDF_WIDGET_TYPE_TEXT and isinstance(val, str) and _contains_non_ascii(val) and not font_file:
                validation_errors.append(
                    f"Page {meta['page']} field '{k}': value contains CJK/non-ASCII text but no CJK font was found on this OS."
                )

    if len(matched_keys) == 0:
        print(json.dumps({
            "status": "error",
            "action": "forms-fill",
            "reason": "0 fields matched in target PDF; refusing to write or flatten.",
            "unmatched_keys": unmatched_keys,
            "available_fields": sorted(available_fields.keys()),
        }, ensure_ascii=False), file=sys.stderr)
        return 2

    if validation_errors or (unmatched_keys and not args.allow_partial):
        print(json.dumps({
            "status": "error",
            "action": "forms-fill",
            "reason": "Pre-fill form validation failed.",
            "matched_keys": matched_keys,
            "unmatched_keys": unmatched_keys,
            "validation_errors": validation_errors,
            "available_fields": sorted(available_fields.keys()),
        }, ensure_ascii=False), file=sys.stderr)
        return 2

    if args.flatten and unmatched_keys and not args.force_flatten:
        print(json.dumps({
            "status": "error",
            "action": "forms-fill",
            "reason": "Refusing --flatten when unmatched_keys exist (pass --force-flatten with --allow-partial to override).",
            "unmatched_keys": unmatched_keys,
        }, ensure_ascii=False), file=sys.stderr)
        return 2

    # Step 2: Write editable filled PDF first, rebuild CJK appearances, then re-open & verify glyphs/values!
    with staged_output_file(
        [src, data_path],
        args.output,
        suffix="filled",
        ext=".pdf",
        overwrite=args.overwrite,
        validate_kind="pdf",
    ) as ctx:
        editable_tmp = ctx["tmp_path"].parent / f"{ctx['tmp_path'].name}.editable.pdf"
        try:
            doc = fitz.open(src)
            filled = 0
            ap_queue: list[dict[str, Any]] = []
            used_cjk_ap = False
            expected_checks: list[dict[str, Any]] = []
            try:
                for idx in range(doc.page_count):
                    pg = doc.load_page(idx)
                    for w in list(pg.widgets() or []):
                        fname = w.field_name
                        if fname not in data:
                            continue
                        raw_val = data[fname]
                        if w.field_type == fitz.PDF_WIDGET_TYPE_CHECKBOX:
                            ok_cb, truthy = _parse_strict_checkbox_value(raw_val, w.on_state())
                            if not ok_cb:
                                raise ValueError(f"Invalid checkbox value for '{fname}': {raw_val!r}")
                            w.field_value = True if truthy else False
                            w.update()
                            expected_checks.append({
                                "page": idx + 1,
                                "name": fname,
                                "kind": "checkbox",
                                "expect_checked": truthy,
                                "rect": fitz.Rect(w.rect),
                            })
                        elif w.field_type == fitz.PDF_WIDGET_TYPE_RADIOBUTTON:
                            if raw_val is False or str(raw_val).strip().lower() in ("off", "false"):
                                w.field_value = False
                            else:
                                w.field_value = str(raw_val).strip()
                            w.update()
                        else:
                            s_val = "" if raw_val is None else str(raw_val)
                            orig_fs = float(w.text_fontsize or 0.0)
                            w_rect = fitz.Rect(w.rect)
                            is_ml = bool(w.field_flags & getattr(fitz, "PDF_TX_FIELD_IS_MULTILINE", 1 << 12))
                            fits, chosen_fs, need_ap, fit_err = _measure_and_plan_text_widget(
                                s_val, w_rect, orig_fs, is_ml, font_file
                            )
                            if not fits:
                                raise ValueError(f"Page {idx + 1} field '{fname}': {fit_err}")
                            w.field_value = s_val
                            w.update()
                            if need_ap:
                                if _contains_non_ascii(s_val):
                                    used_cjk_ap = True
                                ap_queue.append({
                                    "page": idx + 1,
                                    "name": fname,
                                    "xref": w.xref,
                                    "rect": w_rect,
                                    "text": s_val,
                                    "fontsize": orig_fs,
                                    "chosen_fontsize": chosen_fs,
                                    "color": w.text_color,
                                    "is_multiline": is_ml,
                                })
                            expected_checks.append({
                                "page": idx + 1,
                                "name": fname,
                                "kind": "text",
                                "expect_text": s_val,
                                "rect": w_rect,
                            })
                        filled += 1

                warnings = _rebuild_cjk_widget_appearances(doc, ap_queue, font_file) if ap_queue else []
                doc.save(editable_tmp, garbage=4, deflate=True)
            finally:
                doc.close()

            # Step 3: Post-fill verification on re-opened editable PDF + exact sequence in-box glyph check!
            post_issues: list[str] = []
            chk_doc = fitz.open(editable_tmp)
            try:
                if count_catalog_acroform_fields_fitz(chk_doc) == 0:
                    post_issues.append("Catalog /AcroForm dictionary disappeared in editable staging PDF.")

                for exp in expected_checks:
                    pg = chk_doc.load_page(exp["page"] - 1)
                    w_match = next((w for w in (pg.widgets() or []) if w.field_name == exp["name"]), None)
                    if w_match is None:
                        post_issues.append(f"Page {exp['page']} widget '{exp['name']}' missing on reopen.")
                        continue
                    if exp["kind"] == "checkbox":
                        is_now_on = str(w_match.field_value).strip().lower() not in ("", "off", "false", "no", "0")
                        if is_now_on != exp["expect_checked"]:
                            post_issues.append(
                                f"Page {exp['page']} checkbox '{exp['name']}' state mismatch: expected {exp['expect_checked']}, got {w_match.field_value!r}."
                            )
                    else:
                        if str(w_match.field_value) != exp["expect_text"]:
                            post_issues.append(
                                f"Page {exp['page']} field '{exp['name']}' stored value mismatch: expected {exp['expect_text']!r}, got {w_match.field_value!r}."
                            )
                        non_ws = re.sub(r"\s+", "", exp["expect_text"])
                        if non_ws:
                            pix = pg.get_pixmap(clip=exp["rect"], dpi=200, alpha=False)
                            dark_px = sum(1 for b in pix.samples if b < 210)
                            if dark_px == 0:
                                post_issues.append(
                                    f"Page {exp['page']} field '{exp['name']}' rendered completely blank (0 ink pixels)."
                                )
            finally:
                chk_doc.close()

            # Bake an in-memory copy and verify the EXACT full character sequence (not unique char set!)
            # fits strictly inside each widget's bounding box (catching 20 digits truncated to 6 digits!).
            bake_probe = fitz.open(editable_tmp)
            try:
                bake_probe.bake(annots=False, widgets=True)
                baked_mem = fitz.open("pdf", bake_probe.tobytes())
                try:
                    for exp in expected_checks:
                        if exp["kind"] != "text" or not exp["expect_text"].strip():
                            continue
                        pg_b = baked_mem.load_page(exp["page"] - 1)
                        visible_str = _extract_visible_chars_inside_rect(pg_b, exp["rect"])
                        exp_norm = re.sub(r"\s+", "", exp["expect_text"])
                        vis_norm = re.sub(r"\s+", "", visible_str)
                        if vis_norm != exp_norm:
                            post_issues.append(
                                f"Page {exp['page']} field '{exp['name']}' truncated or missing glyphs when flattened: "
                                f"expected {len(exp_norm)} chars ({exp['expect_text']!r}), "
                                f"only {len(vis_norm)} visible inside box ({visible_str!r})."
                            )
                finally:
                    baked_mem.close()
            finally:
                bake_probe.close()

            if post_issues:
                raise RuntimeError(
                    json.dumps({
                        "status": "error",
                        "action": "forms-fill",
                        "reason": "Post-fill verification detected truncated/missing glyphs or value mismatch; aborted before commit.",
                        "issues": post_issues,
                    }, ensure_ascii=False)
                )

            # Step 4: Only flatten AFTER editable + baked-sequence verification succeeded
            if args.flatten:
                flat_doc = fitz.open(editable_tmp)
                try:
                    flat_doc.bake(annots=False, widgets=True)
                    flat_doc.save(ctx["tmp_path"], garbage=4, deflate=True)
                finally:
                    flat_doc.close()
            else:
                os.replace(editable_tmp, ctx["tmp_path"])
        finally:
            if editable_tmp.exists():
                try:
                    editable_tmp.unlink()
                except OSError:
                    pass

    print(json.dumps({
        "status": "ok",
        "action": "forms-fill",
        "output": str(ctx["final_path"]),
        "fields_filled": filled,
        "matched_keys": matched_keys,
        "unmatched_keys": unmatched_keys,
        "flattened": bool(args.flatten),
        "cjk_font_used": font_label if used_cjk_ap else None,
        "post_verified": True,
        "warnings": warnings,
    }, ensure_ascii=False))
    return 0


def cmd_typst_build(args: argparse.Namespace) -> int:
    import typst

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Typst file not found: {src}", file=sys.stderr)
        return 2

    font_paths: list[str] = []
    if args.font_dir:
        font_paths.append(str(Path(args.font_dir).resolve()))
    for sys_font_dir in (r"C:\Windows\Fonts", "/System/Library/Fonts", "/usr/share/fonts"):
        if Path(sys_font_dir).is_dir():
            font_paths.append(sys_font_dir)

    with staged_output_file(
        [src],
        args.output,
        suffix="compiled",
        ext=".pdf",
        overwrite=args.overwrite,
        validate_kind="pdf",
    ) as ctx:
        typst.compile(str(src), output=str(ctx["tmp_path"]), font_paths=font_paths or None)

    size_kb = round(ctx["final_path"].stat().st_size / 1024.0, 1)
    print(json.dumps({
        "status": "ok",
        "action": "typst-build",
        "input": str(src),
        "output": str(ctx["final_path"]),
        "size_kb": size_kb,
    }, ensure_ascii=False))
    return 0


def cmd_pdf_to_docx(args: argparse.Namespace) -> int:
    import warnings as _py_warnings
    _py_warnings.filterwarnings("ignore", category=FutureWarning)
    from pdf2docx import Converter

    src = Path(args.input).resolve()
    if not src.is_file():
        print(f"ERROR: Input PDF not found: {src}", file=sys.stderr)
        return 2

    merged_splits: list[dict[str, Any]] = []
    with staged_output_file(
        [src],
        args.output,
        suffix="converted",
        ext=".docx",
        overwrite=args.overwrite,
        validate_kind="docx",
    ) as ctx:
        cv = Converter(str(src))
        try:
            start = max(0, args.start_page - 1) if args.start_page else 0
            end = args.end_page if args.end_page else None
            cv.convert(str(ctx["tmp_path"]), start=start, end=end)
        finally:
            cv.close()

        # 自动修复 pdf2docx 常见的“标题与正文合并在同一段落”异常（若环境已安装 python-docx 且未指定 --raw）
        if not getattr(args, "raw", False):
            try:
                import docx
                from format_docx import split_merged_heading_body_paragraphs

                doc_obj = docx.Document(str(ctx["tmp_path"]))
                merged_splits = split_merged_heading_body_paragraphs(doc_obj)
                if merged_splits:
                    doc_obj.save(str(ctx["tmp_path"]))
            except ImportError:
                pass

    print(json.dumps({
        "status": "ok",
        "unified_status": "PASS",
        "action": "pdf-to-docx",
        "input": str(src),
        "output": str(ctx["final_path"]),
        "merged_headings_split": merged_splits,
        "size_kb": round(ctx["final_path"].stat().st_size / 1024.0, 1),
    }, ensure_ascii=False))
    return 0


def cmd_verify(args: argparse.Namespace) -> int:
    import pdf_qa

    return pdf_qa.cmd_verify(args)


def cmd_check_layout(args: argparse.Namespace) -> int:
    import pdf_qa

    return pdf_qa.cmd_check_layout(args)


def cmd_check_stem(args: argparse.Namespace) -> int:
    import pdf_qa

    return pdf_qa.cmd_check_stem(args)


def cmd_auto_fix(args: argparse.Namespace) -> int:
    import pdf_qa

    return pdf_qa.cmd_auto_fix(args)


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="academic-document-master: all-in-one deterministic PDF operations & QA CLI")
    sub = p.add_subparsers(dest="cmd", required=True)

    sp = sub.add_parser("inspect", help="Inspect PDF structure, per-page classification, forms, and routing")
    sp.add_argument("input")
    sp.add_argument("--preview-pages", type=int, default=3)
    sp.set_defaults(func=cmd_inspect)

    sp = sub.add_parser("merge", help="Merge multiple PDFs while preserving bookmarks, links, and AcroForms")
    sp.add_argument("output")
    sp.add_argument("inputs", nargs="+")
    sp.add_argument("--add-bookmarks", action="store_true", help="Also add top-level file bookmarks alongside existing outlines")
    sp.add_argument("--share-duplicate-fields", action="store_true", help="Do not rename colliding AcroForm field names across inputs")
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_merge)

    sp = sub.add_parser("split", help="Extract page range or split into single-page PDFs safely")
    sp.add_argument("input")
    sp.add_argument("out_dir")
    sp.add_argument("--pages", default=None, help="1-based page range, e.g. '1-3,5'")
    sp.add_argument("--output", default=None)
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_split)

    sp = sub.add_parser("reorder", help="Reorder or keep selected pages while remapping bookmarks/links/forms")
    sp.add_argument("input")
    sp.add_argument("--output", default=None)
    sp.add_argument("--pages", required=True, help="1-based order, e.g. '3,1,2,5-end'")
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_reorder)

    sp = sub.add_parser("rotate", help="Rotate pages by 90/180/270 degrees clockwise while cloning full PDF structure")
    sp.add_argument("input")
    sp.add_argument("--output", default=None)
    sp.add_argument("--angle", type=int, required=True, choices=[90, 180, 270, -90])
    sp.add_argument("--pages", default="all")
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_rotate)

    sp = sub.add_parser("crop", help="Auto-trim whitespace margins or crop by mm in visual reading orientation")
    sp.add_argument("input")
    sp.add_argument("--output", default=None)
    sp.add_argument("--margin-mm", type=float, default=6.0)
    sp.add_argument("--box", default=None, help="Explicit trim in mm: left,top,right,bottom")
    sp.add_argument("--coord-space", choices=["visual", "raw"], default="visual")
    sp.add_argument("--pages", default="all")
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_crop)

    sp = sub.add_parser("compress", help="Compress PDF streams and optionally downsample images with status reporting")
    sp.add_argument("input")
    sp.add_argument("--output", default=None)
    sp.add_argument("--image-dpi", type=int, default=0, help="Target DPI for embedded images (0=lossless stream compression only)")
    sp.add_argument("--quality", type=int, default=75)
    sp.add_argument("--require-downsample", action="store_true", help="Fail non-zero if backend cannot downsample eligible images")
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_compress)

    sp = sub.add_parser("encrypt", help="Encrypt PDF with AES-256")
    sp.add_argument("input")
    sp.add_argument("--output", default=None)
    sp.add_argument("--user-pw", required=True)
    sp.add_argument("--owner-pw", default=None)
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_encrypt)

    sp = sub.add_parser("decrypt", help="Decrypt a password-protected PDF")
    sp.add_argument("input")
    sp.add_argument("--output", default=None)
    sp.add_argument("--password", required=True)
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_decrypt)

    sp = sub.add_parser("stamp", help="Add rotation-safe Chinese watermark, header, footer, or page numbers")
    sp.add_argument("input")
    sp.add_argument("--output", default=None)
    sp.add_argument("--pages", default="all")
    sp.add_argument("--watermark", default=None)
    sp.add_argument("--watermark-size", type=float, default=42.0)
    sp.add_argument("--watermark-angle", type=float, default=45.0)
    sp.add_argument("--watermark-opacity", type=float, default=0.18)
    sp.add_argument("--header", default=None, help="Supports {n} and {total}")
    sp.add_argument("--footer", default=None, help="Supports {n} and {total}")
    sp.add_argument("--page-numbers", action="store_true")
    sp.add_argument("--page-num-format", default="第 {n} 页 / 共 {total} 页")
    sp.add_argument("--hf-size", type=float, default=9.5)
    sp.add_argument("--min-hf-size", type=float, default=6.5)
    sp.add_argument("--allow-overflow", action="store_true")
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_stamp)

    sp = sub.add_parser("extract-text", help="Extract text with page markers (input-protected)")
    sp.add_argument("input")
    sp.add_argument("--pages", default="all")
    sp.add_argument("--out", default=None)
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_extract_text)

    sp = sub.add_parser("extract-tables", help="Extract structured tables via pdfplumber (input-protected)")
    sp.add_argument("input")
    sp.add_argument("--pages", default="all")
    sp.add_argument("--out", default=None)
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_extract_tables)

    sp = sub.add_parser("render", help="Render PDF pages to PNG images (defaults to first min(5, total) pages)")
    sp.add_argument("input")
    sp.add_argument("out_dir")
    sp.add_argument("--pages", default=None, help="1-based range or 'all' (default: first min(5, total) pages)")
    sp.add_argument("--dpi", type=int, default=150)
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_render)

    sp = sub.add_parser("forms-list", help="List interactive AcroForm fields and properties")
    sp.add_argument("input")
    sp.set_defaults(func=cmd_forms_list)

    sp = sub.add_parser("forms-fill", help="Validate, fill, and verify AcroForm fields (with CJK glyph support)")
    sp.add_argument("input")
    sp.add_argument("--output", default=None)
    sp.add_argument("--data", required=True, help="Path to JSON file {field_name: value}")
    sp.add_argument("--flatten", action="store_true", help="Permanently bake fields ONLY after verification passes")
    sp.add_argument("--allow-partial", action="store_true", help="Allow unmatched JSON keys without failing")
    sp.add_argument("--force-flatten", action="store_true", help="Allow --flatten even when --allow-partial has unmatched keys")
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_forms_fill)

    sp = sub.add_parser("typst-build", help="Compile a .typ file into a publication-grade PDF")
    sp.add_argument("input")
    sp.add_argument("--output", default=None)
    sp.add_argument("--font-dir", default=None)
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_typst_build)

    sp = sub.add_parser("pdf-to-docx", help="Convert born-digital PDF to editable .docx headlessly via pdf2docx (auto-splits merged headings)")
    sp.add_argument("input")
    sp.add_argument("--output", default=None)
    sp.add_argument("--start-page", type=int, default=None, help="1-based start page")
    sp.add_argument("--end-page", type=int, default=None, help="1-based inclusive end page")
    sp.add_argument("--raw", action="store_true", help="Skip automatic heading/body split post-processing")
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_pdf_to_docx)

    sp = sub.add_parser("verify", help="Operation-aware forensic content & structure verification")
    sp.add_argument("original")
    sp.add_argument("modified")
    sp.add_argument(
        "--mode",
        choices=["auto", "lossless", "rotate", "reorder", "split", "merge", "stamp", "crop", "compress", "forms", "reformat"],
        default="auto",
    )
    sp.add_argument("--pages", default=None, help="1-based source page spec used for split/reorder mapping")
    sp.add_argument("--angle", type=int, default=0, help="Expected clockwise rotation angle for visual scan comparison")
    sp.add_argument("--extra-originals", nargs="*", default=None, help="Additional input PDFs for merge verification")
    sp.add_argument("--expect-same-pages", action="store_true")
    sp.add_argument("--allow-flattened", action="store_true", help="Permit baked/flattened form fields in forms mode")
    sp.add_argument("--allow-review", action="store_true", help="Exit 0 when status is NEEDS_REVIEW")
    sp.set_defaults(func=cmd_verify)

    sp = sub.add_parser("check-layout", help="Detect text overlaps, margin bleed/clipping, orphan headings, and broken tables")
    sp.add_argument("input")
    sp.add_argument("--safe-margin-mm", type=float, default=10.0)
    sp.add_argument("--bleed-mm", type=float, default=3.0)
    sp.set_defaults(func=cmd_check_layout)

    sp = sub.add_parser("check-stem", help="Audit math/physics symbol definitions, units, subscripts, and applicability notes")
    sp.add_argument("input", help="Path to .typ, .md, .tex, or .pdf")
    sp.add_argument("--strict", action="store_true", help="Treat warnings as non-zero exit code")
    sp.set_defaults(func=cmd_check_stem)

    sp = sub.add_parser("auto-fix", help="Closed-loop repair, Typst/PDF rebuild, layout/STEM check, and visual render")
    sp.add_argument("input", help="Path to .typ or .pdf")
    sp.add_argument("--output", default=None, help="Fixed .typ (for .typ input) or fixed .pdf (for .pdf input)")
    sp.add_argument("--pdf-output", default=None, help="Compiled .pdf path when input is .typ")
    sp.add_argument("--render-dir", default=None, help="Optional directory to render preview PNGs")
    sp.add_argument("--max-passes", type=int, default=2)
    sp.add_argument("--overwrite", action="store_true")
    sp.set_defaults(func=cmd_auto_fix)

    return p


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    try:
        return args.func(args)
    except OutputGuardError as exc:
        print(json.dumps({"status": "FAIL", "error_type": "OutputGuardError", "reason": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 2
    except (ValueError, FileNotFoundError) as exc:
        print(json.dumps({"status": "FAIL", "error_type": type(exc).__name__, "reason": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 2
    except Exception as exc:
        print(json.dumps({"status": "FAIL", "error_type": type(exc).__name__, "reason": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
