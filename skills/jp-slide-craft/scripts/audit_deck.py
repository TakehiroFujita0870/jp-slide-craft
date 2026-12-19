#!/usr/bin/env python3
"""Cross-platform automated quality & readability auditor for Japanese business PPTX decks.

Checks:
  1. Zero speaker notes parts (ppt/notesSlides/, ppt/notesMasters/)
  2. Pure-white (#FFFFFF) backgrounds on masters, layouts, and slides
  3. Zero Japanese commas ('、') inside slide components (cards, callouts, diagrams, tables)
  4. Readable minimum font size (>= 11.0pt default) for non-footer body/component text (> 6 chars)
  5. Per-slide bordered box count (to help detect nested-border clutter)
  6. Optional excluded terms screening (--exclude)
  7. Optional PowerPoint rendered metrics validation (--text-json from render_preview.py)
"""
from __future__ import annotations

import argparse
import json
import sys
import unicodedata
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET
from pptx import Presentation

A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P_NS = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


def normalize_text(text: str) -> str:
    return "".join(unicodedata.normalize("NFKC", text).casefold().split())


def check_white_bg(xml_tree: ET._Element, label: str, required: bool = False) -> list[str]:
    errors: list[str] = []
    bg = xml_tree.find(f"{P_NS}cSld/{P_NS}bg")
    if bg is not None or required:
        clr = None if bg is None else bg.find(f"{P_NS}bgPr/{A_NS}solidFill/{A_NS}srgbClr")
        if clr is None or clr.get("val", "").upper() != "FFFFFF" or len(clr) > 0:
            errors.append(f"[BG] {label}: background must be pure white (#FFFFFF)")
    return errors


def shape_is_border_box(shape) -> bool:
    if shape.is_placeholder or shape.has_table:
        return False
    sp_pr = shape._element.find(f"{P_NS}spPr")
    if sp_pr is None:
        return False
    geom = sp_pr.find(f"{A_NS}prstGeom")
    prst = geom.get("prst", "") if geom is not None else ""
    if prst in ("", "line", "straightConnector1", "wedgeRoundRectCallout"):
        return False
    ln = sp_pr.find(f"{A_NS}ln")
    if ln is None or ln.find(f"{A_NS}noFill") is not None:
        return False
    return ln.find(f"{A_NS}solidFill") is not None


def is_lead_or_footer_prose(slide_idx: int, shape) -> bool:
    """Identify cover text, top lead prose, master placeholders (title/main/footer), and bottom footer notes."""
    if slide_idx == 1:
        return True
    if shape.is_placeholder:
        ph_idx = shape.placeholder_format.idx
        if ph_idx in (0, 1, 2, 6, 7, 11):
            return True
    top_pt = shape.top / 12700 if shape.top is not None else 0.0
    width_pt = shape.width / 12700 if shape.width is not None else 0.0
    # Top lead band (above main canvas, wide prose box)
    if top_pt < 105.0 and width_pt > 580.0:
        return True
    # Bottom main message or footer band
    if top_pt >= 442.0:
        return True
    return False


def audit_pptx(
    pptx_path: Path,
    exclude_terms: list[str],
    min_pt: float = 11.0,
    text_json: Path | None = None,
    strict_grid: bool = False,
    allow_custom_bg: bool = False,
) -> int:
    errors: list[str] = []
    warnings: list[str] = []

    if not pptx_path.is_file():
        print(f"ERROR: File not found: {pptx_path}", file=sys.stderr)
        return 1

    # --- Package-level XML checks ---
    with ZipFile(pptx_path, "r") as zf:
        names = zf.namelist()
        if any(n.startswith(("ppt/notesSlides/", "ppt/notesMasters/")) for n in names):
            errors.append("[NOTES] Speaker notes parts remain in PPTX (must be 0).")

        for name in names:
            if not allow_custom_bg:
                if name.startswith("ppt/slideMasters/slideMaster") and name.endswith(".xml"):
                    tree = ET.fromstring(zf.read(name))
                    errors.extend(check_white_bg(tree, name, required=True))
                elif name.startswith("ppt/slideLayouts/slideLayout") and name.endswith(".xml"):
                    tree = ET.fromstring(zf.read(name))
                    errors.extend(check_white_bg(tree, name, required=False))
                elif name.startswith("ppt/slides/slide") and name.endswith(".xml"):
                    tree = ET.fromstring(zf.read(name))
                    errors.extend(check_white_bg(tree, name, required=False))

            if exclude_terms and name.endswith((".xml", ".rels")):
                tree = ET.fromstring(zf.read(name))
                joined = normalize_text("".join(tree.itertext()))
                for term in exclude_terms:
                    nt = normalize_text(term)
                    if nt and nt in joined:
                        errors.append(f"[EXCLUDE] '{term}' found in text of {name}")
                for node in tree.iter():
                    for attr in ("name", "descr", "title", "Target", "tooltip"):
                        val = node.get(attr)
                        if not val:
                            continue
                        nv = normalize_text(val)
                        for term in exclude_terms:
                            nt = normalize_text(term)
                            if nt and nt in nv:
                                errors.append(f"[EXCLUDE] '{term}' found in @{attr} of {name}")

    # --- Slide-level python-pptx checks ---
    prs = Presentation(str(pptx_path))
    comma_hits: list[tuple[int, str, str]] = []
    small_font_hits: list[tuple[int, float, str]] = []
    off_grid_hits: list[tuple[int, float, str]] = []
    bordered_counts: list[tuple[int, int]] = []

    for s_idx, slide in enumerate(prs.slides, 1):
        bordered = 0
        for sh in slide.shapes:
            if shape_is_border_box(sh):
                bordered += 1

            # Table checks
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        txt = cell.text.strip()
                        if "、" in txt:
                            comma_hits.append((s_idx, sh.name, txt[:40]))
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                rt = (r.text or "").strip()
                                if r.font.size and rt:
                                    pt_val = round(r.font.size.pt, 2)
                                    if pt_val < min_pt and len(rt) > 6:
                                        small_font_hits.append((s_idx, pt_val, rt[:32]))
                                    if strict_grid and round(pt_val * 2) != pt_val * 2:
                                        off_grid_hits.append((s_idx, pt_val, rt[:24]))
                continue

            if not sh.has_text_frame:
                continue

            top_pt = sh.top / 12700 if sh.top is not None else 0.0
            prose_ok = is_lead_or_footer_prose(s_idx, sh)
            full_text = sh.text_frame.text.strip()

            if not prose_ok and "、" in full_text:
                comma_hits.append((s_idx, sh.name, full_text.replace("\n", " / ")[:40]))

            is_footer_or_num = (
                (sh.is_placeholder and sh.placeholder_format.idx == 11)
                or top_pt >= 494.0
            )
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    rt = (r.text or "").strip()
                    if not rt or not r.font.size:
                        continue
                    pt_val = round(r.font.size.pt, 2)
                    if not is_footer_or_num and pt_val < min_pt and len(rt) > 6:
                        small_font_hits.append((s_idx, pt_val, rt[:32]))
                    if strict_grid and round(pt_val * 2) != pt_val * 2:
                        off_grid_hits.append((s_idx, pt_val, rt[:24]))

        bordered_counts.append((s_idx, bordered))
        if bordered >= 8:
            warnings.append(
                f"[BORDER-DENSITY] Slide {s_idx} has {bordered} bordered boxes — check for nested borders."
            )

    for s_idx, name, snippet in comma_hits:
        errors.append(f"[COMMA] Slide {s_idx} ({name}): component contains '、' -> {snippet!r}")
    for s_idx, pt_val, snippet in small_font_hits:
        errors.append(
            f"[SMALL-FONT] Slide {s_idx}: {pt_val}pt (< {min_pt}pt) -> {snippet!r}"
        )
    for s_idx, pt_val, snippet in off_grid_hits:
        warnings.append(f"[FONT-GRID] Slide {s_idx}: {pt_val}pt is off 0.5pt grid -> {snippet!r}")

    # --- Optional rendered text.json metrics check ---
    if text_json is not None:
        if not text_json.is_file():
            warnings.append(f"[TEXT-JSON] Not found (skipping rendered metrics check): {text_json}")
        else:
            rows = json.loads(text_json.read_text(encoding="utf-8-sig"))
            for row in rows:
                page = row.get("page")
                name = row.get("name", "")
                text = (row.get("text") or "").strip()
                lines = row.get("lines", 1)
                pt_val = row.get("pt") or 0
                w, h = row.get("w", 0), row.get("h", 0)
                bw, bh = row.get("bw", 0), row.get("bh", 0)
                if name == "Title" and page != 1 and lines > 1:
                    errors.append(f"[TITLE-WRAP] Slide {page}: Title wraps onto {lines} lines.")
                if bw > w + 3 or bh > h + 3:
                    warnings.append(
                        f"[OVERFLOW] Slide {page} ({name}): bound ({bw:.1f}x{bh:.1f}) > box ({w:.1f}x{h:.1f}) -> {text[:24]!r}"
                    )
                if row.get("table_tail_wrap"):
                    errors.append(
                        f"[TABLE-TAIL-WRAP] Slide {page} ({name}): single-char wrap in cell -> {row['table_tail_wrap']}"
                    )
                if (
                    name != "出典・注釈"
                    and (row.get("top") or 0) < 494
                    and len(text) > 6
                    and 0 < pt_val < min_pt
                ):
                    errors.append(
                        f"[RENDERED-SMALL-FONT] Slide {page} ({name}): {pt_val}pt (< {min_pt}pt) -> {text[:28]!r}"
                    )

    # --- Summary report ---
    print(f"=== jp-slide-craft audit: {pptx_path.name} ({len(prs.slides)} slides) ===")
    print("Bordered boxes per slide: " + ", ".join(f"P{i:02d}={c}" for i, c in bordered_counts))
    print(f"Component comma ('、') hits: {len(comma_hits)}")
    print(f"Small body font (<{min_pt}pt, >6 chars) hits: {len(small_font_hits)}")

    if warnings:
        print(f"\nWarnings ({len(warnings)}):")
        for w_msg in warnings:
            print("  WARN:", w_msg)

    if errors:
        print(f"\nFAIL ({len(errors)} error(s)):")
        for e_msg in errors:
            print("  ERROR:", e_msg)
        return 1

    print("\nAUDIT PASS: All automated quality & readability checks passed.")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Audit a Japanese business PowerPoint (.pptx) against jp-slide-craft standards."
    )
    parser.add_argument("pptx", type=Path, help="Path to target .pptx file")
    parser.add_argument("--text-json", type=Path, default=None, help="Optional text.json exported by render_preview.py")
    parser.add_argument("--exclude", nargs="*", default=[], help="Terms that must not appear anywhere in the deck")
    parser.add_argument("--min-pt", type=float, default=11.0, help="Minimum readable body/component font size in pt (default: 11.0)")
    parser.add_argument("--strict-grid", action="store_true", help="Warn on font sizes not on the 0.5pt grid")
    parser.add_argument("--allow-custom-bg", action="store_true", help="Allow non-white slide backgrounds (e.g. corporate branded masters)")
    args = parser.parse_args()
    return audit_pptx(
        pptx_path=args.pptx,
        exclude_terms=args.exclude,
        min_pt=args.min_pt,
        text_json=args.text_json,
        strict_grid=args.strict_grid,
        allow_custom_bg=args.allow_custom_bg,
    )


if __name__ == "__main__":
    raise SystemExit(main())
