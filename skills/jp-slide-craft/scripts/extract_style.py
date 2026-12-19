#!/usr/bin/env python3
"""Extract visual style signals (colors, fonts, sizes, layouts) from an existing .pptx or .potx deck.

OS-agnostic (pure Python + lxml). Use alongside render_preview.py so the AI can
combine exact XML palette/font measurements with visual inspection of reference slides.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET

A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P_NS = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


def parse_hex_rgb(val: str) -> tuple[int, int, int] | None:
    s = val.strip().lstrip("#").upper()
    if len(s) != 6 or not re.fullmatch(r"[0-9A-F]{6}", s):
        return None
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def is_chromatic_brand_color(hex_val: str) -> bool:
    """Return True if color has enough saturation and isn't pale highlight yellow or near-white/black."""
    rgb = parse_hex_rgb(hex_val)
    if not rgb:
        return False
    r, g, b = rgb
    mx, mn = max(r, g, b), min(r, g, b)
    chroma = mx - mn
    # Reject grayscale / near-neutral
    if chroma < 28:
        return False
    # Reject very pale pastel tints (luminance too high for primary accent)
    if mn > 205:
        return False
    # Reject fluorescent/pale yellow highlights as primary brand accent
    if r > 225 and g > 210 and b < 220 and (r - b) > 20 and g > 190:
        return False
    return True


def read_theme_info(zf: ZipFile) -> dict:
    theme_names = sorted(n for n in zf.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n))
    colors: dict[str, str] = {}
    fonts: dict[str, str] = {}
    if not theme_names:
        return {"colors": colors, "fonts": fonts}

    tree = ET.fromstring(zf.read(theme_names[0]))
    clr_scheme = tree.find(f".//{A_NS}clrScheme")
    if clr_scheme is not None:
        for child in clr_scheme:
            slot = ET.QName(child).localname
            srgb = child.find(f"{A_NS}srgbClr")
            sysc = child.find(f"{A_NS}sysClr")
            if srgb is not None and srgb.get("val"):
                colors[slot] = "#" + srgb.get("val", "").upper()
            elif sysc is not None and sysc.get("lastClr"):
                colors[slot] = "#" + sysc.get("lastClr", "").upper()

    font_scheme = tree.find(f".//{A_NS}fontScheme")
    if font_scheme is not None:
        for group in ("majorFont", "minorFont"):
            node = font_scheme.find(f"{A_NS}{group}")
            if node is None:
                continue
            ea = node.find(f"{A_NS}ea")
            latin = node.find(f"{A_NS}latin")
            jpan = node.find(f"{A_NS}font[@script='Jpan']")
            if jpan is not None and jpan.get("typeface"):
                fonts[f"{group}_jpan"] = jpan.get("typeface", "")
            if ea is not None and ea.get("typeface"):
                fonts[f"{group}_ea"] = ea.get("typeface", "")
            if latin is not None and latin.get("typeface"):
                fonts[f"{group}_latin"] = latin.get("typeface", "")

    return {"colors": colors, "fonts": fonts}


def resolve_theme_font(tf_name: str, theme_fonts: dict[str, str]) -> str:
    if not tf_name:
        return ""
    if tf_name == "+mj-ea":
        return theme_fonts.get("majorFont_jpan") or theme_fonts.get("majorFont_ea") or ""
    if tf_name == "+mn-ea":
        return theme_fonts.get("minorFont_jpan") or theme_fonts.get("minorFont_ea") or ""
    if tf_name == "+mj-lt":
        return theme_fonts.get("majorFont_latin") or ""
    if tf_name == "+mn-lt":
        return theme_fonts.get("minorFont_latin") or ""
    return tf_name


def extract_style(deck_path: Path) -> dict:
    if not deck_path.is_file():
        raise FileNotFoundError(f"Deck not found: {deck_path}")

    with ZipFile(deck_path, "r") as zf:
        names = zf.namelist()
        theme = read_theme_info(zf)

        # Slide dimensions
        width_pt, height_pt = 960.0, 540.0
        if "ppt/presentation.xml" in names:
            ptree = ET.fromstring(zf.read("ppt/presentation.xml"))
            sld_sz = ptree.find(f".//{P_NS}sldSz")
            if sld_sz is not None:
                width_pt = round(int(sld_sz.get("cx", 12192000)) / 12700, 1)
                height_pt = round(int(sld_sz.get("cy", 6858000)) / 12700, 1)

        ratio = width_pt / height_pt if height_pt else 16 / 9
        aspect = "16:9" if abs(ratio - 16 / 9) < 0.08 else ("4:3" if abs(ratio - 4 / 3) < 0.08 else f"{ratio:.2f}:1")

        # Layouts
        layout_files = sorted(n for n in names if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n))
        layout_names: list[str] = []
        for lf in layout_files:
            ltree = ET.fromstring(zf.read(lf))
            csld = ltree.find(f"{P_NS}cSld")
            if csld is not None and csld.get("name"):
                layout_names.append(csld.get("name", ""))

        # Slide XML inspection
        slide_files = sorted(
            (n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)),
            key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)),
        )

        bg_colors: Counter[str] = Counter()
        fill_colors: Counter[str] = Counter()
        text_colors: Counter[str] = Counter()
        ea_fonts: Counter[str] = Counter()
        latin_fonts: Counter[str] = Counter()
        size_counts: Counter[float] = Counter()
        has_small_text = False

        # Check master & slide backgrounds
        for mf in sorted(n for n in names if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n)):
            mtree = ET.fromstring(zf.read(mf))
            bg = mtree.find(f"{P_NS}cSld/{P_NS}bg/{P_NS}bgPr/{A_NS}solidFill/{A_NS}srgbClr")
            if bg is not None and bg.get("val"):
                bg_colors["#" + bg.get("val", "").upper()] += 1

        # Scan slides (plus layouts if template has 0 slides)
        scan_targets = slide_files if slide_files else layout_files
        for sf in scan_targets:
            stree = ET.fromstring(zf.read(sf))
            bg = stree.find(f"{P_NS}cSld/{P_NS}bg/{P_NS}bgPr/{A_NS}solidFill/{A_NS}srgbClr")
            if bg is not None and bg.get("val"):
                bg_colors["#" + bg.get("val", "").upper()] += 1

            # Shape & table cell solid fills
            for fill in stree.findall(f".//{P_NS}spPr/{A_NS}solidFill/{A_NS}srgbClr") + stree.findall(
                f".//{A_NS}tcPr/{A_NS}solidFill/{A_NS}srgbClr"
            ):
                val = fill.get("val")
                if val:
                    fill_colors["#" + val.upper()] += 1

            # Text runs (check parent shape Y position to avoid false <11pt advisories on footers/slide numbers)
            for sp in stree.findall(f".//{P_NS}sp"):
                off = sp.find(f"{P_NS}spPr/{A_NS}xfrm/{A_NS}off")
                top_pt = int(off.get("y", "0")) / 12700.0 if off is not None and off.get("y", "").lstrip("-").isdigit() else 0.0
                ph = sp.find(f".//{P_NS}ph")
                is_footer = (ph is not None and ph.get("idx") in ("11", "12")) or top_pt >= 494.0
                for rpr in sp.findall(f".//{A_NS}rPr"):
                    clr = rpr.find(f"{A_NS}solidFill/{A_NS}srgbClr")
                    if clr is not None and clr.get("val"):
                        text_colors["#" + clr.get("val", "").upper()] += 1
                    sz = rpr.get("sz")
                    if sz and sz.isdigit():
                        pt_v = round(int(sz) / 100.0, 1)
                        size_counts[pt_v] += 1
                        if not is_footer and pt_v < 11.0:
                            run_el = rpr.getparent()
                            run_txt = (run_el.findtext(f"{A_NS}t") or "").strip() if run_el is not None else ""
                            if len(run_txt) > 6:
                                has_small_text = True
                    ea = rpr.find(f"{A_NS}ea")
                    if ea is not None and ea.get("typeface"):
                        resolved = resolve_theme_font(ea.get("typeface", ""), theme["fonts"])
                        if resolved:
                            ea_fonts[resolved] += 1
                    lat = rpr.find(f"{A_NS}latin")
                    if lat is not None and lat.get("typeface"):
                        resolved = resolve_theme_font(lat.get("typeface", ""), theme["fonts"])
                        if resolved:
                            latin_fonts[resolved] += 1

    # Rank chromatic accent candidates (combining fills x2 + text x1)
    combined_accent: Counter[str] = Counter()
    for c, cnt in fill_colors.items():
        if is_chromatic_brand_color(c):
            combined_accent[c] += cnt * 2
    for c, cnt in text_colors.items():
        if is_chromatic_brand_color(c):
            combined_accent[c] += cnt

    suggested_accent = "#1F4E3D"
    if combined_accent:
        suggested_accent = combined_accent.most_common(1)[0][0]
    else:
        for slot in ("accent1", "accent2", "accent3"):
            tc = theme["colors"].get(slot, "")
            if tc and is_chromatic_brand_color(tc):
                suggested_accent = tc
                break

    # Pick top Japanese / East Asian font
    suggested_font = "BIZ UDPGothic"
    if ea_fonts:
        suggested_font = ea_fonts.most_common(1)[0][0]
    elif theme["fonts"].get("minorFont_jpan"):
        suggested_font = theme["fonts"]["minorFont_jpan"]
    elif theme["fonts"].get("minorFont_ea"):
        suggested_font = theme["fonts"]["minorFont_ea"]
    elif latin_fonts:
        suggested_font = latin_fonts.most_common(1)[0][0]

    dominant_bg = bg_colors.most_common(1)[0][0] if bg_colors else "#FFFFFF"
    advisories: list[str] = []
    if dominant_bg != "#FFFFFF":
        advisories.append(
            f"Reference deck dominant background is {dominant_bg} (not pure white #FFFFFF); confirm whether to preserve or normalize to #FFFFFF."
        )
    if has_small_text:
        advisories.append(
            "Reference deck contains <11pt runs; apply jp-slide-craft readability floor (>=11.0pt for body/components) instead of copying cramped text."
        )

    return {
        "source_file": str(deck_path.resolve()),
        "slide_count": len(slide_files),
        "dimensions_pt": {"width": width_pt, "height": height_pt, "aspect": aspect},
        "dominant_background": dominant_bg,
        "suggested_accent": suggested_accent,
        "suggested_font": suggested_font,
        "top_accent_candidates": [{"hex": c, "score": s} for c, s in combined_accent.most_common(6)],
        "top_fill_colors": [{"hex": c, "count": n} for c, n in fill_colors.most_common(8)],
        "top_text_colors": [{"hex": c, "count": n} for c, n in text_colors.most_common(6)],
        "top_ea_fonts": [{"font": f, "count": n} for f, n in ea_fonts.most_common(5)],
        "top_latin_fonts": [{"font": f, "count": n} for f, n in latin_fonts.most_common(5)],
        "top_font_sizes_pt": [{"pt": pt_v, "count": n} for pt_v, n in size_counts.most_common(8)],
        "theme": theme,
        "layout_names": layout_names,
        "advisories": advisories,
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Extract palette, font, size, and layout profile from a reference .pptx or .potx file."
    )
    parser.add_argument("deck", type=Path, help="Path to reference .pptx or .potx file")
    parser.add_argument("--json", dest="json_out", type=Path, default=None, help="Optional path to save JSON report")
    args = parser.parse_args()

    result = extract_style(args.deck)
    if args.json_out:
        args.json_out.parent.mkdir(parents=True, exist_ok=True)
        args.json_out.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"=== Style Profile Extracted: {args.deck.name} ===")
    dim = result["dimensions_pt"]
    print(f"Slides: {result['slide_count']}  |  Canvas: {dim['width']}x{dim['height']}pt ({dim['aspect']})")
    print(f"Dominant Background: {result['dominant_background']}")
    print(f"Suggested Accent:    {result['suggested_accent']}")
    print(f"Suggested Font:      {result['suggested_font']}")
    if result["top_accent_candidates"]:
        cands = ", ".join(f"{x['hex']}({x['score']})" for x in result["top_accent_candidates"][:5])
        print(f"Accent Candidates:   {cands}")
    if result["top_ea_fonts"]:
        fnts = ", ".join(f"{x['font']}({x['count']})" for x in result["top_ea_fonts"])
        print(f"Observed EA Fonts:   {fnts}")
    if result["advisories"]:
        print("Advisories:")
        for adv in result["advisories"]:
            print(f"  - {adv}")
    if args.json_out:
        print(f"Saved JSON: {args.json_out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
