#!/usr/bin/env python3
"""Create a customized user .potx template and style-profile.md from onboarding choices or a reference deck.

OS-agnostic (pure Python + lxml). Always saves output to the user's working/project directory
(never modifies the shared default.potx inside the skill).
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as ET

from extract_style import extract_style, parse_hex_rgb

A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_POTX = SKILL_ROOT / "templates" / "default.potx"


def normalize_hex(val: str) -> str:
    s = val.strip().lstrip("#").upper()
    if len(s) != 6 or not re.fullmatch(r"[0-9A-F]{6}", s):
        raise ValueError(f"Invalid 6-digit hex color: {val!r}")
    return s


def blend_hex(hex_a: str, hex_b: str, ratio_a: float) -> str:
    ra, ga, ba = parse_hex_rgb(hex_a) or (0, 0, 0)
    rb, gb, bb = parse_hex_rgb(hex_b) or (255, 255, 255)
    r = round(ra * ratio_a + rb * (1.0 - ratio_a))
    g = round(ga * ratio_a + gb * (1.0 - ratio_a))
    b = round(ba * ratio_a + bb * (1.0 - ratio_a))
    return f"{max(0, min(255, r)):02X}{max(0, min(255, g)):02X}{max(0, min(255, b)):02X}"


def build_custom_potx(
    out_potx: Path,
    accent_hex: str,
    font_name: str,
    highlight_hex: str,
    title: str,
) -> dict[str, str]:
    accent = normalize_hex(accent_hex)
    highlight = normalize_hex(highlight_hex)
    accent_muted = blend_hex(accent, "FFFFFF", 0.55)
    accent_border = blend_hex(accent, "FFFFFF", 0.30)
    accent_tint = blend_hex(accent, "FFFFFF", 0.08)

    if out_potx.resolve() == DEFAULT_POTX.resolve():
        raise ValueError("Refusing to overwrite the skill's built-in templates/default.potx.")

    with ZipFile(DEFAULT_POTX, "r") as zin:
        parts = {n: zin.read(n) for n in zin.namelist()}

    theme_colors = {
        "dk1": "25282A",
        "lt1": "FFFFFF",
        "dk2": "535959",
        "lt2": "F5F6F7",
        "accent1": accent,
        "accent2": accent_muted,
        "accent3": accent_border,
        "accent4": accent_tint,
        "accent5": highlight,
        "accent6": "FFFDF0",
        "hlink": accent,
        "folHlink": "535959",
    }

    for name, raw in list(parts.items()):
        if not name.endswith(".xml"):
            continue
        tree = ET.fromstring(raw)
        changed = False

        if "/theme/" in name:
            for fs in tree.iter(f"{A_NS}fontScheme"):
                fs.set("name", font_name)
                for node in fs.iter():
                    if node.tag in (f"{A_NS}latin", f"{A_NS}ea", f"{A_NS}cs") or node.get("script") == "Jpan":
                        node.set("typeface", font_name)
                        changed = True
            for cs in tree.iter(f"{A_NS}clrScheme"):
                cs.set("name", f"Custom #{accent}")
                for child in cs:
                    slot = ET.QName(child).localname
                    if slot in theme_colors:
                        child.clear()
                        ET.SubElement(child, f"{A_NS}srgbClr", val=theme_colors[slot])
                        changed = True

        elif name in ("ppt/presentation.xml",) or name.startswith(("ppt/slideMasters/", "ppt/slideLayouts/")):
            for node in tree.iter():
                if node.get("typeface") == "BIZ UDPGothic" and font_name != "BIZ UDPGothic":
                    node.set("typeface", font_name)
                    changed = True

        elif name == "docProps/core.xml":
            dc = "{http://purl.org/dc/elements/1.1/}"
            t_node = tree.find(dc + "title")
            if t_node is None:
                t_node = ET.SubElement(tree, dc + "title")
            t_node.text = title
            changed = True

        if changed:
            parts[name] = ET.tostring(tree, encoding="UTF-8", xml_declaration=True, standalone=True)

    out_potx.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(out_potx, "w", ZIP_DEFLATED, compresslevel=9) as zout:
        for k, v in parts.items():
            zout.writestr(k, v)

    return {
        "accent": f"#{accent}",
        "accent_muted": f"#{accent_muted}",
        "accent_border": f"#{accent_border}",
        "accent_tint": f"#{accent_tint}",
        "highlight": f"#{highlight}",
    }


def write_style_profile(
    profile_path: Path,
    template_path: Path,
    palette: dict[str, str],
    font_name: str,
    tone: str,
    from_deck: Path | None,
    use_original_master: bool,
    extracted: dict | None,
) -> None:
    lines = [
        "# Slide Style Profile",
        "",
        "次回以降のスライド制作・改訂では、毎回ヒアリングを繰り返さず本プロファイルを既定として適用する。",
        "",
        "## 基本設定",
        "",
        f"- **ベーステンプレート**: `{template_path.resolve()}`",
        f"- **テンプレート運用**: {'既存資料・社内マスターを直接流用' if use_original_master else 'jp-slide-craft 標準レイアウトをベースにカスタム生成'}",
        f"- **既定フォント**: `{font_name}`",
        f"- **トーン・用途**: {tone}",
        "",
        "## カラーパレット",
        "",
        "| 役割 | HEX | 用途 |",
        "| --- | --- | --- |",
        "| 背景 | `#FFFFFF` | 全スライド純白背景（社内マスター指定がある場合のみ例外） |",
        "| 本文文字 | `#25282A` | 見出し・本文・表文字 |",
        "| 補助文字 | `#535959` | 補足・凡例・ラベル |",
        f"| メインアクセント | `{palette['accent']}` | 主役枠線・強調見出し・主要棒グラフ・矢印 |",
        f"| 淡い強調面（枠線なし） | `{palette['accent_tint']}` | 強調帯・戦略の肝・主役列背景 |",
        f"| 淡い区切り線 | `{palette['accent_border']}` | グループ内の細い区切り線 |",
        "| 中立の淡い面（枠線なし） | `#F5F6F7` | 従来・背景・並列カード面 |",
        f"| 価値ハイライト | `{palette['highlight']}` | メインメッセージの価値核心（1〜2箇所） |",
        "| 発表者注釈吹き出し | `#FFFDF0` | クリーム塗り・枠 `#B3ACA0`・薄い影あり |",
        "| 会話吹き出し | `#FFFFFF` | 白塗り・枠 `#BCC2C6`・影なし |",
        "",
    ]
    if from_deck is not None and extracted is not None:
        lines.extend([
            "## 参照した既存資料",
            "",
            f"- **参照元ファイル**: `{from_deck.resolve()}`（{extracted['slide_count']}枚・{extracted['dimensions_pt']['aspect']}）",
            f"- **抽出された背景色**: `{extracted['dominant_background']}`",
            f"- **抽出された主要フォント**: `{extracted['suggested_font']}`",
            f"- **抽出されたアクセント候補**: " + (
                ", ".join(f"`{c['hex']}`" for c in extracted["top_accent_candidates"][:4]) or f"`{palette['accent']}`"
            ),
            "",
            "※既存資料に二重枠・11pt未満の極小文字・不要な読点・発表者ノート等があっても再現せず、`jp-slide-craft` の可読性基準で整える。",
            "",
        ])

    profile_path.parent.mkdir(parents=True, exist_ok=True)
    profile_path.write_text("\n".join(lines), encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Initialize a customized .potx template and style-profile.md from onboarding choices or a reference deck."
    )
    parser.add_argument("--out", type=Path, required=True, help="Output path for customized .potx template")
    parser.add_argument("--profile", type=Path, default=None, help="Optional output path for style-profile.md")
    parser.add_argument("--from-deck", type=Path, default=None, help="Optional existing .pptx/.potx to extract style from")
    parser.add_argument("--accent", type=str, default=None, help="Main brand accent HEX (e.g. #1B365D)")
    parser.add_argument("--font", type=str, default=None, help="Default font family (e.g. 'BIZ UDPGothic', 'Noto Sans JP')")
    parser.add_argument("--highlight", type=str, default="#FFFAD8", help="Gentle value highlight HEX (default: #FFFAD8)")
    parser.add_argument("--tone", type=str, default="ビジネス提案・決裁向け（簡潔・落ち着き）", help="Tone/usage note")
    parser.add_argument("--title", type=str, default="Custom Business Slide Template", help="Template metadata title")
    parser.add_argument(
        "--use-original-master",
        action="store_true",
        help="Record --from-deck itself as the template master in style-profile.md instead of cloning default.potx",
    )
    args = parser.parse_args()

    extracted = extract_style(args.from_deck) if args.from_deck else None
    accent = args.accent or (extracted["suggested_accent"] if extracted else "#1F4E3D")
    font = args.font or (extracted["suggested_font"] if extracted else "BIZ UDPGothic")

    if args.use_original_master:
        if not args.from_deck:
            raise SystemExit("ERROR: --use-original-master requires --from-deck")
        acc = normalize_hex(accent)
        hi = normalize_hex(args.highlight)
        palette = {
            "accent": f"#{acc}",
            "accent_muted": f"#{blend_hex(acc, 'FFFFFF', 0.55)}",
            "accent_border": f"#{blend_hex(acc, 'FFFFFF', 0.30)}",
            "accent_tint": f"#{blend_hex(acc, 'FFFFFF', 0.08)}",
            "highlight": f"#{hi}",
        }
        template_for_profile = args.from_deck
        print(f"Using original master directly: {args.from_deck.resolve()}")
    else:
        palette = build_custom_potx(
            out_potx=args.out,
            accent_hex=accent,
            font_name=font,
            highlight_hex=args.highlight,
            title=args.title,
        )
        template_for_profile = args.out
        print(f"Generated custom template: {args.out.resolve()} (accent={palette['accent']}, font={font})")

    if args.profile:
        write_style_profile(
            profile_path=args.profile,
            template_path=template_for_profile,
            palette=palette,
            font_name=font,
            tone=args.tone,
            from_deck=args.from_deck,
            use_original_master=args.use_original_master,
            extracted=extracted,
        )
        print(f"Wrote style profile: {args.profile.resolve()}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
