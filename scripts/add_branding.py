#!/usr/bin/env python3
"""
Lossless incremental PPTX processor for editorial-ppt-skill:
  1. Adds refined publisher branding to Cover, Dark Divider, Light Content, and Closing slides.
  2. Automatically re-syncs hardcoded "XX / NN" page numbers after manual slide deletions/insertions.
Preserves 100% of the user's manual edits, images, charts, and speaker notes.
"""
import argparse
import os
import re
import sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

DARK_BACKGROUNDS = {"0F1117", "0B1B33", "0C0E14", "11131A", "14161A"}
PAGE_RE = re.compile(r"^\d{1,2}\s*/\s*\d{1,2}$")


def detect_dark_bg(slide):
    try:
        if slide.background.fill.type == 1:
            rgb_hex = str(slide.background.fill.fore_color.rgb).upper()
            if rgb_hex in DARK_BACKGROUNDS:
                return True
            r, g, b = int(rgb_hex[0:2], 16), int(rgb_hex[2:4], 16), int(rgb_hex[4:6], 16)
            luminance = 0.299 * r + 0.587 * g + 0.114 * b
            return luminance < 90
    except Exception:
        pass
    return False


def add_branding_and_sync_pages(src, dst, prefix, name, font_name="Noto Sans SC", sync_pages=True):
    prs = Presentation(src)
    total = len(prs.slides)

    for idx, slide in enumerate(prs.slides, 1):
        is_dark = detect_dark_bg(slide)

        # 1. Sync page numbers
        if sync_pages:
            for sh in slide.shapes:
                if sh.has_text_frame:
                    txt = sh.text_frame.text.strip()
                    if PAGE_RE.match(txt):
                        for p in sh.text_frame.paragraphs:
                            if p.runs:
                                p.runs[0].text = f"{idx:02d} / {total:02d}"
                                for r in p.runs[1:]:
                                    r.text = ""
                            else:
                                p.text = f"{idx:02d} / {total:02d}"

        # 2. Stamp brand imprint by slide archetype
        if idx == 1:
            # Cover slide: bottom-left signature with subtle accent bar
            bar = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(6.77), Inches(0.28), Inches(0.045)
            )
            bar.fill.solid()
            bar.fill.fore_color.rgb = RGBColor(0xC8, 0x4B, 0x31)
            bar.line.fill.background()

            tb = slide.shapes.add_textbox(Inches(1.24), Inches(6.62), Inches(6.8), Inches(0.34))
            tf = tb.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT

            r1 = p.add_run()
            r1.text = prefix
            r1.font.name = font_name
            r1.font.size = Pt(11.5)
            r1.font.bold = True
            r1.font.color.rgb = RGBColor(0xE8, 0x98, 0x86) if is_dark else RGBColor(0xC8, 0x4B, 0x31)

            r2 = p.add_run()
            r2.text = name
            r2.font.name = font_name
            r2.font.size = Pt(12)
            r2.font.bold = True
            r2.font.color.rgb = RGBColor(0xE2, 0xDD, 0xD5) if is_dark else RGBColor(0x14, 0x16, 0x1A)

        elif is_dark:
            # Dark chapter divider or closing slide: bottom-left subtle signature
            tb = slide.shapes.add_textbox(Inches(0.85), Inches(7.06), Inches(5.8), Inches(0.26))
            tf = tb.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT

            r1 = p.add_run()
            r1.text = prefix
            r1.font.name = font_name
            r1.font.size = Pt(9.8)
            r1.font.color.rgb = RGBColor(0x7D, 0x86, 0x99)

            r2 = p.add_run()
            r2.text = name
            r2.font.name = font_name
            r2.font.size = Pt(9.8)
            r2.font.bold = True
            r2.font.color.rgb = RGBColor(0xA6, 0xAF, 0xC2)

        else:
            # Light content slide: symmetric center footer
            tb = slide.shapes.add_textbox(Inches(4.46), Inches(7.11), Inches(4.40), Inches(0.25))
            tf = tb.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER

            r1 = p.add_run()
            r1.text = prefix
            r1.font.name = font_name
            r1.font.size = Pt(9.8)
            r1.font.color.rgb = RGBColor(0x85, 0x8C, 0x9A)

            r2 = p.add_run()
            r2.text = name
            r2.font.name = font_name
            r2.font.size = Pt(9.8)
            r2.font.bold = True
            r2.font.color.rgb = RGBColor(0x4B, 0x52, 0x60)

    prs.save(dst)
    print(f"OK: Branded {total} slides -> {os.path.abspath(dst)}")


def main():
    parser = argparse.ArgumentParser(description="Add publisher branding and sync page numbers on a PPTX.")
    parser.add_argument("src", help="Source .pptx file")
    parser.add_argument("dst", help="Output .pptx file")
    parser.add_argument("--prefix", default="出品：", help="Brand prefix (default: 出品：)")
    parser.add_argument("--name", required=True, help="Publisher / brand name (e.g. 激波之影 · 杨彧鑫AI)")
    parser.add_argument("--font", default="Noto Sans SC", help="CJK font name")
    parser.add_argument("--no-sync-pages", action="store_true", help="Do not touch existing page numbers")
    args = parser.parse_args()

    if not os.path.isfile(args.src):
        print(f"ERROR: Source not found: {args.src}", file=sys.stderr)
        sys.exit(1)

    add_branding_and_sync_pages(
        args.src, args.dst, args.prefix, args.name, args.font, sync_pages=not args.no_sync_pages
    )


if __name__ == "__main__":
    main()
