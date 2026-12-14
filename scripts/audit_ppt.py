# -*- coding: utf-8 -*-
"""
Structural & layout overflow audit for generated .pptx files.
Usage: python audit_ppt.py <deck.pptx>
"""

import math
import sys
from pathlib import Path
from pptx import Presentation

EMU_PER_INCH = 914400.0
EXPECTED_W = 13.333
EXPECTED_H = 7.500


def _est_lines(text, box_w_in, font_pt):
    if not text:
        return 0
    # Conservative width estimate for CJK + ASCII mix
    usable_pt = max(24.0, box_w_in * 72.0 - 8.0)
    total = 0
    for para in text.split("\n"):
        if not para:
            total += 1
            continue
        cjk = sum(1 for ch in para if ord(ch) > 127)
        asc = len(para) - cjk
        text_pt = cjk * font_pt * 1.02 + asc * font_pt * 0.56
        total += max(1, int(math.ceil(text_pt / usable_pt)))
    return total


def audit_pptx(pptx_path):
    prs = Presentation(str(pptx_path))
    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH

    errors = []
    warnings = []

    if abs(w_in - EXPECTED_W) > 0.05 or abs(h_in - EXPECTED_H) > 0.05:
        errors.append(f"Slide dimensions {w_in:.3f}x{h_in:.3f} in != 16:9 ({EXPECTED_W}x{EXPECTED_H} in)")

    for idx, slide in enumerate(prs.slides, start=1):
        # Check speaker notes
        notes_txt = ""
        if slide.has_notes_slide:
            notes_txt = slide.notes_slide.notes_text_frame.text.strip()
        if not notes_txt:
            warnings.append(f"Slide {idx}: missing speaker notes")

        for s_idx, shp in enumerate(slide.shapes, start=1):
            x = shp.left / EMU_PER_INCH
            y = shp.top / EMU_PER_INCH
            w = shp.width / EMU_PER_INCH
            h = shp.height / EMU_PER_INCH

            if x < -0.02 or y < -0.02 or (x + w) > w_in + 0.03 or (y + h) > h_in + 0.03:
                errors.append(
                    f"Slide {idx} shape#{s_idx} out of canvas bounds: "
                    f"({x:.2f}, {y:.2f}, {w:.2f}x{h:.2f})"
                )

            if shp.has_text_frame:
                txt = shp.text_frame.text.strip()
                if "[Missing image:" in txt:
                    errors.append(f"Slide {idx} shape#{s_idx}: {txt}")
                if txt and shp.shape_type == 17:  # TEXT_BOX
                    # Estimate max font size used
                    max_pt = 12.5
                    for p in shp.text_frame.paragraphs:
                        for r in p.runs:
                            if r.font.size:
                                max_pt = max(max_pt, r.font.size.pt)
                    est = _est_lines(txt, w, max_pt)
                    needed_in = est * (max_pt * 1.28 / 72.0)
                    if needed_in > h + 0.14:
                        warnings.append(
                            f"Slide {idx} textbox#{s_idx} potential vertical overflow: "
                            f"needed~{needed_in:.2f}in > box_h={h:.2f}in (text='{txt[:32]}...')"
                        )

    print(f"=== Audit Report: {Path(pptx_path).name} ({len(prs.slides)} slides) ===")
    print(f"Errors: {len(errors)} | Warnings: {len(warnings)}")
    for e in errors:
        print(f"  [ERROR] {e}")
    for w in warnings:
        print(f"  [WARN]  {w}")
    if not errors and not warnings:
        print("  [PASS] All structural & overflow checks passed cleanly.")
    return 1 if errors else 0


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python audit_ppt.py <deck.pptx>")
        sys.exit(1)
    sys.exit(audit_pptx(sys.argv[1]))
