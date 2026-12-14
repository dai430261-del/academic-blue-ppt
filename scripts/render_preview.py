# -*- coding: utf-8 -*-
"""
Export .pptx slides to PNG previews.
Uses PowerPoint/WPS COM -> PDF -> PyMuPDF when available, and automatically
falls back to a high-fidelity Pillow renderer inside sandboxed environments.

Usage:
  python render_preview.py <deck.pptx> <preview_dir> [--backend auto|com|pillow]
"""

import argparse
import io
import tempfile
from pathlib import Path

try:
    import pymupdf as fitz
except ImportError:
    import fitz

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

EMU_PER_INCH = 914400.0
FONT_REG = r"C:\Windows\Fonts\msyh.ttc"
FONT_BOLD = r"C:\Windows\Fonts\msyhbd.ttc"


def export_pdf_via_com(pptx_abs, pdf_abs):
    import win32com.client

    last_err = None
    for prog_id in ("PowerPoint.Application", "KWPP.Application"):
        app = None
        pres = None
        try:
            app = win32com.client.DispatchEx(prog_id)
            if prog_id == "PowerPoint.Application":
                try:
                    app.DisplayAlerts = 0
                except Exception:
                    pass
                pres = app.Presentations.Open(str(pptx_abs), WithWindow=False)
                pres.SaveAs(str(pdf_abs), 32)
            else:
                pres = app.Presentations.Open(str(pptx_abs))
                pres.ExportAsFixedFormat(str(pdf_abs), 2)
            return prog_id
        except Exception as exc:
            last_err = exc
        finally:
            if pres is not None:
                try:
                    pres.Close()
                except Exception:
                    pass
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass
    raise RuntimeError(f"COM export failed: {last_err}")


def _rgb_tuple(color_obj, default=None):
    try:
        if color_obj is not None and color_obj.rgb is not None:
            rgb = color_obj.rgb
            return (rgb[0], rgb[1], rgb[2])
    except Exception:
        pass
    return default


def _get_font(size_px, bold=False, cache={}):
    key = (int(round(size_px)), bool(bold))
    if key not in cache:
        path = FONT_BOLD if bold else FONT_REG
        try:
            cache[key] = ImageFont.truetype(path, max(8, key[0]))
        except Exception:
            cache[key] = ImageFont.load_default()
    return cache[key]


def _text_width(font, text):
    if not text:
        return 0.0
    bbox = font.getbbox(text)
    return float(bbox[2] - bbox[0])


def _tokenize_for_wrap(text):
    tokens = []
    buf = ""
    for ch in text:
        if ord(ch) > 127 or ch in " \t":
            if buf:
                tokens.append(buf)
                buf = ""
            tokens.append(ch)
        else:
            buf += ch
    if buf:
        tokens.append(buf)
    return tokens


def _render_text_frame(draw, tf, box_x, box_y, box_w, box_h, px_per_in, px_per_pt):
    ml = (tf.margin_left / EMU_PER_INCH) * px_per_in if tf.margin_left is not None else 4.0
    mr = (tf.margin_right / EMU_PER_INCH) * px_per_in if tf.margin_right is not None else 4.0
    mt = (tf.margin_top / EMU_PER_INCH) * px_per_in if tf.margin_top is not None else 2.0
    mb = (tf.margin_bottom / EMU_PER_INCH) * px_per_in if tf.margin_bottom is not None else 2.0

    inner_x = box_x + ml
    inner_w = max(12.0, box_w - ml - mr)
    wrap = bool(tf.word_wrap)

    rendered_lines = []
    for p_idx, para in enumerate(tf.paragraphs):
        runs = list(para.runs)
        if not runs and not para.text:
            continue
        if not runs:
            # Empty runs fallback
            class _R:
                text = para.text
                class font:
                    size = None
                    bold = False
                    color = None
            runs = [_R()]

        # Expand runs into wrapped visual lines
        cur_line = []  # list of (text, font, color_rgb, size_px)
        cur_w = 0.0
        max_line_px = 14.0

        def flush_line(is_last_in_para=False):
            nonlocal cur_line, cur_w, max_line_px
            ls = para.line_spacing if isinstance(para.line_spacing, (int, float)) else 1.2
            sa = (para.space_after.pt * px_per_pt) if (is_last_in_para and para.space_after is not None) else 0.0
            rendered_lines.append({
                "segs": cur_line,
                "w": cur_w,
                "h": max_line_px * ls,
                "space_after": sa,
                "align": para.alignment or PP_ALIGN.LEFT,
            })
            cur_line = []
            cur_w = 0.0
            max_line_px = 14.0

        for run in runs:
            r_pt = run.font.size.pt if (run.font and run.font.size) else 12.5
            r_px = r_pt * px_per_pt
            r_bold = bool(run.font.bold) if run.font else False
            r_col = _rgb_tuple(run.font.color, (43, 52, 69)) if run.font else (43, 52, 69)
            font = _get_font(r_px, r_bold)
            max_line_px = max(max_line_px, r_px)

            for tok in _tokenize_for_wrap(run.text):
                tw = _text_width(font, tok)
                if wrap and cur_line and (cur_w + tw > inner_w + 1.0) and tok.strip():
                    flush_line(False)
                    max_line_px = max(max_line_px, r_px)
                if cur_line and cur_line[-1][1] == font and cur_line[-1][2] == r_col:
                    prev_txt, _, _, _ = cur_line[-1]
                    cur_line[-1] = (prev_txt + tok, font, r_col, r_px)
                else:
                    cur_line.append((tok, font, r_col, r_px))
                cur_w += tw

        flush_line(True)

    if not rendered_lines:
        return

    total_h = sum(ln["h"] + ln["space_after"] for ln in rendered_lines) - rendered_lines[-1]["space_after"]
    anchor = tf.vertical_anchor
    if anchor == MSO_ANCHOR.MIDDLE:
        cur_y = box_y + mt + max(0.0, (box_h - mt - mb - total_h) / 2.0)
    elif anchor == MSO_ANCHOR.BOTTOM:
        cur_y = box_y + box_h - mb - total_h
    else:
        cur_y = box_y + mt

    for ln in rendered_lines:
        if ln["align"] == PP_ALIGN.CENTER:
            lx = inner_x + max(0.0, (inner_w - ln["w"]) / 2.0)
        elif ln["align"] == PP_ALIGN.RIGHT:
            lx = inner_x + max(0.0, inner_w - ln["w"])
        else:
            lx = inner_x

        for txt, font, col, _ in ln["segs"]:
            if txt:
                draw.text((lx, cur_y), txt, font=font, fill=col)
                lx += _text_width(font, txt)
        cur_y += ln["h"] + ln["space_after"]


def _draw_shape(img, draw, shp, px_per_in, px_per_pt):
    x = (shp.left / EMU_PER_INCH) * px_per_in
    y = (shp.top / EMU_PER_INCH) * px_per_in
    w = (shp.width / EMU_PER_INCH) * px_per_in
    h = (shp.height / EMU_PER_INCH) * px_per_in

    if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
        with Image.open(io.BytesIO(shp.image.blob)) as pic:
            pic_rgb = pic.convert("RGBA")
            resized = pic_rgb.resize((max(1, int(round(w))), max(1, int(round(h)))), Image.LANCZOS)
            img.paste(resized, (int(round(x)), int(round(y))), resized)
        return

    if shp.shape_type == MSO_SHAPE_TYPE.TABLE:
        tbl = shp.table
        col_xs = [x]
        for col in tbl.columns:
            col_xs.append(col_xs[-1] + (col.width / EMU_PER_INCH) * px_per_in)
        row_ys = [y]
        for row in tbl.rows:
            row_ys.append(row_ys[-1] + (row.height / EMU_PER_INCH) * px_per_in)
        for ri, row in enumerate(tbl.rows):
            for ci, cell in enumerate(row.cells):
                cx0, cx1 = col_xs[ci], col_xs[ci + 1]
                cy0, cy1 = row_ys[ri], row_ys[ri + 1]
                fill_rgb = None
                try:
                    if cell.fill.type == 1:
                        fill_rgb = _rgb_tuple(cell.fill.fore_color)
                except Exception:
                    pass
                draw.rectangle([cx0, cy0, cx1, cy1], fill=fill_rgb, outline=(210, 220, 235), width=1)
                if cell.text_frame:
                    _render_text_frame(draw, cell.text_frame, cx0, cy0, cx1 - cx0, cy1 - cy0, px_per_in, px_per_pt)
        return

    # AutoShape or TextBox
    fill_rgb = None
    try:
        if shp.fill.type == 1:
            fill_rgb = _rgb_tuple(shp.fill.fore_color)
    except Exception:
        pass

    line_rgb = None
    line_w = 1
    try:
        if shp.line.fill.type == 1:
            line_rgb = _rgb_tuple(shp.line.color)
            if shp.line.width:
                line_w = max(1, int(round(shp.line.width.pt * px_per_pt)))
    except Exception:
        pass

    if shp.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and (fill_rgb is not None or line_rgb is not None):
        atype = shp.auto_shape_type
        if atype == MSO_AUTO_SHAPE_TYPE.OVAL:
            draw.ellipse([x, y, x + w, y + h], fill=fill_rgb, outline=line_rgb, width=line_w if line_rgb else 0)
        elif atype == MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE:
            adj = 0.1
            try:
                adj = float(shp.adjustments[0])
            except Exception:
                pass
            rad = max(2.0, min(w, h) * adj * 0.5)
            draw.rounded_rectangle([x, y, x + w, y + h], radius=rad, fill=fill_rgb, outline=line_rgb, width=line_w if line_rgb else 0)
        else:
            draw.rectangle([x, y, x + w, y + h], fill=fill_rgb, outline=line_rgb, width=line_w if line_rgb else 0)

    if shp.has_text_frame:
        _render_text_frame(draw, shp.text_frame, x, y, w, h, px_per_in, px_per_pt)


def render_pptx_via_pillow(pptx_abs, out_dir, target_width=1600):
    prs = Presentation(str(pptx_abs))
    slide_w_in = prs.slide_width / EMU_PER_INCH
    slide_h_in = prs.slide_height / EMU_PER_INCH
    px_per_in = target_width / slide_w_in
    px_per_pt = px_per_in / 72.0
    target_height = int(round(slide_h_in * px_per_in))

    for idx, slide in enumerate(prs.slides, start=1):
        bg_rgb = (255, 255, 255)
        try:
            if slide.background.fill.type == 1:
                bg_rgb = _rgb_tuple(slide.background.fill.fore_color, (255, 255, 255))
        except Exception:
            pass
        canvas = Image.new("RGB", (target_width, target_height), bg_rgb)
        draw = ImageDraw.Draw(canvas)
        for shp in slide.shapes:
            _draw_shape(canvas, draw, shp, px_per_in, px_per_pt)
        out_png = out_dir / f"slide_{idx:02d}.png"
        canvas.save(str(out_png))
        print(f"Rendered {out_png.name} ({canvas.width}x{canvas.height}) [pillow]")


def render_pngs(pptx_path, out_dir, target_width=1600, backend="auto"):
    pptx_abs = Path(pptx_path).resolve()
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    if backend in ("auto", "com"):
        try:
            with tempfile.TemporaryDirectory() as tmpdir:
                pdf_abs = Path(tmpdir) / (pptx_abs.stem + ".pdf")
                engine = export_pdf_via_com(pptx_abs, pdf_abs)
                print(f"Exported PDF via {engine} -> {pdf_abs.name}")
                doc = fitz.open(str(pdf_abs))
                for i, page in enumerate(doc, start=1):
                    zoom = target_width / float(page.rect.width)
                    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                    out_png = out_dir / f"slide_{i:02d}.png"
                    pix.save(str(out_png))
                    print(f"Rendered {out_png.name} ({pix.width}x{pix.height}) [com]")
                doc.close()
            return
        except Exception as exc:
            if backend == "com":
                raise
            print(f"[INFO] COM unavailable ({exc}); falling back to Pillow preview renderer.")

    render_pptx_via_pillow(pptx_abs, out_dir, target_width=target_width)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Render .pptx slides to PNG previews.")
    parser.add_argument("pptx_path", help="Input .pptx file")
    parser.add_argument("preview_dir", help="Output PNG directory")
    parser.add_argument("--backend", choices=["auto", "com", "pillow"], default="auto")
    parser.add_argument("--width", type=int, default=1600)
    args = parser.parse_args()
    render_pngs(args.pptx_path, args.preview_dir, target_width=args.width, backend=args.backend)
