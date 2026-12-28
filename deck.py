# -*- coding: utf-8 -*-
"""Build a 16:9 draft PPTX from a content dict + a template JSON (python-pptx only)."""
import os
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

SLIDE_W = 13.333
SLIDE_H = 7.5


def _rgb(hexstr):
    hexstr = hexstr.lstrip("#")
    return RGBColor(int(hexstr[0:2], 16), int(hexstr[2:4], 16), int(hexstr[4:6], 16))


def _set_font(run, name, size, color, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = _rgb(color)


def _textbox(slide, left, top, width, height, text, font, size, color, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.2):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    r = p.add_run()
    r.text = text
    _set_font(r, font, size, color, bold)
    return box


def _rect(slide, left, top, width, height, color):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    shp.fill.solid()
    shp.fill.fore_color.rgb = _rgb(color)
    shp.line.fill.background()
    return shp


def _oval(slide, left, top, w, h, color):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left), Inches(top), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = _rgb(color)
    shp.line.fill.background()
    return shp


def _bg(slide, color):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = _rgb(color)


def _cover_decor(slide, c, decor):
    if decor == "bars":
        _rect(slide, 11.85, 0, 0.75, SLIDE_H, c["cover_soft"])
        _rect(slide, 12.6, 0, 0.35, SLIDE_H, c["accent"])
        _rect(slide, 12.95, 0, 0.383, SLIDE_H, c["cover_deep"])
    elif decor == "seal":
        _rect(slide, 11.5, 1.15, 1.0, 1.0, c["accent"])
        _textbox(slide, 11.5, 1.15, 1.0, 1.0, "稿", "Microsoft YaHei", 26, "FFFFFF",
                 bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        _rect(slide, 1.15, 5.25, 5.6, 0.03, c["cover_sub"])
    else:  # bubbles (default)
        _oval(slide, 9.2, -1.6, 6.0, 6.0, c["cover_soft"])
        _oval(slide, 11.2, 4.0, 4.2, 4.2, c["cover_deep"])


def _editorial_cover_decor(slide, c, f_head, mark="AI"):
    """Editorial cover: big mark for editorial; a quiet moon gate + seal for ink-wash."""
    if not mark:
        ring = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(8.95), Inches(1.4), Inches(3.4), Inches(3.4))
        ring.fill.background()
        ring.line.color.rgb = _rgb(c.get("page_ink", "1F2320"))
        ring.line.width = Pt(1.25)
        _rect(slide, 11.25, 4.42, 0.62, 0.62, c["accent"])
        _textbox(slide, 11.25, 4.42, 0.62, 0.62, "稿", f_head, 22, "FFFFFF",
                 bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        return
    _textbox(slide, 9.15, 1.35, 3.55, 4.0, mark, f_head, 210, c["accent"],
             bold=True, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)


def _editorial_statement_slide(prs, blank, slide_data, tpl, page, total):
    c = tpl["colors"]
    fonts = tpl.get("fonts", {})
    f_head = fonts.get("heading", "Noto Serif SC")
    f_body = fonts.get("body", "Noto Sans SC")
    s = prs.slides.add_slide(blank)
    _bg(s, c["cover_bg"])
    _textbox(s, 0.72, 0.43, 6.5, 0.3, tpl.get("kicker", "LOCAL AI / FIELD NOTE"),
             f_body, 10, c["cover_foot"])
    _textbox(s, 10.2, 0.43, 2.4, 0.3, f"{page:02d} / {total:02d}", f_body, 10, c["cover_foot"],
             align=PP_ALIGN.RIGHT)
    _rect(s, 0.72, 0.78, 11.89, 0.014, c.get("hairline", "2D3339"))

    heading = (slide_data.get("heading") or "").strip()
    bullets = [str(b).strip() for b in slide_data.get("bullets", []) if str(b).strip()]
    h_size = 46 if len(heading) <= 14 else (40 if len(heading) <= 22 else 32)
    _textbox(s, 0.72, 2.0, 10.8, 2.1, heading, f_head, h_size, c["cover_ink"], bold=True,
             line_spacing=1.16)
    if bullets:
        sub = "    ".join(bullets[:3])
        _textbox(s, 0.72, 4.65, 10.5, 1.35, sub, f_body, 17, c["cover_sub"], line_spacing=1.4)
    _rect(s, 0.72, 6.72, 11.89, 0.014, c.get("hairline", "2D3339"))
    _textbox(s, 0.72, 6.9, 9.0, 0.3, tpl.get("footer", ""), f_body, 9, c["cover_foot"])
    return s


def _statement_slide(prs, blank, content, slide_data, img_path, tpl, template_name, page, total):
    c = tpl["colors"]
    fonts = tpl.get("fonts", {})
    f_head = fonts.get("heading", "Microsoft YaHei")
    f_body = fonts.get("body", "Microsoft YaHei")
    decor = tpl.get("decor", "bubbles")
    if decor == "editorial":
        return _editorial_statement_slide(prs, blank, slide_data, tpl, page, total)

    s = prs.slides.add_slide(blank)
    _bg(s, c["cover_bg"])
    if decor == "bars":
        _rect(s, 0, 0, 0.22, SLIDE_H, c["accent"])
    elif decor == "seal":
        _rect(s, 12.2, 0.55, 0.65, 0.65, c["accent"])
    else:
        _oval(s, 10.0, -1.8, 5.6, 5.6, c["cover_soft"])

    heading = (slide_data.get("heading") or "").strip()
    bullets = [str(b).strip() for b in slide_data.get("bullets", []) if str(b).strip()]
    _textbox(s, 1.1, 2.35, 11.15, 0.25, tpl.get("kicker", "LOCAL AI DECK · DRAFT"), f_body, 10,
             c["accent"], bold=True, align=PP_ALIGN.CENTER)
    _rect(s, 6.12, 2.95, 1.1, 0.05, c["accent"])
    h_size = 36 if len(heading) <= 22 else (30 if len(heading) <= 34 else 24)
    _textbox(s, 1.15, 3.2, 11.05, 1.35, heading, f_head, h_size, c["cover_ink"], bold=True,
             align=PP_ALIGN.CENTER, line_spacing=1.2)
    if bullets:
        sub = "    ".join(bullets[:3])
        _textbox(s, 1.6, 4.85, 10.1, 1.15, sub, f_body, 15, c["cover_sub"], align=PP_ALIGN.CENTER, line_spacing=1.4)
    _textbox(s, 0.75, 6.95, 8.0, 0.3, tpl.get("footer", ""), f_body, 9, c["cover_foot"])
    _textbox(s, 11.2, 6.95, 1.45, 0.3, f"{page:02d} / {total:02d}", f_body, 9, c["cover_foot"], align=PP_ALIGN.RIGHT)
    return s


def build_deck(content, images, out_path, template):
    """content: {title, subtitle, slides:[{heading, bullets[], image_prompt, layout?}]}
    images: list per content slide of image path or None
    template: dict loaded from templates/*.json
    """
    c = template["colors"]
    fonts = template.get("fonts", {})
    f_head = fonts.get("heading", "Microsoft YaHei")
    f_body = fonts.get("body", "Microsoft YaHei")
    decor = template.get("decor", "bubbles")
    kicker = template.get("kicker", "LOCAL AI DECK · DRAFT")
    footer = template.get("footer", "AI 生成草稿 · 数字、日期、专名请人工核对")

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank = prs.slide_layouts[6]
    total = len(content["slides"]) + 1

    # ---------- cover ----------
    s = prs.slides.add_slide(blank)
    _bg(s, c["cover_bg"])
    title = content.get("title", "").strip() or "未命名主题"
    subtitle = content.get("subtitle", "").strip()
    if decor == "editorial":
        _textbox(s, 0.72, 0.43, 7.0, 0.3, kicker, f_body, 10, c["cover_foot"])
        _textbox(s, 10.2, 0.43, 2.4, 0.3, "2026 / DRAFT", f_body, 10, c["cover_foot"], align=PP_ALIGN.RIGHT)
        _rect(s, 0.72, 0.78, 11.89, 0.014, c.get("hairline", "2D3339"))
        _editorial_cover_decor(s, c, f_head, template.get("mark", "AI"))
        t_size = 50 if len(title) <= 12 else (42 if len(title) <= 20 else 34)
        _textbox(s, 0.72, 1.8, 8.6, 2.6, title, f_head, t_size, c["cover_ink"], bold=True, line_spacing=1.16)
        if subtitle:
            _textbox(s, 0.74, 4.65, 8.0, 0.9, subtitle, f_body, 19, c["cover_sub"], line_spacing=1.25)
        _rect(s, 0.72, 6.72, 11.89, 0.014, c.get("hairline", "2D3339"))
        _textbox(s, 0.72, 6.9, 8.5, 0.3, kicker + "  ·  " + template.get("name", ""), f_body, 10, c["cover_foot"])
        _textbox(s, 11.0, 6.9, 1.6, 0.3, f"01 / {total:02d}", f_body, 10, c["cover_foot"], align=PP_ALIGN.RIGHT)
    else:
        _cover_decor(s, c, decor)
        _rect(s, 0.85, 2.05, 0.09, 1.75, c["accent"])
        t_size = 44 if len(title) <= 16 else (38 if len(title) <= 24 else 32)
        _textbox(s, 1.15, 1.95, 10.5, 1.7, title, f_head, t_size, c["cover_ink"], bold=True, line_spacing=1.15)
        if subtitle:
            _textbox(s, 1.17, 3.85, 10.2, 0.7, subtitle, f_body, 17, c["cover_sub"])
        _textbox(s, 1.17, 6.55, 8.5, 0.4, kicker + "  ·  " + template.get("name", ""), f_body, 10.5, c["cover_foot"])
        _textbox(s, 10.2, 6.55, 1.45, 0.4, f"01 / {total:02d}", f_body, 10.5, c["cover_foot"], align=PP_ALIGN.RIGHT)

    # ---------- content slides ----------
    for idx, slide_data in enumerate(content["slides"], start=1):
        heading = (slide_data.get("heading") or "").strip()
        bullets = [str(b).strip() for b in slide_data.get("bullets", []) if str(b).strip()]
        img_path = images[idx - 1] if idx - 1 < len(images) else None
        has_img = bool(img_path and os.path.exists(img_path))
        layout = (slide_data.get("layout") or "auto").strip().lower()

        if layout == "statement":
            _statement_slide(prs, blank, content, slide_data, img_path, template, template.get("name", ""), idx + 1, total)
            continue

        if layout == "auto":
            layout = "image_right" if has_img else "bullets"
        s = prs.slides.add_slide(blank)
        _bg(s, c["page_bg"])

        # template-specific decoration
        if decor == "bars":
            _rect(s, 0, 0, 0.16, SLIDE_H, c["accent"])
            _rect(s, 0.16, 0, 0.05, SLIDE_H, c["cover_soft"])
        elif decor == "seal":
            _rect(s, 0, 0, SLIDE_W, 0.06, c["cover_bg"])
            _rect(s, 12.15, 0.5, 0.45, 0.45, c["accent"])
        elif decor != "editorial":
            _rect(s, 0, 0, SLIDE_W, 0.08, c["accent"])

        text_left = 0.72 if decor != "bars" else 0.88
        if decor == "editorial":
            _textbox(s, 0.72, 0.43, 7.0, 0.3, kicker, f_body, 10, c["page_muted"])
            _textbox(s, 10.2, 0.43, 2.4, 0.3, f"{idx + 1:02d} / {total:02d}", f_body, 10, c["page_muted"],
                     align=PP_ALIGN.RIGHT)
            _rect(s, 0.72, 0.78, 11.89, 0.014, c.get("hairline", "D8D0C2"))
            h_size = 34 if len(heading) <= 18 else (28 if len(heading) <= 28 else 23)
            _textbox(s, 0.72, 0.9, 11.8, 0.8, heading, f_head, h_size, c["page_ink"], bold=True)
            _rect(s, 0.72, 1.64, 1.15, 0.05, c["accent"])
        else:
            _textbox(s, text_left, 0.45, 7.0, 0.3, kicker, f_body, 10, c["accent"], bold=True)
            h_size = 27 if len(heading) <= 20 else (24 if len(heading) <= 30 else 21)
            _textbox(s, text_left - 0.02, 0.8, 11.9, 0.85, heading, f_head, h_size, c["page_ink"], bold=True)
            _rect(s, text_left, 1.68, 1.15, 0.05, c["accent"])

        if layout == "image_left" and has_img:
            img_box = (0.85, 1.85, 5.2, 4.95)
            body_left, body_w = 6.5, 6.1
        elif has_img:
            img_box = (7.45, 1.85, 5.2, 4.95)
            body_left, body_w = text_left, 6.45
        else:
            img_box = None
            body_left, body_w = text_left, 11.6

        box = s.shapes.add_textbox(Inches(body_left), Inches(1.98), Inches(body_w), Inches(4.7))
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.margin_left = 0; tf.margin_right = 0; tf.margin_top = 0; tf.margin_bottom = 0
        b_size = (18 if img_box else 21) if decor == "editorial" else (16.5 if img_box else 19)
        for bi, b in enumerate(bullets):
            p = tf.paragraphs[0] if bi == 0 else tf.add_paragraph()
            p.space_after = Pt(18 if decor == "editorial" and not img_box else (13 if img_box else 16))
            p.line_spacing = 1.36 if decor == "editorial" else 1.32
            r = p.add_run()
            r.text = ("—  " if decor == "editorial" else "•  ") + b
            _set_font(r, f_body, b_size, c["page_ink"])

        if img_box:
            try:
                with Image.open(img_path) as im:
                    iw, ih = im.size
                bx, by, bw, bh = img_box
                scale = min(bw / iw, bh / ih)
                pw, ph = iw * scale, ih * scale
                px = bx + (bw - pw) / 2
                py = by + (bh - ph) / 2
                s.shapes.add_picture(str(img_path), Inches(px), Inches(py), Inches(pw), Inches(ph))
            except Exception:
                _textbox(s, 7.6, 3.6, 4.8, 0.6, "[配图缺失]", f_body, 12, c["page_muted"])

        if decor == "editorial":
            _rect(s, 0.72, 6.78, 11.89, 0.014, c.get("hairline", "D8D0C2"))
        _textbox(s, text_left, 6.95, 9.0, 0.3, footer, f_body, 9, c["page_muted"])
        if decor != "editorial":
            _textbox(s, 11.2, 6.95, 1.45, 0.3, f"{idx + 1:02d} / {total:02d}", f_body, 9, c["page_muted"], align=PP_ALIGN.RIGHT)

        try:
            s.notes_slide.notes_text_frame.text = f"配图提示词：{slide_data.get('image_prompt', '') or '（无）'}"
        except Exception:
            pass

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    return str(out_path)
