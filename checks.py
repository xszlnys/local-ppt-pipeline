# -*- coding: utf-8 -*-
"""Deterministic layout / text checks for a generated PPTX."""
import math
import re

from pptx import Presentation
from pptx.util import Emu

EMU = 914400.0
BANNED = ["此外", "然而", "值得注意的是", "综上所述", "总而言之", "赋能", "底层逻辑", "闭环", "抓手", "维度", "路径", "让我们", "——"]


def _in(v):
    return v / EMU if v is not None else 0.0


def _overlap(a, b):
    ax1, ay1, ax2, ay2 = a
    bx1, by1, bx2, by2 = b
    ix1, iy1 = max(ax1, bx1), max(ay1, by1)
    ix2, iy2 = min(ax2, bx2), min(ay2, by2)
    if ix2 <= ix1 or iy2 <= iy1:
        return 0.0
    inter = (ix2 - ix1) * (iy2 - iy1)
    amin = max(1e-9, min((ax2 - ax1) * (ay2 - ay1), (bx2 - bx1) * (by2 - by1)))
    return inter / amin


def _text_fit(shape):
    """Rough text-fit estimate for a text box. Returns (needed_in, available_in)."""
    tf = shape.text_frame
    width = _in(shape.width)
    height = _in(shape.height)
    if width <= 0:
        return 0.0, height
    total = 0.0
    for p in tf.paragraphs:
        text = "".join(r.text for r in p.runs).strip()
        if not text:
            continue
        sizes = [r.font.size.pt for r in p.runs if r.font.size is not None]
        size = max(sizes) if sizes else 16.0
        # approx character width in inches: CJK ~ font size, latin ~ 0.55
        cjk = sum(1 for ch in text if ord(ch) > 0x2E80)
        other = len(text) - cjk
        text_w = (cjk * size + other * size * 0.55) / 72.0
        lines = max(1, math.ceil(text_w / max(0.1, width)))
        spacing = p.line_spacing if isinstance(p.line_spacing, float) else 1.25
        total += lines * size * spacing / 72.0
        if p.space_after is not None:
            total += p.space_after.pt / 72.0
    return total, height


def check_pptx(path):
    prs = Presentation(str(path))
    sw, sh = _in(prs.slide_width), _in(prs.slide_height)
    issues = []

    def add(slide_no, severity, code, msg):
        issues.append({"slide": slide_no, "severity": severity, "code": code, "message": msg})

    for si, slide in enumerate(prs.slides, start=1):
        shapes = list(slide.shapes)
        text_boxes = []
        pics = []
        for shp in shapes:
            try:
                l, t = _in(shp.left), _in(shp.top)
                w, h = _in(shp.width), _in(shp.height)
            except Exception:
                continue
            r, b = l + w, t + h
            if l < -0.02 or t < -0.02 or r > sw + 0.02 or b > sh + 0.02:
                # decorative ovals on cover may intentionally bleed; only flag text/pictures
                if shp.shape_type == 13 or getattr(shp, "has_text_frame", False) and shp.text_frame.text.strip():
                    add(si, "error", "out_of_bounds", f"元素越出页面：{shp.name} ({l:.2f},{t:.2f})-({r:.2f},{b:.2f})")
            if shp.shape_type == 13:
                pics.append((l, t, r, b, shp))
            if getattr(shp, "has_text_frame", False) and shp.text_frame.text.strip():
                text_boxes.append((l, t, r, b, shp))

        # text vs image overlap
        for tb in text_boxes:
            for pic in pics:
                ov = _overlap(tb[:4], pic[:4])
                if ov > 0.02:
                    add(si, "error", "text_image_overlap", f"文字与图片重叠 {ov*100:.0f}%：{tb[4].text_frame.text.strip()[:24]}")

        # text fit + fonts + length + banned words (body boxes only)
        for l, t, r, b, shp in text_boxes:
            txt = shp.text_frame.text.strip()
            for phrase in BANNED:
                if phrase in txt:
                    add(si, "warn", "banned_phrase", f"命中禁用词「{phrase}」：{txt[:30]}")
            if re.search(r"[？?]\s*$", txt):
                add(si, "warn", "rhetorical_question", f"疑似反问句：{txt[:30]}")
            body = (b - t) > 0.9 and t > 1.5
            if body:
                needed, avail = _text_fit(shp)
                if needed > avail * 1.02:
                    add(si, "warn", "text_overflow_risk", f"文字可能溢出：需要约 {needed:.2f}in，框高 {avail:.2f}in（{txt[:20]}…）")
                sizes = [run.font.size.pt for p in shp.text_frame.paragraphs for run in p.runs if run.font.size is not None]
                if sizes and min(sizes) < 12:
                    add(si, "error", "font_too_small", f"正文字号过小：{min(sizes):.1f}pt")
                long_bullets = [p.text for p in shp.text_frame.paragraphs if len(p.text.strip("• ")) > 30]
                if len(long_bullets) > 0:
                    add(si, "warn", "long_bullet", f"有 {len(long_bullets)} 条要点超过 30 字：{long_bullets[0][:24]}…")

    errors = [i for i in issues if i["severity"] == "error"]
    warns = [i for i in issues if i["severity"] == "warn"]
    return {
        "ok": len(errors) == 0,
        "slide_count": len(prs.slides),
        "errors": len(errors),
        "warnings": len(warns),
        "issues": issues,
    }
