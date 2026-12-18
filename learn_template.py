# -*- coding: utf-8 -*-
"""Extract a light brand kit (theme colors + fonts) from a reference PPTX into templates/<name>.json.

Usage:
  python learn_template.py path/to/brand.pptx --name my-brand
This is a pragmatic "template DNA" v1: it reads the Office theme colors/fonts from the PPTX
and maps them onto this pipeline's layout tokens. It does NOT copy slide layouts or images.
"""
import argparse
import colorsys
import json
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

HERE = Path(__file__).resolve().parent
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


def _hex_to_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4))


def _rgb_to_hex(rgb):
    return "".join(f"{max(0, min(255, int(round(c * 255)))):02X}" for c in rgb)


def _blend(a, b, t):
    ca, cb = _hex_to_rgb(a), _hex_to_rgb(b)
    return _rgb_to_hex(tuple(ca[i] * (1 - t) + cb[i] * t for i in range(3)))


def _lighten(h, t):
    r, g, b = _hex_to_rgb(h)
    hh, ll, ss = colorsys.rgb_to_hls(r, g, b)
    ll = ll + (1 - ll) * t
    return _rgb_to_hex(colorsys.hls_to_rgb(hh, ll, ss))


def _read_theme(zf):
    names = [n for n in zf.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n)]
    if not names:
        raise ValueError("PPTX 里没有 theme 文件")
    root = ET.fromstring(zf.read(sorted(names)[0]))
    colors = {}
    clr = root.find(f".//{A}clrScheme")
    if clr is not None:
        for child in clr:
            tag = child.tag.split("}")[-1]
            srgb = child.find(f"{A}srgbClr")
            sysclr = child.find(f"{A}sysClr")
            val = None
            if srgb is not None:
                val = srgb.get("val")
            elif sysclr is not None:
                val = sysclr.get("lastClr")
            if val:
                colors[tag] = val.upper()
    fonts = {}
    fs = root.find(f".//{A}fontScheme")
    if fs is not None:
        for kind in ("majorFont", "minorFont"):
            node = fs.find(f"{A}{kind}")
            if node is None:
                continue
            face = ""
            for path in (f"{A}ea", f"{A}latin"):
                el = node.find(path)
                if el is not None and el.get("typeface"):
                    face = el.get("typeface")
                    break
            if not face or face.startswith("+"):
                face = "Microsoft YaHei"
            fonts["heading" if kind == "majorFont" else "body"] = face
    return colors, fonts


def _lum(h):
    r, g, b = _hex_to_rgb(h)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _sat(h):
    r, g, b = _hex_to_rgb(h)
    mx, mn = max(r, g, b), min(r, g, b)
    return 0.0 if mx == 0 else (mx - mn) / mx


def _analyze_slides(pptx_path):
    """Look at actual shape fills / text colors / fonts, because real decks often override theme colors."""
    from collections import Counter
    from pptx import Presentation
    prs = Presentation(str(pptx_path))
    sw, sh = prs.slide_width, prs.slide_height
    cover_counts, fills, texts, font_counts = Counter(), Counter(), Counter(), Counter()

    def collect_fill(shape, full_slide=False):
        try:
            if shape.fill.type == 1:  # MSO_FILL.SOLID
                h = str(shape.fill.fore_color.rgb).upper()
                if full_slide:
                    cover_counts[h] += 1
                else:
                    fills[h] += 1
        except Exception:
            pass

    for slide in prs.slides:
        try:
            if slide.background.fill.type == 1:
                cover_counts[str(slide.background.fill.fore_color.rgb).upper()] += 1
        except Exception:
            pass
        for shape in slide.shapes:
            try:
                full = shape.width >= sw * 0.85 and shape.height >= sh * 0.85
            except Exception:
                full = False
            collect_fill(shape, full)
            if getattr(shape, "has_text_frame", False):
                for p in shape.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.name:
                            font_counts[r.font.name] += 1
                        try:
                            c = r.font.color
                            if c is not None and c.type is not None:
                                texts[str(c.rgb).upper()] += 1
                        except Exception:
                            pass
    return {"cover": cover_counts, "fills": fills, "texts": texts, "fonts": font_counts}


def learn(pptx_path, name=None, out_path=None):
    pptx_path = Path(pptx_path)
    with zipfile.ZipFile(pptx_path) as zf:
        colors, fonts = _read_theme(zf)
    accent = colors.get("accent1") or colors.get("dk2") or "2BB3E8"
    page_bg = colors.get("lt1") or "FFFFFF"
    page_ink = colors.get("dk2") or colors.get("dk1") or "142B3F"
    cover_bg = colors.get("dk2") or colors.get("dk1") or "0B2239"
    try:
        a = _analyze_slides(pptx_path)
        all_colors = a["fills"] + a["texts"] + a["cover"]
        # page bg: most common light fill / background
        light = [c for c in all_colors if _lum(c) > 0.78]
        if light:
            page_bg = max(light, key=lambda c: all_colors[c])
        # ink: most common dark text color
        dark_text = [c for c in a["texts"] if _lum(c) < 0.42]
        if dark_text:
            page_ink = max(dark_text, key=lambda c: a["texts"][c])
        # cover bg: most common dark full-slide fill / background
        dark_cover = [c for c in a["cover"] if _lum(c) < 0.45]
        if dark_cover:
            cover_bg = max(dark_cover, key=lambda c: a["cover"][c])
        # accent: most common saturated non-background color
        accent_pool = [c for c in all_colors if _sat(c) > 0.28 and 0.15 < _lum(c) < 0.88
                       and c not in (page_bg, page_ink, cover_bg)]
        if accent_pool:
            accent = max(accent_pool, key=lambda c: all_colors[c])
        if a["fonts"]:
            top_fonts = [f for f, _ in a["fonts"].most_common(4)]
            heading_font = top_fonts[0]
            body_font = next((f for f in top_fonts if f != heading_font), heading_font)
            fonts = {"heading": heading_font, "body": body_font}
    except Exception:
        pass
    cover_ink = colors.get("lt1") or colors.get("lt2") or "FFFFFF"
    cover_soft = _blend(cover_bg, accent, 0.22)
    cover_deep = _blend(cover_bg, "000000", 0.25)
    cover_sub = _lighten(cover_bg, 0.62)
    cover_foot = _blend(cover_sub, cover_bg, 0.35)
    page_muted = _blend(page_ink, page_bg, 0.45)
    hairline = _blend(page_bg, page_ink, 0.10)
    tpl = {
        "name": name or f"学习自 {pptx_path.stem}",
        "description": f"从 {pptx_path.name} 的 Office 主题提取的配色与字体（仅颜色/字体，不含版式与图片）",
        "colors": {
            "cover_bg": cover_bg, "cover_soft": cover_soft, "cover_deep": cover_deep,
            "cover_ink": cover_ink, "cover_sub": cover_sub, "cover_foot": cover_foot,
            "page_bg": page_bg, "page_ink": page_ink, "page_muted": page_muted,
            "accent": accent, "hairline": hairline,
        },
        "fonts": fonts,
        "decor": "bars",
        "kicker": "LOCAL AI DECK · DRAFT",
        "footer": "AI 生成草稿 · 数字、日期、专名请人工核对",
        "source_pptx": pptx_path.name,
    }
    out = Path(out_path) if out_path else HERE / "templates" / (re.sub(r"[^a-zA-Z0-9\u4e00-\u9fff_-]", "-", (name or pptx_path.stem)) + ".json")
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(tpl, ensure_ascii=False, indent=2), encoding="utf-8")
    return tpl, out


if __name__ == "__main__":
    try:
        import sys
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--name", default="")
    ap.add_argument("--out", default="")
    args = ap.parse_args()
    tpl, out = learn(args.pptx, args.name or None, args.out or None)
    print(f"已生成模板：{out}")
    print(json.dumps({"name": tpl["name"], "colors": tpl["colors"], "fonts": tpl["fonts"]}, ensure_ascii=False, indent=2))
