#!/usr/bin/env python3
"""
Genera anteprime PNG per ogni slide del PPT usando python-pptx + Pillow.
Poiché LibreOffice non è disponibile, le anteprime vengono costruite
direttamente da python-pptx leggendo forme, colori e testi di ogni slide.
"""

import os
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE

PPTX_PATH = "/home/user/Super-emili/Educazione_Finanziaria_Lavoro_Educazione_Civica.pptx"
OUT_DIR   = "/home/user/Super-emili/preview_slides"
IMG_W, IMG_H = 1920, 1080   # pixel output (16:9)

os.makedirs(OUT_DIR, exist_ok=True)

def emu_to_px(emu, total_emu, total_px):
    return int(emu / total_emu * total_px)

def rgb_from_color(color):
    try:
        r = color.rgb
        return (r[0], r[1], r[2])
    except Exception:
        return None

def blend_color(c, alpha=0.15, bg=(255, 253, 248)):
    return tuple(int(c[i] * (1-alpha) + bg[i] * alpha) for i in range(3))

def draw_slide_preview(slide, prs, img_w, img_h):
    sw = prs.slide_width
    sh = prs.slide_height

    img = Image.new("RGB", (img_w, img_h), (255, 253, 248))
    draw = ImageDraw.Draw(img)

    # Sfondo slide
    bg = slide.background
    try:
        bg_color = bg.fill.fore_color.rgb
        draw.rectangle([0, 0, img_w - 1, img_h - 1],
                       fill=(bg_color[0], bg_color[1], bg_color[2]))
    except Exception:
        pass

    def ex(emu): return max(0, min(img_w - 1, emu_to_px(emu, sw, img_w)))
    def ey(emu): return max(0, min(img_h - 1, emu_to_px(emu, sh, img_h)))

    for shape in slide.shapes:
        x1 = ex(shape.left)   if shape.left  is not None else 0
        y1 = ey(shape.top)    if shape.top   is not None else 0
        x2 = ex(shape.left + shape.width)  if (shape.left and shape.width)  else img_w
        y2 = ey(shape.top  + shape.height) if (shape.top  and shape.height) else img_h

        # Rettangoli / forme
        try:
            fill = shape.fill
            if fill.type is not None:
                fc = fill.fore_color.rgb
                fill_tuple = (fc[0], fc[1], fc[2])
                draw.rectangle([x1, y1, x2, y2], fill=fill_tuple)
        except Exception:
            pass

        # Bordi
        try:
            line = shape.line
            if line.color and line.color.type is not None:
                lc = line.color.rgb
                draw.rectangle([x1, y1, x2, y2],
                               outline=(lc[0], lc[1], lc[2]), width=2)
        except Exception:
            pass

        # Testi
        if shape.has_text_frame:
            try:
                font_size_sum = 0
                runs_count = 0
                bold = False
                text_color = (50, 50, 50)
                full_text = shape.text_frame.text.strip()
                if not full_text:
                    continue

                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if run.font.size:
                            font_size_sum += run.font.size
                            runs_count += 1
                        if run.font.bold:
                            bold = True
                        try:
                            tc = run.font.color.rgb
                            text_color = (tc[0], tc[1], tc[2])
                        except Exception:
                            pass

                avg_pt = (font_size_sum / runs_count / 12700) if runs_count else 12
                px_size = max(8, int(avg_pt * img_h / 540))

                try:
                    font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
                                             if bold else
                                             "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                                             px_size)
                except Exception:
                    font = ImageFont.load_default()

                text_x = x1 + 4
                text_y = y1 + 4
                lines = full_text[:120].split("\n")
                for line in lines[:3]:
                    line = line.strip()
                    if not line:
                        continue
                    # Clip text to box width
                    while font.getlength(line) > (x2 - x1 - 8) and len(line) > 4:
                        line = line[:-1]
                    if text_y + px_size < y2 - 2:
                        draw.text((text_x, text_y), line, font=font, fill=text_color)
                    text_y += px_size + 2
            except Exception:
                pass

    return img


def main():
    prs = Presentation(PPTX_PATH)
    n = len(prs.slides)
    print(f"Generazione {n} anteprime PNG...")

    for i, slide in enumerate(prs.slides, 1):
        img = draw_slide_preview(slide, prs, IMG_W, IMG_H)
        out_path = os.path.join(OUT_DIR, f"slide_{i:02d}.png")
        img.save(out_path, "PNG", optimize=True)
        print(f"  ✓ {out_path}")

    print(f"\n✅ Anteprime salvate in: {OUT_DIR}/")


if __name__ == "__main__":
    main()
