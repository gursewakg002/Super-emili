#!/usr/bin/env python3
"""
Crea il PowerPoint: Educazione Finanziaria e Lavoro - Educazione Civica
Quinta Superiore

Libreria: python-pptx
Griglia fissa: margini 0.6" tutti i lati, zona titolo 0-1.3",
contenuto 1.4-6.4", footer 6.5-7.5"
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from lxml import etree
import copy

# ── Palette ──────────────────────────────────────────────────────────────────
C_DARK_BLUE   = RGBColor(0x0F, 0x1F, 0x3D)
C_BEIGE       = RGBColor(0xF5, 0xEF, 0xE6)
C_GOLD        = RGBColor(0xC9, 0xA4, 0x5C)
C_GRAY        = RGBColor(0x33, 0x33, 0x33)
C_WARM_WHITE  = RGBColor(0xFF, 0xFD, 0xF8)
C_WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
C_LIGHT_BLUE  = RGBColor(0x1A, 0x3A, 0x6B)
C_GOLD_LIGHT  = RGBColor(0xE8, 0xD5, 0xA3)
C_BOX_BG      = RGBColor(0xEC, 0xE8, 0xE0)

# ── Dimensioni slide 16:9 ────────────────────────────────────────────────────
SW = Inches(13.33)
SH = Inches(7.5)

# ── Margini fissi ────────────────────────────────────────────────────────────
ML = Inches(0.65)   # left
MR = Inches(0.65)   # right
MT = Inches(0.4)    # top
CW = Inches(12.03)  # content width = 13.33 - 2*0.65

# ── Zone fisse ───────────────────────────────────────────────────────────────
TITLE_Y      = Inches(0.35)
TITLE_H      = Inches(0.85)
SUBTITLE_Y   = Inches(1.22)
SUBTITLE_H   = Inches(0.45)
CONTENT_Y    = Inches(1.70)
CONTENT_H    = Inches(4.85)   # fino a 6.55"
FOOTER_Y     = Inches(6.75)
FOOTER_H     = Inches(0.45)

GOLD_LINE_Y  = Inches(1.15)   # separatore sotto titolo


# ─────────────────────────────────────────────────────────────────────────────
# Helpers di base
# ─────────────────────────────────────────────────────────────────────────────

def hex_to_rgb(c: RGBColor):
    return c

def set_bg(slide, color: RGBColor):
    """Imposta il colore di sfondo della slide."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill_color=None, line_color=None, line_width=Pt(0)):
    """Aggiunge un rettangolo colorato."""
    shape = slide.shapes.add_shape(1, x, y, w, h)  # MSO_SHAPE_TYPE.RECTANGLE
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = line_width
    else:
        shape.line.fill.background()
    return shape


def add_textbox(slide, text, x, y, w, h,
                font_name="Calibri", font_size=Pt(14),
                bold=False, italic=False,
                color=C_GRAY, align=PP_ALIGN.LEFT,
                wrap=True, line_spacing=None):
    """Aggiunge una text box con testo semplice."""
    txBox = slide.shapes.add_textbox(x, y, w, h)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = font_size
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    if line_spacing:
        from pptx.util import Pt as Pt2
        p.line_spacing = line_spacing
    return txBox


def add_bullet_box(slide, bullets, x, y, w, h,
                   font_name="Calibri", font_size=Pt(15),
                   color=C_GRAY, bullet_char="•",
                   line_spacing=Pt(6), bold_first=False):
    """
    Aggiunge una text box con lista puntata.
    bullets: lista di stringhe
    """
    txBox = slide.shapes.add_textbox(x, y, w, h)
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT

        run = p.add_run()
        run.text = f"{bullet_char}  {bullet}"
        run.font.name = font_name
        run.font.size = font_size
        run.font.color.rgb = color
        if bold_first and i == 0:
            run.font.bold = True

        if line_spacing:
            from pptx.oxml.ns import qn
            pPr = p._pPr
            if pPr is None:
                pPr = p._p.get_or_add_pPr()
            spcAft = etree.SubElement(pPr, qn('a:spcAft'))
            spcPts = etree.SubElement(spcAft, qn('a:spcPts'))
            spcPts.set('val', str(int(line_spacing.pt * 100)))

    return txBox


def add_title_band(slide, title_text, subtitle_text=None,
                   bg_dark=True, title_size=Pt(32), sub_size=Pt(16)):
    """
    Banda titolo standard:
    - Rettangolo blu scuro dall'alto
    - Titolo bianco
    - Linea oro
    - Eventuale sottotitolo
    """
    # Banda colorata
    band_h = Inches(1.15) if not subtitle_text else Inches(1.55)
    add_rect(slide, 0, 0, SW, band_h, fill_color=C_DARK_BLUE)

    # Titolo
    t = add_textbox(slide, title_text, ML, Inches(0.18), CW, Inches(0.8),
                    font_name="Calibri Light", font_size=title_size,
                    bold=True, color=C_WHITE, align=PP_ALIGN.LEFT)

    # Linea oro
    line = add_rect(slide, ML, Inches(1.05), Inches(2.5), Inches(0.035),
                    fill_color=C_GOLD)

    if subtitle_text:
        add_textbox(slide, subtitle_text, ML, Inches(1.12), CW, Inches(0.38),
                    font_name="Calibri", font_size=sub_size,
                    color=C_GOLD_LIGHT, align=PP_ALIGN.LEFT)


def add_footer(slide, num, total=12):
    """Footer discreto: testo sinistro + numero slide destro."""
    add_textbox(slide, "Educazione Civica  |  Quinta Superiore",
                ML, FOOTER_Y, Inches(7), FOOTER_H,
                font_name="Calibri", font_size=Pt(9),
                color=C_GOLD, align=PP_ALIGN.LEFT)
    add_textbox(slide, f"{num} / {total}",
                Inches(11.5), FOOTER_Y, Inches(1.2), FOOTER_H,
                font_name="Calibri", font_size=Pt(9),
                color=C_GOLD, align=PP_ALIGN.RIGHT)
    # Linea separatrice footer
    add_rect(slide, ML, Inches(6.68), CW, Inches(0.02), fill_color=C_GOLD)


def add_info_card(slide, title, bullets, x, y, w, h,
                  bg=C_BEIGE, title_color=C_DARK_BLUE,
                  bullet_color=C_GRAY, title_size=Pt(14), bullet_size=Pt(12.5)):
    """Card con titolo e bullet list su sfondo colorato."""
    add_rect(slide, x, y, w, h, fill_color=bg, line_color=C_GOLD, line_width=Pt(0.75))
    # Titolo card
    add_textbox(slide, title, x + Inches(0.18), y + Inches(0.12),
                w - Inches(0.36), Inches(0.35),
                font_name="Calibri Light", font_size=title_size,
                bold=True, color=title_color, align=PP_ALIGN.LEFT)
    # Bullets
    add_bullet_box(slide, bullets,
                   x + Inches(0.18), y + Inches(0.45),
                   w - Inches(0.36), h - Inches(0.6),
                   font_size=bullet_size, color=bullet_color,
                   line_spacing=Pt(4))


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 1 — Copertina
# ─────────────────────────────────────────────────────────────────────────────
def slide_01(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, C_DARK_BLUE)

    # Rettangolo decorativo laterale sinistro (barra dorata)
    add_rect(slide, 0, 0, Inches(0.22), SH, fill_color=C_GOLD)

    # Rettangolo decorativo in basso
    add_rect(slide, 0, Inches(6.55), SW, Inches(0.95), fill_color=C_LIGHT_BLUE)

    # Rettangolo beige centrale
    add_rect(slide, Inches(0.6), Inches(1.6), Inches(9.2), Inches(3.8),
             fill_color=RGBColor(0x14, 0x2A, 0x52))

    # Linea oro decorativa
    add_rect(slide, Inches(0.6), Inches(1.55), Inches(3.5), Inches(0.045),
             fill_color=C_GOLD)

    # Titolo principale
    add_textbox(slide, "Educazione finanziaria\ne lavoro",
                Inches(0.85), Inches(1.7), Inches(8.8), Inches(2.0),
                font_name="Calibri Light", font_size=Pt(46),
                bold=True, color=C_WHITE, align=PP_ALIGN.LEFT)

    # Sottotitolo
    add_textbox(slide, "Una prospettiva interdisciplinare per la cittadinanza consapevole",
                Inches(0.85), Inches(3.65), Inches(8.8), Inches(0.55),
                font_name="Calibri", font_size=Pt(17),
                color=C_GOLD_LIGHT, align=PP_ALIGN.LEFT)

    # Frase d'impatto (box beige)
    add_rect(slide, Inches(0.6), Inches(4.35), Inches(9.2), Inches(0.75),
             fill_color=RGBColor(0x0A, 0x18, 0x30))
    add_textbox(slide,
                "\" Capire il denaro e il lavoro significa imparare a scegliere il proprio futuro. \"",
                Inches(0.85), Inches(4.42), Inches(8.8), Inches(0.6),
                font_name="Calibri", font_size=Pt(13),
                italic=True, color=C_GOLD, align=PP_ALIGN.LEFT)

    # Footer
    add_textbox(slide, "Educazione Civica  |  Quinta Superiore",
                Inches(0.85), Inches(6.65), Inches(9), Inches(0.4),
                font_name="Calibri", font_size=Pt(10),
                color=C_GOLD, align=PP_ALIGN.LEFT)
    add_textbox(slide, "1 / 12",
                Inches(11.5), Inches(6.65), Inches(1.2), Inches(0.4),
                font_name="Calibri", font_size=Pt(10),
                color=C_GOLD, align=PP_ALIGN.RIGHT)

    # Pannello decorativo destra (icone stilizzate)
    add_rect(slide, Inches(10.2), Inches(0.8), Inches(2.85), Inches(5.5),
             fill_color=C_LIGHT_BLUE)
    icons = ["€", "⚖", "📋", "🎓", "★"]
    icon_labels = ["Economia", "Diritti", "Contratto", "Istruzione", "Futuro"]
    for i, (ic, lb) in enumerate(zip(icons, icon_labels)):
        iy = Inches(0.95) + Inches(i * 1.0)
        add_textbox(slide, ic, Inches(10.5), iy, Inches(0.6), Inches(0.6),
                    font_size=Pt(22), color=C_GOLD, align=PP_ALIGN.CENTER)
        add_textbox(slide, lb, Inches(11.1), iy + Inches(0.05), Inches(1.7), Inches(0.45),
                    font_size=Pt(11), color=C_GOLD_LIGHT, align=PP_ALIGN.LEFT)

    return slide


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 2 — Perché questo tema è importante
# ─────────────────────────────────────────────────────────────────────────────
def slide_02(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, C_WARM_WHITE)
    add_title_band(slide,
                   "Perché questo tema è importante",
                   subtitle_text="L'educazione finanziaria oltre il denaro",
                   title_size=Pt(30))

    # Intro
    add_textbox(slide,
                "L'educazione finanziaria non riguarda solo i soldi: sviluppa la capacità "
                "di prendere decisioni consapevoli in ogni ambito della vita.",
                ML, Inches(1.75), CW, Inches(0.55),
                font_size=Pt(13.5), color=C_GRAY, align=PP_ALIGN.LEFT)

    # 4 card 2x2
    cards = [
        ("Gestione personale",
         ["Gestire entrate, spese e risparmi", "Pianificare obiettivi a breve e lungo termine"]),
        ("Conoscenza legale",
         ["Comprendere contratti, stipendi e tasse", "Riconoscere clausole e obblighi contrattuali"]),
        ("Difesa e sicurezza",
         ["Difendersi da debiti e finanziamenti rischiosi", "Riconoscere truffe online e schemi fraudolenti"]),
        ("Cittadinanza attiva",
         ["Partecipare in modo responsabile alla società", "Contribuire al benessere collettivo"]),
    ]
    cw = Inches(5.7)
    ch = Inches(1.95)
    gap = Inches(0.3)
    xs = [ML, ML + cw + gap]
    ys = [Inches(2.45), Inches(4.52)]

    for idx, (ctitle, cbullets) in enumerate(cards):
        cx = xs[idx % 2]
        cy = ys[idx // 2]
        add_info_card(slide, ctitle, cbullets, cx, cy, cw, ch,
                      bg=C_BEIGE, title_color=C_DARK_BLUE,
                      title_size=Pt(13.5), bullet_size=Pt(12))

    add_footer(slide, 2)
    return slide


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 3 — Educazione civica come filo conduttore
# ─────────────────────────────────────────────────────────────────────────────
def slide_03(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, C_WARM_WHITE)
    add_title_band(slide,
                   "Educazione civica come filo conduttore",
                   subtitle_text="I quattro nuclei tematici",
                   title_size=Pt(29))

    # 4 pillole orizzontali
    pillars = [
        ("Costituzione e diritti",  "Conoscere i diritti fondamentali del cittadino e del lavoratore"),
        ("Cittadinanza economica",  "Comprendere il funzionamento dell'economia personale e collettiva"),
        ("Legalità e responsabilità", "Rispettare le regole e agire in modo etico e responsabile"),
        ("Sostenibilità e futuro",  "Orientarsi verso lavori, scelte e stili di vita sostenibili"),
    ]
    ph = Inches(0.88)
    py_start = Inches(1.72)
    gap = Inches(0.12)
    for i, (ptitle, pdesc) in enumerate(pillars):
        py = py_start + i * (ph + gap)
        # Sfondo pillola
        add_rect(slide, ML, py, CW, ph, fill_color=C_BEIGE,
                 line_color=C_GOLD, line_width=Pt(0.6))
        # Numero cerchio dorato
        add_rect(slide, ML + Inches(0.1), py + Inches(0.18),
                 Inches(0.5), Inches(0.5), fill_color=C_GOLD)
        add_textbox(slide, str(i + 1),
                    ML + Inches(0.1), py + Inches(0.16),
                    Inches(0.5), Inches(0.5),
                    font_size=Pt(16), bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER)
        # Titolo pillola
        add_textbox(slide, ptitle,
                    ML + Inches(0.75), py + Inches(0.08),
                    Inches(4.2), Inches(0.38),
                    font_name="Calibri Light", font_size=Pt(14),
                    bold=True, color=C_DARK_BLUE, align=PP_ALIGN.LEFT)
        # Descrizione
        add_textbox(slide, pdesc,
                    ML + Inches(0.75), py + Inches(0.44),
                    Inches(11.0), Inches(0.36),
                    font_size=Pt(12.5), color=C_GRAY, align=PP_ALIGN.LEFT)

    # Box citazione in basso
    add_rect(slide, ML, Inches(5.65), CW, Inches(0.72),
             fill_color=C_DARK_BLUE)
    add_textbox(slide,
                "\" Un cittadino informato è più libero, più responsabile e meno manipolabile. \"",
                ML + Inches(0.3), Inches(5.72), CW - Inches(0.6), Inches(0.58),
                font_size=Pt(14), italic=True, bold=True,
                color=C_GOLD, align=PP_ALIGN.CENTER)

    add_footer(slide, 3)
    return slide


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 4 — Il lavoro nella Costituzione italiana
# ─────────────────────────────────────────────────────────────────────────────
def slide_04(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, C_WARM_WHITE)
    add_title_band(slide,
                   "Il lavoro nella Costituzione italiana",
                   subtitle_text="I principi fondamentali: artt. 1, 4, 36, 37, 38",
                   title_size=Pt(28))

    articles = [
        ("Art. 1",  "L'Italia è una Repubblica democratica, fondata sul lavoro."),
        ("Art. 4",  "Ogni cittadino ha diritto al lavoro e il dovere di contribuire al progresso della società."),
        ("Art. 36", "Il lavoratore ha diritto a una retribuzione proporzionata e sufficiente."),
        ("Art. 37", "Tutela del lavoro femminile e minorile: parità di condizioni e protezione."),
        ("Art. 38", "I lavoratori hanno diritto all'assistenza sociale e alla previdenza."),
    ]

    aw = Inches(11.6)
    ah = Inches(0.82)
    ay_start = Inches(1.72)
    gap = Inches(0.11)

    for i, (art, desc) in enumerate(articles):
        ay = ay_start + i * (ah + gap)
        bg = C_BEIGE if i % 2 == 0 else C_WARM_WHITE
        add_rect(slide, ML, ay, aw, ah, fill_color=bg,
                 line_color=C_GOLD, line_width=Pt(0.5))
        # Badge articolo
        add_rect(slide, ML, ay, Inches(1.3), ah, fill_color=C_DARK_BLUE)
        add_textbox(slide, art,
                    ML, ay + Inches(0.22),
                    Inches(1.3), Inches(0.38),
                    font_size=Pt(14), bold=True,
                    color=C_GOLD, align=PP_ALIGN.CENTER)
        # Testo articolo
        add_textbox(slide, desc,
                    ML + Inches(1.45), ay + Inches(0.15),
                    aw - Inches(1.55), Inches(0.52),
                    font_size=Pt(13), color=C_GRAY, align=PP_ALIGN.LEFT)

    # Nota finale
    add_textbox(slide,
                "Il lavoro è fonte di reddito, ma anche di dignità, partecipazione e realizzazione personale.",
                ML, Inches(6.25), CW, Inches(0.35),
                font_size=Pt(12), italic=True,
                color=C_DARK_BLUE, align=PP_ALIGN.CENTER)

    add_footer(slide, 4)
    return slide


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 5 — Diritti e doveri del lavoratore
# ─────────────────────────────────────────────────────────────────────────────
def slide_05(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, C_WARM_WHITE)
    add_title_band(slide,
                   "Diritti e doveri del lavoratore",
                   subtitle_text="Due facce della stessa medaglia",
                   title_size=Pt(30))

    col_w = Inches(5.6)
    col_h = Inches(4.65)
    col1_x = ML
    col2_x = ML + col_w + Inches(0.43)
    col_y = Inches(1.75)

    # Colonna sinistra — DIRITTI
    add_rect(slide, col1_x, col_y, col_w, col_h,
             fill_color=RGBColor(0x0F, 0x1F, 0x3D))
    add_textbox(slide, "DIRITTI", col1_x, col_y + Inches(0.12), col_w, Inches(0.45),
                font_name="Calibri Light", font_size=Pt(18),
                bold=True, color=C_GOLD, align=PP_ALIGN.CENTER)
    add_rect(slide, col1_x + Inches(0.3), col_y + Inches(0.57),
             col_w - Inches(0.6), Inches(0.03), fill_color=C_GOLD)

    diritti = [
        "Retribuzione equa e proporzionata",
        "Sicurezza e salute sul lavoro",
        "Ferie, riposo e congedi",
        "Contratto scritto e chiaro",
        "Tutela da discriminazioni e sfruttamento",
    ]
    add_bullet_box(slide, diritti,
                   col1_x + Inches(0.25), col_y + Inches(0.68),
                   col_w - Inches(0.4), Inches(3.8),
                   font_size=Pt(13.5), color=C_WARM_WHITE,
                   bullet_char="✔", line_spacing=Pt(8))

    # Colonna destra — DOVERI
    add_rect(slide, col2_x, col_y, col_w, col_h,
             fill_color=C_BEIGE, line_color=C_GOLD, line_width=Pt(1.2))
    add_textbox(slide, "DOVERI", col2_x, col_y + Inches(0.12), col_w, Inches(0.45),
                font_name="Calibri Light", font_size=Pt(18),
                bold=True, color=C_DARK_BLUE, align=PP_ALIGN.CENTER)
    add_rect(slide, col2_x + Inches(0.3), col_y + Inches(0.57),
             col_w - Inches(0.6), Inches(0.03), fill_color=C_GOLD)

    doveri = [
        "Rispettare il contratto e le norme",
        "Collaborare con responsabilità",
        "Rispettare colleghi e ambienti",
        "Curare le proprie competenze",
        "Contribuire alla produttività comune",
    ]
    add_bullet_box(slide, doveri,
                   col2_x + Inches(0.25), col_y + Inches(0.68),
                   col_w - Inches(0.4), Inches(3.8),
                   font_size=Pt(13.5), color=C_GRAY,
                   bullet_char="→", line_spacing=Pt(8))

    add_footer(slide, 5)
    return slide


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 6 — Educazione finanziaria di base
# ─────────────────────────────────────────────────────────────────────────────
def slide_06(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, C_WARM_WHITE)
    add_title_band(slide,
                   "Educazione finanziaria di base",
                   subtitle_text="I concetti fondamentali da conoscere",
                   title_size=Pt(30))

    concepts = [
        ("€", "Reddito",      "Il denaro che si guadagna attraverso il lavoro o investimenti"),
        ("−", "Spesa",        "Il denaro utilizzato per acquisti, bollette, servizi"),
        ("🏦", "Risparmio",   "La parte del reddito non spesa, accantonata per il futuro"),
        ("↑", "Investimento", "Impiegare il risparmio per ottenere un rendimento nel tempo"),
        ("!", "Debito",       "Denaro preso in prestito da restituire con interessi"),
        ("%", "Interesse",    "Il costo del denaro prestato o il guadagno su un investimento"),
        ("↗", "Inflazione",   "L'aumento generale dei prezzi che riduce il potere d'acquisto"),
    ]

    # Layout: 4 in alto + 3 in basso, centrate
    card_w = Inches(2.7)
    card_h = Inches(1.55)
    gap_x = Inches(0.22)
    row1_y = Inches(1.75)
    row2_y = Inches(3.42)

    row1 = concepts[:4]
    row2 = concepts[4:]

    # Riga 1: 4 card
    total_w1 = len(row1) * card_w + (len(row1) - 1) * gap_x
    start_x1 = (Inches(13.33) - total_w1) / 2
    for j, (icon, term, desc) in enumerate(row1):
        cx = start_x1 + j * (card_w + gap_x)
        add_rect(slide, cx, row1_y, card_w, card_h,
                 fill_color=C_BEIGE, line_color=C_GOLD, line_width=Pt(0.7))
        # Icona / simbolo
        add_rect(slide, cx + Inches(0.12), row1_y + Inches(0.1),
                 Inches(0.55), Inches(0.55), fill_color=C_DARK_BLUE)
        add_textbox(slide, icon,
                    cx + Inches(0.12), row1_y + Inches(0.08),
                    Inches(0.55), Inches(0.45),
                    font_size=Pt(14), bold=True, color=C_GOLD,
                    align=PP_ALIGN.CENTER)
        # Termine
        add_textbox(slide, term,
                    cx + Inches(0.75), row1_y + Inches(0.12),
                    card_w - Inches(0.88), Inches(0.38),
                    font_size=Pt(14), bold=True,
                    color=C_DARK_BLUE, align=PP_ALIGN.LEFT)
        # Descrizione
        add_textbox(slide, desc,
                    cx + Inches(0.12), row1_y + Inches(0.72),
                    card_w - Inches(0.2), Inches(0.72),
                    font_size=Pt(11), color=C_GRAY, align=PP_ALIGN.LEFT)

    # Riga 2: 3 card centrate
    total_w2 = len(row2) * card_w + (len(row2) - 1) * gap_x
    start_x2 = (Inches(13.33) - total_w2) / 2
    for j, (icon, term, desc) in enumerate(row2):
        cx = start_x2 + j * (card_w + gap_x)
        add_rect(slide, cx, row2_y, card_w, card_h,
                 fill_color=C_BEIGE, line_color=C_GOLD, line_width=Pt(0.7))
        add_rect(slide, cx + Inches(0.12), row2_y + Inches(0.1),
                 Inches(0.55), Inches(0.55), fill_color=C_DARK_BLUE)
        add_textbox(slide, icon,
                    cx + Inches(0.12), row2_y + Inches(0.08),
                    Inches(0.55), Inches(0.45),
                    font_size=Pt(14), bold=True, color=C_GOLD,
                    align=PP_ALIGN.CENTER)
        add_textbox(slide, term,
                    cx + Inches(0.75), row2_y + Inches(0.12),
                    card_w - Inches(0.88), Inches(0.38),
                    font_size=Pt(14), bold=True,
                    color=C_DARK_BLUE, align=PP_ALIGN.LEFT)
        add_textbox(slide, desc,
                    cx + Inches(0.12), row2_y + Inches(0.72),
                    card_w - Inches(0.2), Inches(0.72),
                    font_size=Pt(11), color=C_GRAY, align=PP_ALIGN.LEFT)

    # Box finale
    add_rect(slide, ML, Inches(5.12), CW, Inches(0.55), fill_color=C_DARK_BLUE)
    add_textbox(slide,
                "Conoscere questi concetti permette di prendere decisioni economiche più consapevoli e sicure.",
                ML + Inches(0.3), Inches(5.18), CW - Inches(0.6), Inches(0.44),
                font_size=Pt(13), italic=True, color=C_GOLD, align=PP_ALIGN.CENTER)

    add_footer(slide, 6)
    return slide


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 7 — Dal primo stipendio alla gestione del denaro
# ─────────────────────────────────────────────────────────────────────────────
def slide_07(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, C_WARM_WHITE)
    add_title_band(slide,
                   "Dal primo stipendio alla gestione del denaro",
                   subtitle_text="La regola 50/30/20 come punto di partenza",
                   title_size=Pt(27))

    # Domanda centrale
    add_rect(slide, ML, Inches(1.68), CW, Inches(0.5), fill_color=C_DARK_BLUE)
    add_textbox(slide, "Ricevo il mio primo stipendio: come lo gestisco?",
                ML + Inches(0.3), Inches(1.73), CW - Inches(0.6), Inches(0.4),
                font_size=Pt(15), bold=True, color=C_GOLD, align=PP_ALIGN.CENTER)

    # 3 barre orizzontali con proporzioni visive
    bars = [
        ("50%", "Bisogni essenziali",
         "Affitto, cibo, trasporti, bollette, spese necessarie",
         C_DARK_BLUE, Inches(6.0)),
        ("30%", "Desideri personali",
         "Svago, abbigliamento, ristoranti, viaggi, hobbies",
         C_LIGHT_BLUE, Inches(3.6)),
        ("20%", "Risparmio e investimento",
         "Fondo emergenza, obiettivi futuri, previdenza",
         C_GOLD, Inches(2.4)),
    ]

    by = Inches(2.42)
    bh = Inches(1.1)
    gap_b = Inches(0.16)
    for pct, label, desc, color, bw in bars:
        # Barra colorata proporzionale
        add_rect(slide, ML, by, bw, bh, fill_color=color)
        add_textbox(slide, pct,
                    ML + Inches(0.12), by + Inches(0.28),
                    Inches(0.75), Inches(0.5),
                    font_size=Pt(20), bold=True, color=C_WHITE,
                    align=PP_ALIGN.LEFT)
        add_textbox(slide, label,
                    ML + Inches(0.95), by + Inches(0.15),
                    Inches(3.5), Inches(0.4),
                    font_size=Pt(14.5), bold=True,
                    color=C_WHITE if color != C_GOLD else C_DARK_BLUE,
                    align=PP_ALIGN.LEFT)
        add_textbox(slide, desc,
                    ML + Inches(0.95), by + Inches(0.55),
                    Inches(4.8), Inches(0.42),
                    font_size=Pt(11.5),
                    color=C_WARM_WHITE if color != C_GOLD else C_DARK_BLUE,
                    align=PP_ALIGN.LEFT)
        by += bh + gap_b

    # Nota
    add_rect(slide, ML, Inches(5.75), CW, Inches(0.65), fill_color=C_BEIGE,
             line_color=C_GOLD, line_width=Pt(0.7))
    add_textbox(slide,
                "⚠  Questa è una regola orientativa, non universale. L'importante è imparare a pianificare "
                "e a distinguere tra bisogni reali e desideri impulsivi.",
                ML + Inches(0.2), Inches(5.82), CW - Inches(0.4), Inches(0.52),
                font_size=Pt(12), color=C_DARK_BLUE, align=PP_ALIGN.LEFT)

    add_footer(slide, 7)
    return slide


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 8 — Rischi economici per i giovani
# ─────────────────────────────────────────────────────────────────────────────
def slide_08(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, C_WARM_WHITE)
    add_title_band(slide,
                   "Rischi economici per i giovani",
                   subtitle_text="Insidie concrete nell'era digitale",
                   title_size=Pt(30))

    risks = [
        ("⚡", "Acquisti impulsivi",       "Decisioni veloci senza pianificazione"),
        ("📱", "Pagamenti digitali",        "Spese digitali non monitorate e inconsapevoli"),
        ("💳", "Debiti facili",             "Finanziamenti attraenti ma onerosi nel tempo"),
        ("🔓", "Truffe online",             "Phishing, schemi Ponzi, investimenti falsi"),
        ("📉", "Nessun risparmio",          "Mancanza di cuscinetto per emergenze"),
        ("📄", "Contratti sconosciuti",     "Firmare senza leggere o comprendere i termini"),
    ]

    card_w = Inches(3.7)
    card_h = Inches(1.3)
    gx = Inches(0.31)
    gy = Inches(0.15)
    row_y = [Inches(1.75), Inches(3.25), Inches(4.75)]
    row1 = risks[:3]
    row2 = risks[3:]

    total_w = 3 * card_w + 2 * gx
    sx = (Inches(13.33) - total_w) / 2

    for row_idx, row_risks in enumerate([row1, row2]):
        for j, (icon, title, desc) in enumerate(row_risks):
            cx = sx + j * (card_w + gx)
            cy = row_y[row_idx]
            add_rect(slide, cx, cy, card_w, card_h,
                     fill_color=C_BEIGE, line_color=C_GOLD, line_width=Pt(0.7))
            # Badge icona
            add_rect(slide, cx + Inches(0.12), cy + Inches(0.12),
                     Inches(0.5), Inches(0.5), fill_color=C_DARK_BLUE)
            add_textbox(slide, icon,
                        cx + Inches(0.12), cy + Inches(0.1),
                        Inches(0.5), Inches(0.45),
                        font_size=Pt(13), color=C_GOLD, align=PP_ALIGN.CENTER)
            add_textbox(slide, title,
                        cx + Inches(0.72), cy + Inches(0.1),
                        card_w - Inches(0.85), Inches(0.38),
                        font_size=Pt(13.5), bold=True,
                        color=C_DARK_BLUE, align=PP_ALIGN.LEFT)
            add_textbox(slide, desc,
                        cx + Inches(0.18), cy + Inches(0.58),
                        card_w - Inches(0.3), Inches(0.6),
                        font_size=Pt(11.5), color=C_GRAY, align=PP_ALIGN.LEFT)

    # Box messaggio
    add_rect(slide, ML, Inches(6.18), CW, Inches(0.42), fill_color=C_DARK_BLUE)
    add_textbox(slide,
                "\" Il rischio non è usare il denaro, ma usarlo senza consapevolezza. \"",
                ML + Inches(0.3), Inches(6.22), CW - Inches(0.6), Inches(0.35),
                font_size=Pt(13.5), italic=True, bold=True,
                color=C_GOLD, align=PP_ALIGN.CENTER)

    add_footer(slide, 8)
    return slide


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 9 — Collegamenti interdisciplinari
# ─────────────────────────────────────────────────────────────────────────────
def slide_09(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, C_WARM_WHITE)
    add_title_band(slide,
                   "Collegamenti interdisciplinari",
                   subtitle_text="L'educazione finanziaria attraverso tutte le materie",
                   title_size=Pt(27))

    subjects = [
        ("Filosofia",       "Etica del lavoro, dignità, giustizia sociale (Aristotele, Marx)"),
        ("Storia",          "Rivoluzioni industriali, capitalismo, sindacati, welfare"),
        ("Italiano",        "Il lavoro nella letteratura del Novecento"),
        ("Latino",          "Struttura sociale romana: patronato, classi, schiavitù"),
        ("Inglese",         "Business comm., CV, job interview, financial vocabulary"),
        ("Matematica",      "Percentuali, interessi composti, statistica economica"),
        ("Scienze",         "Innovazione tecnologica, ambiente, nuove professioni"),
        ("Sc. Motorie",     "Salute, benessere e sicurezza nel contesto lavorativo"),
    ]

    card_w = Inches(2.75)
    card_h = Inches(1.5)
    gx = Inches(0.24)
    gy = Inches(0.18)
    row_y = [Inches(1.68), Inches(3.3), Inches(4.92)]

    rows = [subjects[:4], subjects[4:8]]
    row_ys_actual = [Inches(1.68), Inches(3.4)]

    for ri, row in enumerate(rows):
        total = len(row) * card_w + (len(row) - 1) * gx
        sx = (Inches(13.33) - total) / 2
        for j, (subj, desc) in enumerate(row):
            cx = sx + j * (card_w + gx)
            cy = row_ys_actual[ri]
            add_rect(slide, cx, cy, card_w, card_h,
                     fill_color=C_DARK_BLUE if ri == 0 else C_BEIGE,
                     line_color=C_GOLD, line_width=Pt(0.7))
            text_color = C_GOLD if ri == 0 else C_DARK_BLUE
            desc_color = C_GOLD_LIGHT if ri == 0 else C_GRAY
            add_textbox(slide, subj,
                        cx + Inches(0.15), cy + Inches(0.1),
                        card_w - Inches(0.3), Inches(0.4),
                        font_size=Pt(13.5), bold=True,
                        color=text_color, align=PP_ALIGN.LEFT)
            add_rect(slide, cx + Inches(0.15), cy + Inches(0.5),
                     card_w - Inches(0.3), Inches(0.02), fill_color=C_GOLD)
            add_textbox(slide, desc,
                        cx + Inches(0.15), cy + Inches(0.58),
                        card_w - Inches(0.3), Inches(0.82),
                        font_size=Pt(10.5), color=desc_color, align=PP_ALIGN.LEFT)

    add_footer(slide, 9)
    return slide


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 10 — Il futuro del lavoro
# ─────────────────────────────────────────────────────────────────────────────
def slide_10(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, C_WARM_WHITE)
    add_title_band(slide,
                   "Il futuro del lavoro",
                   subtitle_text="Trasformazioni e nuove competenze",
                   title_size=Pt(30))

    trends = [
        ("🤖", "Intelligenza Artificiale",
         "L'AI automatizza compiti ripetitivi e crea nuove professioni"),
        ("⚙",  "Automazione",
         "Macchine e software sostituiscono operazioni manuali"),
        ("🌱", "Green Economy",
         "Nuovi lavori legati alla sostenibilità ambientale"),
        ("🏠", "Smart Working",
         "Il lavoro agile cambia spazi, tempi e organizzazione"),
        ("💻", "Competenze digitali",
         "Fondamentali in quasi tutti i settori lavorativi"),
        ("📚", "Formazione continua",
         "Il lifelong learning come strategia professionale"),
    ]

    card_w = Inches(3.65)
    card_h = Inches(1.45)
    gx = Inches(0.27)

    rows = [trends[:3], trends[3:]]
    row_ys = [Inches(1.68), Inches(3.28)]

    for ri, row in enumerate(rows):
        total = len(row) * card_w + (len(row) - 1) * gx
        sx = (Inches(13.33) - total) / 2
        for j, (icon, title, desc) in enumerate(row):
            cx = sx + j * (card_w + gx)
            cy = row_ys[ri]
            add_rect(slide, cx, cy, card_w, card_h,
                     fill_color=C_BEIGE, line_color=C_GOLD, line_width=Pt(0.7))
            add_rect(slide, cx, cy, card_w, Inches(0.42), fill_color=C_DARK_BLUE)
            add_textbox(slide, icon + "  " + title,
                        cx + Inches(0.15), cy + Inches(0.05),
                        card_w - Inches(0.25), Inches(0.35),
                        font_size=Pt(13.5), bold=True,
                        color=C_GOLD, align=PP_ALIGN.LEFT)
            add_textbox(slide, desc,
                        cx + Inches(0.15), cy + Inches(0.5),
                        card_w - Inches(0.25), Inches(0.82),
                        font_size=Pt(12), color=C_GRAY, align=PP_ALIGN.LEFT)

    # Frase chiave
    add_rect(slide, ML, Inches(4.88), CW, Inches(0.72), fill_color=C_DARK_BLUE)
    add_textbox(slide,
                "\" Il lavoro del futuro richiede competenze tecniche, ma anche pensiero critico, "
                "adattabilità e responsabilità. \"",
                ML + Inches(0.3), Inches(4.95), CW - Inches(0.6), Inches(0.58),
                font_size=Pt(13.5), italic=True,
                color=C_GOLD, align=PP_ALIGN.CENTER)

    add_footer(slide, 10)
    return slide


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 11 — Europa, giovani e lavoro
# ─────────────────────────────────────────────────────────────────────────────
def slide_11(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, C_WARM_WHITE)
    add_title_band(slide,
                   "Europa, giovani e lavoro",
                   subtitle_text="L'Unione Europea come opportunità",
                   title_size=Pt(30))

    # Box intro
    add_textbox(slide,
                "L'educazione finanziaria e lavorativa aiuta i giovani a orientarsi "
                "non solo in Italia, ma nell'intera Unione Europea.",
                ML, Inches(1.72), CW, Inches(0.48),
                font_size=Pt(13.5), color=C_GRAY, align=PP_ALIGN.LEFT)

    pillars = [
        ("🌍", "Mobilità lavorativa",
         "Il mercato unico europeo offre libertà di lavorare in 27 paesi"),
        ("🎓", "Erasmus+",
         "Programma UE per studio, formazione e volontariato all'estero"),
        ("💻", "Competenze digitali",
         "L'UE investe in programmi per formare cittadini digitalmente competenti"),
        ("⚖",  "Diritti sociali europei",
         "Il Pilastro europeo dei diritti sociali tutela lavoratori in tutta l'UE"),
        ("♀",  "Inclusione e pari opportunità",
         "Parità di genere, integrazione e lotta alla discriminazione"),
        ("🌱", "Transizione ecologica",
         "Green Deal: nuovi lavori verdi e sostenibilità come priorità"),
    ]

    card_w = Inches(3.65)
    card_h = Inches(1.42)
    gx = Inches(0.27)
    rows = [pillars[:3], pillars[3:]]
    row_ys = [Inches(2.35), Inches(3.9)]

    for ri, row in enumerate(rows):
        total = len(row) * card_w + (len(row) - 1) * gx
        sx = (Inches(13.33) - total) / 2
        for j, (icon, title, desc) in enumerate(row):
            cx = sx + j * (card_w + gx)
            cy = row_ys[ri]
            add_rect(slide, cx, cy, card_w, card_h,
                     fill_color=C_BEIGE, line_color=C_GOLD, line_width=Pt(0.7))
            add_rect(slide, cx + Inches(0.12), cy + Inches(0.1),
                     Inches(0.5), Inches(0.5), fill_color=C_DARK_BLUE)
            add_textbox(slide, icon,
                        cx + Inches(0.12), cy + Inches(0.08),
                        Inches(0.5), Inches(0.45),
                        font_size=Pt(13), color=C_GOLD, align=PP_ALIGN.CENTER)
            add_textbox(slide, title,
                        cx + Inches(0.72), cy + Inches(0.1),
                        card_w - Inches(0.85), Inches(0.38),
                        font_size=Pt(13.5), bold=True,
                        color=C_DARK_BLUE, align=PP_ALIGN.LEFT)
            add_textbox(slide, desc,
                        cx + Inches(0.18), cy + Inches(0.6),
                        card_w - Inches(0.3), Inches(0.72),
                        font_size=Pt(11.5), color=C_GRAY, align=PP_ALIGN.LEFT)

    add_footer(slide, 11)
    return slide


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 12 — Conclusione
# ─────────────────────────────────────────────────────────────────────────────
def slide_12(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, C_DARK_BLUE)

    # Barra oro laterale
    add_rect(slide, 0, 0, Inches(0.22), SH, fill_color=C_GOLD)

    # Titolo
    add_textbox(slide, "Conoscere per scegliere",
                Inches(0.55), Inches(0.32), Inches(10), Inches(0.85),
                font_name="Calibri Light", font_size=Pt(40),
                bold=True, color=C_WHITE, align=PP_ALIGN.LEFT)
    # Linea oro
    add_rect(slide, Inches(0.55), Inches(1.18), Inches(4), Inches(0.05), fill_color=C_GOLD)

    # 4 punti con icona
    points = [
        ("€",  "L'educazione finanziaria aiuta a gestire il proprio futuro con autonomia"),
        ("⚖",  "Il lavoro è un diritto, un dovere e una forma di dignità personale"),
        ("🌐", "La cittadinanza economica rende le persone più libere e consapevoli"),
        ("🎓", "La scuola prepara non solo agli esami, ma alla vita reale"),
    ]
    py = Inches(1.35)
    for icon, text in points:
        add_rect(slide, Inches(0.55), py, Inches(0.55), Inches(0.55), fill_color=C_GOLD)
        add_textbox(slide, icon,
                    Inches(0.55), py + Inches(0.03),
                    Inches(0.55), Inches(0.45),
                    font_size=Pt(14), bold=True, color=C_DARK_BLUE,
                    align=PP_ALIGN.CENTER)
        add_textbox(slide, text,
                    Inches(1.22), py + Inches(0.06),
                    Inches(8.5), Inches(0.45),
                    font_size=Pt(14.5), color=C_WARM_WHITE, align=PP_ALIGN.LEFT)
        py += Inches(0.78)

    # Frase conclusiva grande
    add_rect(slide, Inches(0.55), Inches(4.62), Inches(12.3), Inches(1.5),
             fill_color=RGBColor(0x14, 0x2A, 0x52))
    add_rect(slide, Inches(0.55), Inches(4.62), Inches(0.08), Inches(1.5),
             fill_color=C_GOLD)
    add_textbox(slide,
                "\" Essere cittadini consapevoli significa saper leggere il mondo economico, "
                "difendere i propri diritti e costruire responsabilmente il proprio futuro. \"",
                Inches(0.85), Inches(4.72), Inches(11.8), Inches(1.28),
                font_name="Calibri Light", font_size=Pt(15.5),
                italic=True, color=C_GOLD, align=PP_ALIGN.CENTER)

    # Footer
    add_textbox(slide, "Educazione Civica  |  Quinta Superiore",
                Inches(0.85), Inches(6.75), Inches(8), Inches(0.4),
                font_size=Pt(9.5), color=C_GOLD, align=PP_ALIGN.LEFT)
    add_textbox(slide, "12 / 12",
                Inches(11.5), Inches(6.75), Inches(1.2), Inches(0.4),
                font_size=Pt(9.5), color=C_GOLD, align=PP_ALIGN.RIGHT)

    return slide


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────
def main():
    prs = Presentation()
    prs.slide_width  = SW
    prs.slide_height = SH

    print("Creazione slide...")
    slide_01(prs)
    print("  ✓ Slide 1 – Copertina")
    slide_02(prs)
    print("  ✓ Slide 2 – Perché questo tema")
    slide_03(prs)
    print("  ✓ Slide 3 – Educazione civica")
    slide_04(prs)
    print("  ✓ Slide 4 – Costituzione")
    slide_05(prs)
    print("  ✓ Slide 5 – Diritti e doveri")
    slide_06(prs)
    print("  ✓ Slide 6 – Concetti finanziari")
    slide_07(prs)
    print("  ✓ Slide 7 – Primo stipendio")
    slide_08(prs)
    print("  ✓ Slide 8 – Rischi economici")
    slide_09(prs)
    print("  ✓ Slide 9 – Interdisciplinare")
    slide_10(prs)
    print("  ✓ Slide 10 – Futuro del lavoro")
    slide_11(prs)
    print("  ✓ Slide 11 – Europa")
    slide_12(prs)
    print("  ✓ Slide 12 – Conclusione")

    out_path = "/home/user/Super-emili/Educazione_Finanziaria_Lavoro_Educazione_Civica.pptx"
    prs.save(out_path)
    print(f"\n✅ File salvato: {out_path}")
    return prs, out_path


if __name__ == "__main__":
    main()
