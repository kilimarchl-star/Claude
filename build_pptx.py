#!/usr/bin/env python3
"""SmartStep Pro – 14-Slide Pitch Deck Generator"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE

# ── Colour palette ────────────────────────────────────────────────────────────
C_BG       = RGBColor(0xCA, 0xD8, 0xE3)   # helles Blaugrau
C_NAVY     = RGBColor(0x1A, 0x35, 0x57)   # Navy
C_BLUE     = RGBColor(0x2E, 0x6D, 0xAD)   # Blau
C_ACCENT   = RGBColor(0x4D, 0xA3, 0xD4)   # Hellblau
C_DARK     = RGBColor(0x2D, 0x2D, 0x2D)   # fast Schwarz
C_WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
C_RED      = RGBColor(0xCC, 0x33, 0x33)
C_GREEN    = RGBColor(0x2E, 0x7D, 0x32)
C_LRED     = RGBColor(0xFF, 0xEB, 0xEB)
C_LGREEN   = RGBColor(0xE8, 0xF5, 0xE9)
C_LBLUE    = RGBColor(0xE3, 0xF2, 0xFD)
C_DIVIDER  = RGBColor(0x7A, 0x9A, 0xBB)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]   # completely blank

# ── Low-level helpers ─────────────────────────────────────────────────────────

def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def tb(slide, text, x, y, w, h, *,
       size=12, bold=False, italic=False,
       color=None, align=PP_ALIGN.LEFT,
       font="Arial", wrap=True, name=None):
    color = color or C_DARK
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf  = box.text_frame
    tf.word_wrap = wrap
    p   = tf.paragraphs[0]
    p.alignment = align
    r   = p.add_run()
    r.text = text
    r.font.size   = Pt(size)
    r.font.bold   = bold
    r.font.italic = italic
    r.font.color.rgb = color
    r.font.name   = font
    return box


def mltb(slide, lines, x, y, w, h, *,
         size=12, bold=False, italic=False,
         color=None, align=PP_ALIGN.LEFT, font="Arial"):
    color = color or C_DARK
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf  = box.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = line
        r.font.size   = Pt(size)
        r.font.bold   = bold
        r.font.italic = italic
        r.font.color.rgb = color
        r.font.name   = font
    return box


def rect(slide, x, y, w, h, fill=None, border=None, bw=1.0):
    sh = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                                Inches(x), Inches(y), Inches(w), Inches(h))
    # zero corner radius → real rectangle feel
    try:
        sh.adjustments[0] = 0
    except Exception:
        pass
    if fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    else:
        sh.fill.background()
    if border:
        sh.line.color.rgb = border
        sh.line.width = Pt(bw)
    else:
        sh.line.fill.background()
    return sh


def hline(slide, x, y, w, color=C_NAVY, thick=0.7):
    sh = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE,
                                Inches(x), Inches(y), Inches(w), Pt(thick))
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()
    return sh


def header(slide, chapter):
    tb(slide, "Presented by: Kilian, Johannes, Florian",
       0.35, 0.10, 7, 0.27, size=8, italic=True, color=C_NAVY)
    tb(slide, chapter,
       0.35, 0.36, 9, 0.32, size=11, bold=True, italic=True, color=C_NAVY)
    hline(slide, 0.35, 0.72, 12.63)


def keyword(slide, word, y=0.86, size=80):
    tb(slide, word, 0.35, y, 12.63, 1.5,
       size=size, bold=True, color=C_DARK, font="Arial Black")


# ── SLIDE 1 – Titelfolie ──────────────────────────────────────────────────────
s1 = prs.slides.add_slide(BLANK)
set_bg(s1, C_BG)

tb(s1, "Presented by:",
   0.35, 0.10, 5, 0.28, size=9, italic=True, color=C_NAVY)
tb(s1, "Kilian, Johannes, Florian",
   0.35, 0.36, 6, 0.28, size=9, italic=True, color=C_NAVY)
hline(s1, 0.35, 0.68, 12.63)

# Logo box
rect(s1, 0.35, 1.05, 2.1, 1.9, fill=C_NAVY)
tb(s1, "👟", 0.35, 1.15, 2.1, 1.2, size=48, align=PP_ALIGN.CENTER, color=C_WHITE)
tb(s1, "⚡", 1.3, 1.8, 1.1, 0.7, size=28, align=PP_ALIGN.CENTER, color=C_ACCENT)

tb(s1, "SMART STEP",
   0.35, 3.05, 5, 0.7, size=34, bold=True, color=C_NAVY, font="Arial Black")
tb(s1, "pro",
   0.35, 3.72, 2.5, 0.42, size=20, bold=True, color=C_BLUE)

# Deco box right
rect(s1, 8.8, 0.6, 4.18, 3.6, fill=C_ACCENT)
tb(s1, "👟", 8.8, 0.75, 4.18, 3.0, size=110, align=PP_ALIGN.CENTER, color=C_WHITE)

# Big keyword
tb(s1, "Startup.",
   0.35, 5.35, 12.63, 1.9, size=90, bold=True, color=C_DARK, font="Arial Black")


# ── SLIDE 2 – Die Idee ────────────────────────────────────────────────────────
s2 = prs.slides.add_slide(BLANK)
set_bg(s2, C_BG)
header(s2, "Die Idee — Einstieg")
keyword(s2, "Die Idee.")

# Problem box
rect(s2, 0.35, 2.5, 5.95, 4.55, fill=C_LRED, border=C_RED, bw=2.0)
tb(s2, "❌  Das Problem",
   0.52, 2.6, 5.6, 0.38, size=13, bold=True, color=C_RED)
mltb(s2, [
    "•  75 % der Bevölkerung hat Fußprobleme",
    "•  Ganganalysen nur punktuell im Labor",
    "•  Folgeschäden am Bewegungsapparat",
    "•  Keine Echtzeit-Überwachung",
    "•  Fehlbelastungen  →  Verletzungen",
], 0.52, 3.05, 5.6, 3.8, size=12, color=C_DARK)

# Solution box
rect(s2, 7.0, 2.5, 5.98, 4.55, fill=C_LGREEN, border=C_GREEN, bw=2.0)
tb(s2, "✓  Unsere Lösung",
   7.17, 2.6, 5.6, 0.38, size=13, bold=True, color=C_GREEN)
mltb(s2, [
    "•  32 / 64 MEMS-Sensoren",
    "•  KI-Analyse  95 % Genauigkeit",
    "•  Kontinuierliche Messung 24 / 7",
    "•  7 Tage Akkulaufzeit – marktführend",
    "•  CE-zertifiziert MDR Klasse I",
], 7.17, 3.05, 5.6, 3.8, size=12, color=C_DARK)


# ── SLIDE 3 – Consumer Edition ────────────────────────────────────────────────
s3 = prs.slides.add_slide(BLANK)
set_bg(s3, C_BG)
header(s3, "Produkt — Consumer Edition")
keyword(s3, "249 EUR.")

feats3 = [
    ("🔬", "32 MEMS-Drucksensoren"),
    ("⚡", "500 Hz Abtastrate"),
    ("🔋", "7 Tage Akkulaufzeit"),
    ("📱", "iOS & Android App"),
    ("🏃", "Training Load Monitoring"),
    ("📡", "Bluetooth 5.2"),
]
for i, (ico, feat) in enumerate(feats3):
    fy = 2.45 + i * 0.73
    rect(s3, 0.35, fy, 6.55, 0.62, fill=C_WHITE, border=C_ACCENT, bw=0.5)
    tb(s3, f"{ico}  {feat}", 0.55, fy + 0.13, 6.2, 0.38, size=12, color=C_DARK)

# Price card
rect(s3, 7.4, 2.2, 5.58, 5.0, fill=C_WHITE, border=C_BLUE, bw=2.0)
tb(s3, "Consumer", 7.6, 2.35, 5.2, 0.38, size=14, bold=True, color=C_NAVY)
tb(s3, "249 EUR", 7.6, 2.78, 5.2, 0.9,
   size=44, bold=True, color=C_DARK, font="Arial Black")
hline(s3, 7.6, 3.8, 5.1, color=C_DIVIDER)
tb(s3, "Kosten:  − 127,40 EUR", 7.6, 3.9, 5.2, 0.34, size=12, color=C_DARK)
tb(s3, "DB:  = 121,60 EUR",     7.6, 4.28, 5.2, 0.34, size=12, bold=True, color=C_DARK)
hline(s3, 7.6, 4.7, 5.1, color=C_DIVIDER)
tb(s3, "48,8 %", 7.6, 4.82, 5.2, 0.85,
   size=40, bold=True, color=C_BLUE, font="Arial Black")
tb(s3, "Gewinnmarge", 7.6, 5.67, 5.2, 0.34, size=11, color=C_DARK)


# ── SLIDE 4 – B2B Professional ───────────────────────────────────────────────
s4 = prs.slides.add_slide(BLANK)
set_bg(s4, C_BG)
header(s4, "Produkt — B2B Professional")
keyword(s4, "349 EUR.")

feats4 = [
    ("🔬", "64 Hochpräzisions-Sensoren"),
    ("📋", "Wissenschaftliche Reports"),
    ("🏥", "EMR-Integration"),
    ("👥", "Multi-User Management"),
    ("✅", "CE-Zertifizierung MDR I"),
    ("🎓", "24 / 7 Support + Schulung"),
]
for i, (ico, feat) in enumerate(feats4):
    fy = 2.45 + i * 0.73
    rect(s4, 0.35, fy, 6.55, 0.62, fill=C_WHITE, border=C_NAVY, bw=0.5)
    tb(s4, f"{ico}  {feat}", 0.55, fy + 0.13, 6.2, 0.38, size=12, color=C_DARK)

rect(s4, 7.4, 2.2, 5.58, 5.0, fill=C_NAVY)
tb(s4, "B2B Pro", 7.6, 2.35, 5.2, 0.38, size=14, bold=True, color=C_WHITE)
tb(s4, "349 EUR", 7.6, 2.78, 5.2, 0.9,
   size=44, bold=True, color=C_WHITE, font="Arial Black")
hline(s4, 7.6, 3.8, 5.1, color=C_ACCENT)
tb(s4, "Kosten:  − 127,40 EUR", 7.6, 3.9, 5.2, 0.34, size=12, color=C_WHITE)
tb(s4, "DB:  = 221,60 EUR",     7.6, 4.28, 5.2, 0.34, size=12, bold=True, color=C_WHITE)
hline(s4, 7.6, 4.7, 5.1, color=C_ACCENT)
tb(s4, "63,5 %", 7.6, 4.82, 5.2, 0.85,
   size=40, bold=True, color=C_ACCENT, font="Arial Black")
tb(s4, "Gewinnmarge", 7.6, 5.67, 5.2, 0.34, size=11, color=C_WHITE)


# ── SLIDE 5 – Marktgröße ─────────────────────────────────────────────────────
s5 = prs.slides.add_slide(BLANK)
set_bg(s5, C_BG)
header(s5, "Markt — Marktgröße")
keyword(s5, "Markt.")

stats = [
    ("8,2 Mrd. USD", "Global Wearable\nSensors 2024"),
    ("350 Mio. EUR", "DACH Orthopädie"),
    ("18,5 %",       "CAGR\nbis 2030"),
    ("450 Mrd. EUR", "DE Gesundheits-\nausgaben"),
]
for i, (val, lbl) in enumerate(stats):
    sx = 0.35 + i * 3.15
    rect(s5, sx, 2.3, 3.0, 1.35, fill=C_WHITE, border=C_ACCENT, bw=1.5)
    tb(s5, val, sx + 0.12, 2.38, 2.78, 0.52,
       size=18, bold=True, color=C_NAVY, font="Arial Black")
    tb(s5, lbl, sx + 0.12, 2.92, 2.78, 0.62, size=10, color=C_DARK)

rect(s5, 0.35, 3.84, 12.63, 0.65, fill=C_NAVY)
tb(s5, "Megatrends:  Digitale Gesundheit  ·  Prävention  ·  Wearables  ·  KI in der Medizin",
   0.55, 3.93, 12.25, 0.44, size=13, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)

targets = [
    ("12.000",   "Orthopäden"),
    ("38.000",   "Physiotherapeuten"),
    ("3,2 Mio.", "Läufer"),
    ("90.000",   "Sportvereine"),
]
for i, (val, lbl) in enumerate(targets):
    tx = 0.35 + i * 3.15
    rect(s5, tx, 4.7, 3.0, 1.2, fill=C_LBLUE, border=C_BLUE, bw=1.0)
    tb(s5, val, tx + 0.12, 4.78, 2.78, 0.48,
       size=20, bold=True, color=C_BLUE, font="Arial Black")
    tb(s5, lbl, tx + 0.12, 5.28, 2.78, 0.5, size=10, color=C_DARK)


# ── SLIDE 6 – Wettbewerb ─────────────────────────────────────────────────────
s6 = prs.slides.add_slide(BLANK)
set_bg(s6, C_BG)
header(s6, "Markt — Wettbewerb & Berechnung")
keyword(s6, "Wettbewerb.", size=70)

rect(s6, 0.35, 2.08, 12.63, 0.62, fill=C_ACCENT)
tb(s6, "Anzahl potenzielle Käufer  ×  Käufe pro Jahr  ×  Durchschnittspreis",
   0.55, 2.15, 12.25, 0.44, size=13, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)

rect(s6, 0.35, 2.84, 5.9, 0.85, fill=C_WHITE, border=C_BLUE, bw=1.5)
tb(s6, "B2B:  50.000 × 4 × 349 EUR  =  69.800.000 EUR",
   0.52, 2.94, 5.6, 0.56, size=12, bold=True, color=C_NAVY)

rect(s6, 6.8, 2.84, 6.18, 0.85, fill=C_WHITE, border=C_BLUE, bw=1.5)
tb(s6, "Consumer:  3.200.000 × 0,5 × 249 EUR  =  398.400.000 EUR",
   6.97, 2.94, 5.85, 0.56, size=12, bold=True, color=C_NAVY)

rect(s6, 0.35, 3.86, 12.63, 0.68, fill=C_NAVY)
tb(s6, "TAM gesamt:  468.200.000 EUR  ≈  468 Mio. EUR",
   0.55, 3.94, 12.25, 0.48, size=16, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)

# Competition table
CX = [0.35, 2.92, 4.37, 5.82, 7.17, 8.52]
CW = [2.5,  1.38, 1.38, 1.28, 1.28, 3.53]
HDRS = ["Produkt", "Preis", "Akku", "CE-Zert.", "Alltag", "Schwäche"]
for i, (hdr, cx, cw) in enumerate(zip(HDRS, CX, CW)):
    rect(s6, cx, 4.7, cw, 0.38, fill=C_NAVY)
    tb(s6, hdr, cx + 0.05, 4.76, cw - 0.1, 0.28,
       size=10, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)

ROWS6 = [
    ["SmartStep Pro", "249–349 €", "7 Tage", "✓ MDR I", "✓ 24/7",   "Neu am Markt"],
    ["Moticon",        "~2.000 €", "1 Tag",  "✓",       "✗ Labor",   "Preis, keine App"],
    ["Digitsole",      "~150 €",   "1 Tag",  "✗",       "✓",         "Keine KI-Analyse"],
    ["Novel pedar",    "~5.000 €", "kurz",   "✓",       "✗",         "Nur Labor"],
    ["Orpyx",          "~800 €",   "1 Tag",  "✓",       "✓",         "US-Fokus, teuer"],
]
ROW_BG  = [C_BLUE, C_WHITE, C_WHITE, C_WHITE, C_WHITE]
ROW_FG  = [C_WHITE, C_DARK,  C_DARK,  C_DARK,  C_DARK]
for ri, (row, rbg, rfg) in enumerate(zip(ROWS6, ROW_BG, ROW_FG)):
    ry = 5.14 + ri * 0.37
    for ci, (cell, cx, cw) in enumerate(zip(row, CX, CW)):
        rect(s6, cx, ry, cw, 0.35, fill=rbg, border=C_ACCENT, bw=0.3)
        tb(s6, cell, cx + 0.05, ry + 0.06, cw - 0.1, 0.26,
           size=9.5, color=rfg, align=PP_ALIGN.CENTER)


# ── SLIDE 7 – Regensburg ─────────────────────────────────────────────────────
s7 = prs.slides.add_slide(BLANK)
set_bg(s7, C_BG)
header(s7, "Standort — Regensburg")
keyword(s7, "Regensburg.", size=66)

rect(s7, 0.35, 2.2, 12.63, 0.62, fill=C_NAVY)
tb(s7, "📍  Industriestraße 42, 93053 Regensburg, Bayern",
   0.55, 2.28, 12.25, 0.44, size=13, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)

loc_cards = [
    ("💰", "Kosteneffizienz",    "40 % günstiger als München"),
    ("🎓", "Hochschulstandort",  "Fachkräfte Uni Regensburg"),
    ("🏥", "Wissenschaftsnähe",  "TU München 1,5 h"),
    ("🚚", "Verkehrsanbindung",  "A3 / A93, Bahn"),
    ("🏢", "Gewerbeflächen",     "QK-Labor + Lager 300 m²"),
    ("📊", "Steuervorteil",      "Hebesatz 420 % ≈ 14,7 % GewSt"),
]
for i, (ico, ttl, dsc) in enumerate(loc_cards):
    col = i % 3
    row = i // 3
    cx = 0.35 + col * 4.2
    cy = 3.04 + row * 1.72
    rect(s7, cx, cy, 3.95, 1.54, fill=C_WHITE, border=C_ACCENT, bw=1.0)
    tb(s7, f"{ico}  {ttl}", cx + 0.14, cy + 0.12, 3.65, 0.36,
       size=12, bold=True, color=C_NAVY)
    tb(s7, dsc, cx + 0.14, cy + 0.54, 3.65, 0.78, size=11, color=C_DARK)


# ── SLIDE 8 – GmbH ───────────────────────────────────────────────────────────
s8 = prs.slides.add_slide(BLANK)
set_bg(s8, C_BG)
header(s8, "Rechtsform — GmbH")
keyword(s8, "GmbH.")

tb(s8, "Gesellschaft mit beschränkter Haftung  ·  Stammkapital: 25.000 EUR",
   0.35, 2.1, 12.63, 0.32, size=11, italic=True, color=C_NAVY)

adv = [
    ("🛡️", "Haftungsbeschränkung",    "Privates Vermögen geschützt"),
    ("🏥", "B2B-Seriosität",           "Vertrauen bei Ärzten"),
    ("💼", "Investoren-Flexibilität",  "Beteiligungen möglich"),
    ("📈", "Steueroptimierung",        "GGF-Gehalt absetzbar"),
    ("🤝", "Krankenkassen-Image",      "Seriöser Auftritt"),
]
for i, (ico, ttl, dsc) in enumerate(adv):
    ay = 2.55 + i * 0.88
    rect(s8, 0.35, ay, 7.5, 0.78, fill=C_WHITE, border=C_BLUE, bw=1.0)
    tb(s8, f"{ico}  {ttl}", 0.55, ay + 0.07, 7.0, 0.3, size=12, bold=True, color=C_NAVY)
    tb(s8, dsc, 0.55, ay + 0.42, 7.0, 0.28, size=11, color=C_DARK)

rect(s8, 8.3, 2.55, 4.68, 4.65, fill=C_NAVY)
tb(s8, "Steuerbelastung",
   8.5, 2.65, 4.3, 0.38, size=14, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
taxes = [
    ("Körperschaftsteuer",  "15,0 %"),
    ("Solidaritätszuschlag","0,825 %"),
    ("Gewerbesteuer",       "~14,7 %"),
    ("Umsatzsteuer",        "19 %"),
    ("Effektivbelastung",   "~30,5 %"),
]
for i, (lbl, val) in enumerate(taxes):
    ty = 3.18 + i * 0.75
    tb(s8, lbl, 8.5, ty, 3.0, 0.32, size=11, color=C_WHITE)
    tb(s8, val, 10.85, ty, 1.95, 0.32, size=13, bold=True,
       color=C_ACCENT, align=PP_ALIGN.RIGHT)
    if i < len(taxes) - 1:
        hline(s8, 8.5, ty + 0.4, 4.28, color=RGBColor(0x4D, 0x6E, 0x9A), thick=0.5)


# ── SLIDE 9 – Kalkulation ────────────────────────────────────────────────────
s9 = prs.slides.add_slide(BLANK)
set_bg(s9, C_BG)
header(s9, "Finanzen — Preiskalkulation")
keyword(s9, "Kalkulation.", size=68)

CARDS9 = [
    (C_BLUE,   C_WHITE,  C_WHITE,  "Consumer",    "249 EUR",  "127,40 EUR", "121,60 EUR", "48,8 %",  C_WHITE),
    (C_NAVY,   C_WHITE,  C_ACCENT, "B2B Pro",     "349 EUR",  "127,40 EUR", "221,60 EUR", "63,5 %",  C_ACCENT),
    (C_ACCENT, C_WHITE,  C_WHITE,  "Ø Erlös/Paar","319 EUR",  "70%×349+30%×249","DB 191,60 EUR","~60 %", C_WHITE),
]
for i, (bg, fg, mc, ttl, price, cost, db, marg, _) in enumerate(CARDS9):
    cx = 0.35 + i * 4.25
    rect(s9, cx, 2.28, 4.1, 4.55, fill=bg)
    tb(s9, ttl,  cx+0.16, 2.38, 3.8, 0.36, size=13, bold=True,  color=fg)
    tb(s9, price,cx+0.16, 2.8,  3.8, 0.85, size=38, bold=True,  color=fg, font="Arial Black")
    hline(s9, cx+0.16, 3.72, 3.78, color=RGBColor(0xAA,0xBB,0xCC))
    tb(s9, f"− Kosten: {cost}", cx+0.16, 3.82, 3.8, 0.3, size=11, color=fg)
    tb(s9, f"= {db}",           cx+0.16, 4.16, 3.8, 0.3, size=11, bold=True, color=fg)
    hline(s9, cx+0.16, 4.53, 3.78, color=RGBColor(0xAA,0xBB,0xCC))
    tb(s9, marg, cx+0.16, 4.65, 3.8, 0.82, size=34, bold=True, color=mc, font="Arial Black")
    tb(s9, "Gewinnmarge", cx+0.16, 5.47, 3.8, 0.3, size=11, color=fg)

rect(s9, 0.35, 7.0, 12.63, 0.4, fill=C_NAVY)
tb(s9, "Ø Gewinnmarge: 38,7 %",
   0.55, 7.07, 12.25, 0.3, size=13, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)


# ── SLIDE 10 – Organisation ──────────────────────────────────────────────────
s10 = prs.slides.add_slide(BLANK)
set_bg(s10, C_BG)
header(s10, "Unternehmen — Organisation")
keyword(s10, "Organisation.", size=64)

ORG = [
    (C_NAVY,   "1×  CEO",                    "Strategie, Investoren, Produktentwicklung",        "5.000 EUR / Mo."),
    (C_BLUE,   "2×  Sales Manager B2B",       "Direktvertrieb, Kongresse, Partnerschaften",        "je 4.000 EUR / Mo."),
    (C_ACCENT, "2×  Qualitätskontrolle",      "Wareneingang, CE-Konformität, Reklamation",         "je 3.500 EUR / Mo."),
    (C_DARK,   "1×  Logistik",                "Lager, Versand, Bestand",                           "3.000 EUR / Mo."),
]
for i, (col, role, tasks, sal) in enumerate(ORG):
    ry = 2.38 + i * 1.04
    rect(s10, 0.35, ry, 0.18, 0.88, fill=col)
    rect(s10, 0.57, ry, 12.41, 0.88, fill=C_WHITE,
         border=RGBColor(0xDD,0xDD,0xDD), bw=0.4)
    tb(s10, role,  0.74, ry+0.07, 5.0, 0.33, size=13, bold=True,  color=C_NAVY)
    tb(s10, tasks, 0.74, ry+0.45, 8.0, 0.3,  size=11,             color=C_DARK)
    tb(s10, sal,   9.6,  ry+0.24, 3.2, 0.36, size=12, bold=True,
       color=col, align=PP_ALIGN.RIGHT)

rect(s10, 0.35, 6.64, 12.63, 0.72, fill=C_NAVY)
tb(s10,
   "Gesamtpersonalkosten: 22.000 EUR + 20 % LNK = 26.400 EUR / Monat  ·  6 Mitarbeiter",
   0.55, 6.74, 12.25, 0.52, size=12, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)


# ── SLIDE 11 – Marketing ─────────────────────────────────────────────────────
s11 = prs.slides.add_slide(BLANK)
set_bg(s11, C_BG)
header(s11, "Vertrieb — Marketing")
keyword(s11, "Marketing.", size=70)

CHANS = [
    ("🏥", "B2B Direktvertrieb", "70 %"),
    ("🌐", "D2C Online",         "30 %"),
    ("🎤", "Fachkongresse",      "Messen & Events"),
    ("🤝", "Kooperationen",      "Kliniken & Verbände"),
]
for i, (ico, ttl, sub) in enumerate(CHANS):
    cy = 2.38 + i * 1.02
    rect(s11, 0.35, cy, 5.8, 0.88, fill=C_WHITE, border=C_BLUE, bw=1.0)
    tb(s11, f"{ico}  {ttl}", 0.55, cy+0.08, 5.4, 0.32, size=13, bold=True, color=C_NAVY)
    tb(s11, sub, 0.55, cy+0.46, 5.4, 0.3, size=12, bold=True, color=C_BLUE)

BUDGETS = [
    ("Google Ads",  "55.000 EUR", "42 %", 0.42),
    ("LinkedIn",    "30.000 EUR", "23 %", 0.23),
    ("Messen",      "30.000 EUR", "23 %", 0.23),
    ("Content",     "15.000 EUR", "12 %", 0.12),
]
MAX_BAR = 5.3
for i, (ch, amt, pct, ratio) in enumerate(BUDGETS):
    by = 2.38 + i * 1.02
    tb(s11, ch,  6.7, by+0.06, 2.4, 0.3, size=12, bold=True, color=C_NAVY)
    tb(s11, amt, 6.7, by+0.44, 2.4, 0.3, size=11, color=C_DARK)
    bw = MAX_BAR * ratio
    rect(s11, 9.5, by+0.2, bw, 0.28, fill=C_BLUE)
    tb(s11, pct, 9.5+bw+0.1, by+0.2, 0.65, 0.28, size=11, bold=True, color=C_NAVY)

rect(s11, 0.35, 6.55, 12.63, 0.82, fill=C_NAVY)
tb(s11, "Gesamt: 130.000 EUR  ·  CAC: 73 EUR  ·  LTV: 321,50 EUR  ·  LTV / CAC = 4,4 : 1",
   0.55, 6.68, 12.25, 0.56, size=12, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)


# ── SLIDE 12 – Finanzierung ───────────────────────────────────────────────────
s12 = prs.slides.add_slide(BLANK)
set_bg(s12, C_BG)
header(s12, "Finanzen — Kapitalbedarf")
keyword(s12, "740.000 EUR.", size=60)

CAP = [
    ("Erste Produktion",    "190.950 EUR", False, False),
    ("Büro & Labor",        "50.000 EUR",  False, False),
    ("Website & Marketing", "70.000 EUR",  False, False),
    ("CE & Patente",        "40.000 EUR",  False, False),
    ("Gründungskosten",     "66.000 EUR",  False, False),
    ("→ Gründung",          "416.950 EUR", True,  False),
    ("Personal (3 Mon.)",   "79.200 EUR",  False, False),
    ("Marketing (3 Mon.)",  "130.000 EUR", False, False),
    ("Miete (3 Mon.)",      "16.800 EUR",  False, False),
    ("IT & Tools",          "28.200 EUR",  False, False),
    ("→ Laufend",           "254.200 EUR", True,  False),
    ("Reserve (9,1 %)",     "67.115 EUR",  False, False),
    ("GESAMT",              "738.265 EUR", True,  True),
]
for i, (lbl, val, sub, tot) in enumerate(CAP):
    iy = 2.28 + i * 0.34
    if tot:
        rect(s12, 0.35, iy, 6.05, 0.33, fill=C_NAVY)
        tb(s12, lbl, 0.52, iy+0.05, 3.7, 0.26, size=11, bold=True, color=C_WHITE)
        tb(s12, val, 3.82, iy+0.05, 2.42, 0.26, size=11, bold=True,
           color=C_WHITE, align=PP_ALIGN.RIGHT)
    elif sub:
        rect(s12, 0.35, iy, 6.05, 0.3, fill=C_LBLUE, border=C_BLUE, bw=0.5)
        tb(s12, lbl, 0.52, iy+0.04, 3.7, 0.24, size=10, bold=True, color=C_NAVY)
        tb(s12, val, 3.82, iy+0.04, 2.42, 0.24, size=10, bold=True,
           color=C_NAVY, align=PP_ALIGN.RIGHT)
    else:
        tb(s12, lbl, 0.52, iy+0.04, 3.7, 0.28, size=10, color=C_DARK)
        tb(s12, val, 3.82, iy+0.04, 2.42, 0.28, size=10,
           color=C_DARK, align=PP_ALIGN.RIGHT)

FUND = [
    ("KfW",              "400.000 EUR", "54,2 %", C_NAVY,                         0.542),
    ("Business Angels",  "150.000 EUR", "20,3 %", C_BLUE,                         0.203),
    ("Hausbank",         "100.000 EUR", "13,5 %", C_ACCENT,                       0.135),
    ("Family & Friends", "50.000 EUR",  "6,8 %",  RGBColor(0x5C,0xA0,0x7A),       0.068),
    ("Crowdfunding",     "20.000 EUR",  "2,7 %",  RGBColor(0xE8,0x8C,0x3A),       0.027),
    ("Eigenkapital",     "20.000 EUR",  "2,7 %",  RGBColor(0x9B,0x59,0xB6),       0.027),
]
tb(s12, "Finanzierungsmix",
   7.05, 2.28, 5.93, 0.36, size=14, bold=True, color=C_NAVY)
MAX12 = 5.5
for i, (src, amt, pct, col, ratio) in enumerate(FUND):
    fy = 2.72 + i * 0.77
    bw = MAX12 * ratio
    tb(s12, src, 7.05, fy-0.2, 3.0, 0.24, size=10, bold=True, color=C_DARK)
    rect(s12, 7.05, fy, bw, 0.38, fill=col)
    tb(s12, f"{amt}  {pct}", 7.1+bw, fy+0.05, 3.4, 0.28, size=10, color=C_DARK)


# ── SLIDE 13 – Rentabilität ───────────────────────────────────────────────────
s13 = prs.slides.add_slide(BLANK)
set_bg(s13, C_BG)
header(s13, "Finanzen — Rentabilität")
keyword(s13, "Rentabilität.", size=62)

rect(s13, 0.35, 2.06, 12.63, 0.62, fill=C_LBLUE, border=C_ACCENT, bw=1.5)
tb(s13,
   "Monatliche Fixkosten:  Personal 26.400 + Marketing 43.333 + Miete 5.600 + IT 9.400  =  84.733 EUR",
   0.55, 2.13, 12.25, 0.44, size=11.5, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER)

MONTHS = [
    ("Monat 1", "1.200 Paare", "382.800 EUR",  "152.880 EUR", "229.920 EUR",
     "84.733 EUR",  "",           "145.187 EUR", "37,9 %", C_BLUE,   C_WHITE),
    ("Monat 2", "1.800 Paare", "574.200 EUR",  "229.320 EUR", "344.880 EUR",
     "84.733 EUR",  "",           "260.147 EUR", "45,3 %", C_NAVY,   C_WHITE),
    ("Monat 3", "2.500 Paare", "797.500 EUR",  "318.500 EUR", "479.000 EUR",
     "84.733 EUR",  "120.251 EUR","274.016 EUR", "34,4 %", C_ACCENT, C_WHITE),
]
for i, (mon, pairs, rev, vc, db, fix, tax, prof, marg, bg, fg) in enumerate(MONTHS):
    mx = 0.35 + i * 4.25
    rect(s13, mx, 2.84, 4.1, 4.0, fill=bg)
    tb(s13, mon,   mx+0.15, 2.93, 3.8, 0.34, size=13, bold=True, color=fg)
    tb(s13, pairs, mx+0.15, 3.28, 3.8, 0.28, size=11,            color=fg)
    rows13 = [
        (f"Umsatz:      {rev}",  False),
        (f"− Var.Kost.: {vc}",   False),
        (f"= DB:         {db}",  True),
        (f"− Fixkosten: {fix}",  False),
    ]
    if tax:
        rows13.append((f"− Steuern:   {tax}", False))
    for j, (line, bld) in enumerate(rows13):
        tb(s13, line, mx+0.15, 3.6+j*0.38, 3.8, 0.33,
           size=10, bold=bld, color=fg)
    base_y = 5.65 if tax else 5.28
    hline(s13, mx+0.15, base_y, 3.8,
          color=C_WHITE if bg != C_BG else C_NAVY, thick=0.5)
    tb(s13, f"Gewinn: {prof}", mx+0.15, base_y+0.08, 3.8, 0.34,
       size=12, bold=True, color=fg)
    tb(s13, f"Marge: {marg}",  mx+0.15, base_y+0.46, 3.8, 0.34,
       size=12, bold=True, color=fg)

rect(s13, 0.35, 6.94, 12.63, 0.48, fill=C_NAVY)
tb(s13,
   "5.500 Paare  ·  1.754.500 EUR Umsatz  ·  679.350 EUR Gewinn  ·  Marge 38,7 %  ·  ROI 91,8 %",
   0.55, 7.0, 12.25, 0.36, size=11, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)


# ── SLIDE 14 – Danke (Navy) ───────────────────────────────────────────────────
s14 = prs.slides.add_slide(BLANK)
set_bg(s14, C_NAVY)

tb(s14, "Kilian  ·  Johannes  ·  Florian",
   0.35, 0.22, 12.63, 0.45, size=13, italic=True, color=C_WHITE, align=PP_ALIGN.CENTER)
tb(s14, "SMART STEP pro",
   0.35, 0.78, 12.63, 0.62, size=22, bold=True, color=C_ACCENT,
   align=PP_ALIGN.CENTER, font="Arial Black")
hline(s14, 2.0, 1.5, 9.33, color=C_ACCENT, thick=1.0)

tb(s14, "Danke.",
   0.35, 1.75, 12.63, 2.9, size=110, bold=True, color=C_WHITE,
   align=PP_ALIGN.CENTER, font="Arial Black")

tb(s14, "Fragen & Antworten",
   0.35, 4.75, 12.63, 0.5, size=18, bold=True, color=C_ACCENT, align=PP_ALIGN.CENTER)
tb(s14, "smart-step-pro.de  ·  info@smart-step-pro.de",
   0.35, 5.35, 12.63, 0.38, size=13, color=C_WHITE, align=PP_ALIGN.CENTER)
hline(s14, 2.0, 5.85, 9.33, color=C_ACCENT, thick=1.0)
tb(s14, "Die intelligente Einlegesohle für Ihre Gesundheit.",
   0.35, 6.0, 12.63, 0.38, size=12, italic=True,
   color=RGBColor(0xAA,0xBB,0xCC), align=PP_ALIGN.CENTER)

# ── Save ──────────────────────────────────────────────────────────────────────
OUT = "/home/user/Claude/SmartStep_Pitch_Deck.pptx"
prs.save(OUT)
print(f"Saved → {OUT}")
