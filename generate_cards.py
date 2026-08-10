#!/usr/bin/env python3
"""
generate_cards.py — Leading in the Age of AI
Reads the Excel card file and produces print-ready PDFs for every deck.

Usage:
    python3 generate_cards.py [path/to/Sample_Cards.xlsx] [output_dir]

Defaults:
    input  = Sample_Cards.xlsx (in the same directory as this script)
    output = ./cards/

Produces:
    Cards_Initiative.pdf, Cards_Model.pdf, Cards_Data.pdf,
    Cards_Mitigation.pdf, Cards_Event.pdf, Cards_Role.pdf, Cards_ALL.pdf

Requires: openpyxl, reportlab, pypdf, and the Lato font family
(see README for the font setup).
"""

import sys, os, math
from pathlib import Path
from openpyxl import load_workbook

from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor, white, black, Color
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.enums import TA_LEFT
from pypdf import PdfWriter, PdfReader

# ═══════════════════════════════════════════════════════════════════════════
# DESIGN TOKENS  (must match boardroom_styleguide.tex)
# ═══════════════════════════════════════════════════════════════════════════

# --- Font registration ---
# Lato is bundled in ./font/Lato/ (SIL OFL; see OFL.txt there), so no system font
# install is needed.
FONT_DIR = str(Path(__file__).resolve().parent / "font" / "Lato")

if not Path(FONT_DIR, "Lato-Regular.ttf").exists():
    sys.exit(f"Lato fonts not found in {FONT_DIR}. Place the Lato .ttf files there "
             "(SIL OFL): https://fonts.google.com/specimen/Lato")

pdfmetrics.registerFont(TTFont("Lato",            f"{FONT_DIR}/Lato-Regular.ttf"))
pdfmetrics.registerFont(TTFont("Lato-Italic",     f"{FONT_DIR}/Lato-Italic.ttf"))
pdfmetrics.registerFont(TTFont("Lato-Bold",       f"{FONT_DIR}/Lato-Bold.ttf"))
pdfmetrics.registerFont(TTFont("Lato-BoldItalic", f"{FONT_DIR}/Lato-BoldItalic.ttf"))
pdfmetrics.registerFont(TTFont("Lato-Medium",     f"{FONT_DIR}/Lato-Medium.ttf"))
pdfmetrics.registerFont(TTFont("Lato-Semibold",   f"{FONT_DIR}/Lato-Semibold.ttf"))
pdfmetrics.registerFont(TTFont("Lato-Heavy",      f"{FONT_DIR}/Lato-Heavy.ttf"))
pdfmetrics.registerFont(TTFont("Lato-Black",      f"{FONT_DIR}/Lato-Black.ttf"))
pdfmetrics.registerFont(TTFont("Lato-Light",      f"{FONT_DIR}/Lato-Light.ttf"))

pdfmetrics.registerFontFamily(
    "Lato",
    normal="Lato",
    bold="Lato-Bold",
    italic="Lato-Italic",
    boldItalic="Lato-BoldItalic",
)

# --- Colors ---
COLORS = {
    "Initiative": {
        "front": HexColor("#4A9DE8"),   # Cerulean
        "back":  HexColor("#2870B8"),   # Deep cerulean
        "text":  HexColor("#14142B"),
        "text_back": white,
    },
    "Model": {
        "front": HexColor("#4EBD62"),   # Emerald
        "back":  HexColor("#2D9A45"),   # Deep emerald
        "text":  HexColor("#14142B"),
        "text_back": white,
    },
    "Data": {
        "front": HexColor("#A87ED3"),   # Amethyst
        "back":  HexColor("#7C52AB"),   # Deep amethyst
        "text":  HexColor("#14142B"),
        "text_back": white,
    },
    "Mitigation": {
        "front": HexColor("#F0A030"),   # Marigold
        "back":  HexColor("#CC8408"),   # Deep marigold
        "text":  HexColor("#14142B"),
        "text_back": white,
    },
    "Event": {
        "front": HexColor("#DC4444"),   # Crimson
        "back":  HexColor("#B82E2E"),   # Deep crimson
        "text":  white,
        "text_back": white,
    },
    "Role": {
        "front": HexColor("#F0F0F8"),   # Pearl (light card face)
        "back":  HexColor("#E8E8F0"),   # Slightly deeper pearl
        "text":  HexColor("#14142B"),   # Ink
        "text_back": HexColor("#14142B"),
    },
}

LINE_COLOR = HexColor("#14142B")
GRID_LINE  = HexColor("#00000040")
SCORE_LINE = HexColor("#00000025")

# --- Dimensions ---
PAGE_W, PAGE_H = landscape(A4)       # 841.89 × 595.28 pt
COLS = 4
ROWS = 2
CARDS_PER_PAGE = COLS * ROWS         # 8

# Gutter & margins
GUTTER = 2.5 * mm
PAGE_MARGIN = 6 * mm

# Card size  (≈69 × 98 mm)
CARD_W = (PAGE_W - 2 * PAGE_MARGIN - (COLS - 1) * GUTTER) / COLS
CARD_H = (PAGE_H - 2 * PAGE_MARGIN - (ROWS - 1) * GUTTER) / ROWS

MARGIN_X = PAGE_MARGIN
MARGIN_Y = PAGE_MARGIN

# Internal card padding
PAD = 3.5 * mm
SCORE_ROW_H = 13 * mm


# ═══════════════════════════════════════════════════════════════════════════
# DRAWING HELPERS
# ═══════════════════════════════════════════════════════════════════════════

def card_positions():
    """Return (x, y) bottom-left for each card slot (row-major, top-row first)."""
    positions = []
    for row in range(ROWS):        # top row first
        for col in range(COLS):
            x = MARGIN_X + col * (CARD_W + GUTTER)
            y = MARGIN_Y + (ROWS - 1 - row) * (CARD_H + GUTTER)
            positions.append((x, y))
    return positions

POSITIONS = card_positions()


def draw_rounded_rect(c, x, y, w, h, r, fill_color, stroke=False):
    """Draw a filled rounded rectangle."""
    p = c.beginPath()
    p.roundRect(x, y, w, h, r)
    c.setFillColor(fill_color)
    if stroke:
        c.setStrokeColor(LINE_COLOR)
        c.setLineWidth(0.5)
        c.drawPath(p, fill=1, stroke=1)
    else:
        c.drawPath(p, fill=1, stroke=0)


def draw_cut_lines(c):
    """Draw thin cut guides at the page level for COLS × ROWS grid."""
    c.setStrokeColor(HexColor("#CCCCCC"))
    c.setLineWidth(0.25)
    c.setDash(2, 2)
    ext = 4 * mm  # line extension beyond card edges

    # Vertical lines (between columns)
    for col in range(1, COLS):
        vx = MARGIN_X + col * CARD_W + (col - 0.5) * GUTTER
        c.line(vx, MARGIN_Y - ext, vx, PAGE_H - MARGIN_Y + ext)

    # Horizontal line (between rows)
    for row in range(1, ROWS):
        hy = MARGIN_Y + row * CARD_H + (row - 0.5) * GUTTER
        c.line(MARGIN_X - ext, hy, PAGE_W - MARGIN_X + ext, hy)

    c.setDash()  # reset


def wrap_text(c, text, font, size, max_width):
    """Break text into lines that fit within max_width."""
    c.setFont(font, size)
    words = text.split()
    lines = []
    current = ""
    for word in words:
        test = f"{current} {word}".strip()
        if c.stringWidth(test, font, size) <= max_width:
            current = test
        else:
            if current:
                lines.append(current)
            current = word
    if current:
        lines.append(current)
    return lines


def fit_title(c, title, max_width, sizes=(16, 13.5, 11.5, 10)):
    """Find the largest font size where title fits in ≤2 lines."""
    for sz in sizes:
        lines = wrap_text(c, title, "Lato-Black", sz, max_width)
        if len(lines) <= 2:
            return sz, lines
    # Fallback: smallest size, allow 3 lines
    lines = wrap_text(c, title, "Lato-Black", sizes[-1], max_width)
    return sizes[-1], lines[:3]


def draw_score_cell(c, x, y, w, h, label, value, text_color, is_event=False, show_sign=False):
    """Draw a single score cell (label + value).
    show_sign: if True, prefix positive values with '+' (used for event modifiers).
    """
    val = value if value else 0
    try:
        val = int(float(val))
    except (ValueError, TypeError):
        val = 0

    # Label
    c.setFont("Lato-Semibold", 12)
    c.setFillColor(text_color if not is_event else Color(1,1,1,0.7))
    c.drawString(x + 2*mm, y + h/2, label)

    # Value
    c.setFont("Lato-Black", 15)
    if is_event:
        c.setFillColor(white)
    else:
        c.setFillColor(text_color)

    if show_sign and val > 0:
        val_str = f"+{val}"
    else:
        val_str = str(val)

    c.drawRightString(x + w - 2*mm, y + h/2 - 3, val_str)


# ═══════════════════════════════════════════════════════════════════════════
# BACK-FACE ICONS (drawn with canvas primitives)
# ═══════════════════════════════════════════════════════════════════════════

def draw_icon(c, deck_type, cx, cy, size=5*mm):
    """Draw the deck icon at center (cx, cy)."""
    c.saveState()
    if deck_type == "Initiative":
        # Square
        c.setFillColor(HexColor("#14142B"))
        c.rect(cx - size/2, cy - size/2, size, size, fill=1, stroke=0)
    elif deck_type == "Model":
        # Triangle
        c.setFillColor(HexColor("#14142B"))
        p = c.beginPath()
        p.moveTo(cx, cy + size*0.6)
        p.lineTo(cx - size*0.55, cy - size*0.4)
        p.lineTo(cx + size*0.55, cy - size*0.4)
        p.close()
        c.drawPath(p, fill=1, stroke=0)
    elif deck_type == "Data":
        # Circle
        c.setFillColor(HexColor("#14142B"))
        c.circle(cx, cy, size*0.45, fill=1, stroke=0)
    elif deck_type == "Mitigation":
        # Hexagon
        c.setFillColor(HexColor("#14142B"))
        p = c.beginPath()
        import math as _m
        for i in range(6):
            angle = _m.radians(60 * i - 30)
            px = cx + size*0.5 * _m.cos(angle)
            py = cy + size*0.5 * _m.sin(angle)
            if i == 0:
                p.moveTo(px, py)
            else:
                p.lineTo(px, py)
        p.close()
        c.drawPath(p, fill=1, stroke=0)
    elif deck_type == "Event":
        # Four-pointed star (white)
        c.setFillColor(white)
        p = c.beginPath()
        s = size * 0.6
        s2 = size * 0.22
        p.moveTo(cx, cy + s)
        p.lineTo(cx - s2, cy + s2)
        p.lineTo(cx - s, cy)
        p.lineTo(cx - s2, cy - s2)
        p.lineTo(cx, cy - s)
        p.lineTo(cx + s2, cy - s2)
        p.lineTo(cx + s, cy)
        p.lineTo(cx + s2, cy + s2)
        p.close()
        c.drawPath(p, fill=1, stroke=0)
    c.restoreState()


# ═══════════════════════════════════════════════════════════════════════════
# STANDARD CARD FRONT (Initiative, Model, Data, Mitigation)
# ═══════════════════════════════════════════════════════════════════════════

def draw_standard_front(c, x, y, card, deck_type):
    """Draw a standard card front at position (x, y) bottom-left."""
    colors = COLORS[deck_type]
    tw = CARD_W - 2 * PAD  # text width

    # Background
    draw_rounded_rect(c, x, y, CARD_W, CARD_H, 2*mm, colors["front"], stroke=True)
    text_color = colors["text"]

    # ── Score grid at bottom ──
    has_delay = deck_type == "Mitigation" and card.get("delay")
    score_rows = 3 if has_delay else 2
    grid_h = score_rows * SCORE_ROW_H
    half_w = CARD_W / 2

    # Grid lines
    c.setStrokeColor(SCORE_LINE)
    c.setLineWidth(0.4)
    for i in range(score_rows):
        ly = y + grid_h - i * SCORE_ROW_H
        c.line(x + 0.5*mm, ly, x + CARD_W - 0.5*mm, ly)
    # Vertical divider
    c.line(x + half_w, y + 0.5*mm, x + half_w, y + grid_h)

    # Bottom horizontal line separating grid from card body
    c.setStrokeColor(HexColor("#00000030"))
    c.setLineWidth(0.6)
    c.line(x + 0.5*mm, y + grid_h, x + CARD_W - 0.5*mm, y + grid_h)

    # Score cells
    draw_score_cell(c, x, y + SCORE_ROW_H, half_w, SCORE_ROW_H,
                    "VALUE", card.get("value"), text_color)
    draw_score_cell(c, x + half_w, y + SCORE_ROW_H, half_w, SCORE_ROW_H,
                    "RISK", card.get("risk"), text_color)
    draw_score_cell(c, x, y, half_w, SCORE_ROW_H,
                    "TRUST", card.get("trust"), text_color)
    draw_score_cell(c, x + half_w, y, half_w, SCORE_ROW_H,
                    "BUDGET", card.get("budget"), text_color)

    if has_delay:
        draw_score_cell(c, x, y + 2*SCORE_ROW_H, half_w, SCORE_ROW_H,
                        "DELAY", card.get("delay"), text_color)

    # ── Tags (anchored ABOVE score grid) ──
    tags = []
    if card.get("tech_tags"):
        for t in str(card["tech_tags"]).split(","):
            t = t.strip()
            if t:
                tags.append(t)
    if card.get("gov_tags"):
        for t in str(card["gov_tags"]).split(","):
            t = t.strip()
            if t:
                tags.append(t)

    tag_bottom = y + grid_h + 2.5*mm
    if tags:
        tag_str = "  •  ".join(tags)
        c.setFont("Lato-Medium", 12)
        c.setFillColor(text_color)
        tag_lines = wrap_text(c, "• " + tag_str, "Lato-Medium", 12, tw)
        for i, line in enumerate(reversed(tag_lines[:3])):
            c.drawString(x + PAD, tag_bottom + i * 14, line)
        content_floor = tag_bottom + len(tag_lines[:3]) * 14 + 2*mm
    else:
        content_floor = tag_bottom

    # ── Title ──
    title = card["name"].upper()
    title_top = y + CARD_H - PAD
    title_sz, title_lines = fit_title(c, title, tw)

    c.setFillColor(text_color)
    c.setFont("Lato-Black", title_sz)
    line_h = title_sz * 1.15
    for i, line in enumerate(title_lines):
        c.drawString(x + PAD, title_top - (i + 1) * line_h + 2, line)

    title_bottom = title_top - len(title_lines) * line_h - 1.5*mm

    # ── Description (fills space between title and tags) ──
    desc = card.get("description", "")
    if desc:
        avail_h = title_bottom - content_floor
        desc_font_sz = 12
        desc_line_h = 14.5
        desc_lines = wrap_text(c, desc, "Lato-Italic", desc_font_sz, tw)
        max_lines = max(1, int(avail_h / desc_line_h))
        c.setFont("Lato-Italic", desc_font_sz)
        c.setFillColor(text_color)
        for i, line in enumerate(desc_lines[:max_lines]):
            c.drawString(x + PAD, title_bottom - (i + 1) * desc_line_h + 2, line)


# ═══════════════════════════════════════════════════════════════════════════
# EVENT CARD FRONT
# ═══════════════════════════════════════════════════════════════════════════

def draw_event_front(c, x, y, event):
    """Draw an event card front."""
    colors = COLORS["Event"]
    tw = CARD_W - 2 * PAD

    # Background
    draw_rounded_rect(c, x, y, CARD_W, CARD_H, 2*mm, colors["front"], stroke=True)

    # ── Title ──
    title = event["name"].upper()
    title_top = y + CARD_H - PAD
    title_sz, title_lines = fit_title(c, title, tw, sizes=(15, 12.5, 11, 9.5))

    c.setFillColor(white)
    c.setFont("Lato-Black", title_sz)
    line_h = title_sz * 1.15
    for i, line in enumerate(title_lines):
        c.drawString(x + PAD, title_top - (i + 1) * line_h + 2, line)

    title_bottom = title_top - len(title_lines) * line_h - 1*mm

    # ── Option rows (anchored to bottom) ──
    options = event.get("options", [])
    option_area_h = 44 * mm          # was 50mm — freed 6mm for description
    option_h = option_area_h / 3
    option_y_start = y + 1.5*mm

    # ── Description (fills space between title and options) ──
    desc = event.get("description", "")
    desc_font_sz = 11                # was 12
    desc_lines = wrap_text(c, desc, "Lato-Italic", desc_font_sz, tw) if desc else []
    c.setFont("Lato-Italic", desc_font_sz)
    c.setFillColor(Color(1, 1, 1, 0.9))
    desc_line_h = 13                 # was 14.5
    desc_ceiling = option_y_start + option_area_h + 2*mm
    avail_desc_h = title_bottom - desc_ceiling - 2
    max_desc_lines = max(1, int(avail_desc_h / desc_line_h))
    for i, line in enumerate(desc_lines[:max_desc_lines]):
        c.drawString(x + PAD, title_bottom - (i + 1) * desc_line_h + 2, line)

    for i, opt in enumerate(options[:3]):
        oy = option_y_start + (2 - i) * option_h

        # Semi-transparent row background
        c.saveState()
        c.setFillColor(Color(1, 1, 1, 0.12))
        c.roundRect(x + PAD, oy + 1, CARD_W - 2*PAD, option_h - 2, 1.5, fill=1, stroke=0)
        c.restoreState()

        # Row divider line
        if i > 0:
            c.setStrokeColor(Color(1, 1, 1, 0.2))
            c.setLineWidth(0.3)
            c.line(x + PAD, oy + option_h, x + CARD_W - PAD, oy + option_h)

        # Outcome label (wrapped for narrow cards)
        label = opt.get("outcome", "")
        label_lines = wrap_text(c, label, "Lato-Semibold", 11, tw * 0.55)
        c.setFont("Lato-Semibold", 11)
        c.setFillColor(white)
        for li, ll in enumerate(label_lines[:2]):
            c.drawString(x + PAD + 1.5*mm, oy + option_h/2 + 2 - li * 12, ll)

        # Score modifiers
        scores = []
        for key, lbl in [("value", "V"), ("risk", "R"),
                          ("trust", "T"), ("budget", "B"),
                          ("delay", "D")]:
            v = opt.get(key)
            if v:
                try:
                    vi = int(float(v))
                    if vi != 0:
                        sign = "+" if vi > 0 else ""
                        scores.append(f"{lbl}{sign}{vi}")
                except (ValueError, TypeError):
                    pass

        # Special effect
        if opt.get("special"):
            sp = str(opt["special"])
            if len(sp) > 15:
                sp = sp[:14] + "…"
            scores.append(sp)

        mod_font_sz = 10
        mod_line_h = 12
        c.setFont("Lato-Medium", mod_font_sz)
        c.setFillColor(Color(1, 1, 1, 0.8))
        rx = x + CARD_W - PAD - 1.5*mm

        if len(scores) > 3:
            # Split into two lines
            mid = (len(scores) + 1) // 2
            line1 = "  ".join(scores[:mid])
            line2 = "  ".join(scores[mid:])
            c.drawRightString(rx, oy + option_h/2 + mod_line_h/2, line1)
            c.drawRightString(rx, oy + option_h/2 - mod_line_h/2, line2)
        else:
            score_str = "  ".join(scores)
            c.drawRightString(rx, oy + option_h/2 - 3, score_str)


# ═══════════════════════════════════════════════════════════════════════════
# ROLE CARD
# ═══════════════════════════════════════════════════════════════════════════

def draw_role_front(c, x, y, role):
    """Draw the front face of a role card (public side with role name)."""
    colors = COLORS["Role"]
    tw = CARD_W - 2 * PAD

    # Background — light pearl with a subtle border
    draw_rounded_rect(c, x, y, CARD_W, CARD_H, 2*mm, colors["front"], stroke=True)

    # Role name — large, bold, centered vertically
    role_name = role["name"].upper()
    c.setFillColor(colors["text"])

    # Auto-fit the role name
    title_sz, title_lines = fit_title(c, role_name, tw, sizes=(18, 15, 13, 11))
    line_h = title_sz * 1.25
    total_h = len(title_lines) * line_h
    start_y = y + CARD_H / 2 + total_h / 2 - line_h + 2

    c.setFont("Lato-Black", title_sz)
    for i, line in enumerate(title_lines):
        lw = c.stringWidth(line, "Lato-Black", title_sz)
        c.drawString(x + (CARD_W - lw) / 2, start_y - i * line_h, line)


def draw_role_back(c, x, y, role):
    """Draw the back face of a role card (secret goal side)."""
    colors = COLORS["Role"]
    tw = CARD_W - 2 * PAD

    # Background — same light pearl
    draw_rounded_rect(c, x, y, CARD_W, CARD_H, 2*mm, colors["front"], stroke=True)

    text_color = colors["text"]
    cx = x + CARD_W / 2
    cur_y = y + CARD_H - PAD

    # "KEEP THIS A SECRET FROM YOUR PEERS" header
    c.setFont("Lato-Black", 10)
    c.setFillColor(text_color)
    line1 = "KEEP THIS A SECRET"
    line2 = "FROM YOUR PEERS"
    c.drawCentredString(cx, cur_y - 12, line1)
    c.drawCentredString(cx, cur_y - 24, line2)

    cur_y -= 38

    # Thin separator
    c.setStrokeColor(HexColor("#00000020"))
    c.setLineWidth(0.4)
    c.line(x + PAD, cur_y, x + CARD_W - PAD, cur_y)

    cur_y -= 16

    # "Your personal goal is to..."
    c.setFont("Lato-Italic", 10)
    c.setFillColor(text_color)
    c.drawCentredString(cx, cur_y, "Your personal goal is to...")

    cur_y -= 22

    # SECRET GOAL — large bold
    goal = role["goal"].upper()
    goal_sz, goal_lines = fit_title(c, goal, tw, sizes=(14, 12, 10.5, 9))
    c.setFont("Lato-Black", goal_sz)
    c.setFillColor(text_color)
    goal_line_h = goal_sz * 1.2
    for i, line in enumerate(goal_lines):
        lw = c.stringWidth(line, "Lato-Black", goal_sz)
        c.drawString(x + (CARD_W - lw) / 2, cur_y - i * goal_line_h, line)

    cur_y -= len(goal_lines) * goal_line_h + 14

    # Thin separator
    c.setStrokeColor(HexColor("#00000020"))
    c.line(x + PAD, cur_y, x + CARD_W - PAD, cur_y)

    cur_y -= 16

    # "Your personal score is obtained with the following formula:"
    c.setFont("Lato", 9)
    c.setFillColor(text_color)
    intro_lines = wrap_text(c, "Your personal score is obtained with the following formula:", "Lato", 9, tw)
    for i, line in enumerate(intro_lines):
        lw = c.stringWidth(line, "Lato", 9)
        c.drawString(x + (CARD_W - lw) / 2, cur_y - i * 12, line)

    cur_y -= len(intro_lines) * 12 + 12

    # FORMULA — bold, prominent
    formula = role["formula"]
    formula_sz = 12
    formula_lines = wrap_text(c, formula, "Lato-Bold", formula_sz, tw)
    c.setFont("Lato-Bold", formula_sz)
    c.setFillColor(text_color)
    for i, line in enumerate(formula_lines):
        lw = c.stringWidth(line, "Lato-Bold", formula_sz)
        c.drawString(x + (CARD_W - lw) / 2, cur_y - i * 15, line)

    cur_y -= len(formula_lines) * 15 + 10

    # DESCRIPTION — smaller italic explainer (if present)
    desc = role.get("description", "")
    if desc:
        c.setFont("Lato-Italic", 8)
        c.setFillColor(text_color)
        desc_lines = wrap_text(c, desc, "Lato-Italic", 8, tw)
        for i, line in enumerate(desc_lines):
            lw = c.stringWidth(line, "Lato-Italic", 8)
            c.drawString(x + (CARD_W - lw) / 2, cur_y - i * 10, line)


# ═══════════════════════════════════════════════════════════════════════════
# CARD BACK
# ═══════════════════════════════════════════════════════════════════════════

def draw_card_back(c, x, y, deck_type, category=""):
    """Draw the back face of a card."""
    colors = COLORS[deck_type]

    # Background
    draw_rounded_rect(c, x, y, CARD_W, CARD_H, 2*mm, colors["back"], stroke=True)

    cx = x + CARD_W / 2
    cy = y + CARD_H / 2

    # Icon
    draw_icon(c, deck_type, cx, cy + 12*mm, size=8*mm)

    # Deck label
    c.setFont("Lato-Black", 18)
    c.setFillColor(colors["text_back"])
    c.drawCentredString(cx, cy - 4*mm, deck_type.upper())

    # Category
    if category:
        c.setFont("Lato-Medium", 15)
        c.setFillColor(Color(1, 1, 1, 0.75))
        c.drawCentredString(cx, cy - 18*mm, category.upper())


# ═══════════════════════════════════════════════════════════════════════════
# DATA EXTRACTION FROM EXCEL
# ═══════════════════════════════════════════════════════════════════════════

def get_merged_val(ws, row, col):
    """Get value accounting for merged cells."""
    cell = ws.cell(row=row, column=col)
    for mr in ws.merged_cells.ranges:
        if cell.coordinate in mr:
            return ws.cell(row=mr.min_row, column=mr.min_col).value
    return cell.value


def read_standard_deck(wb, sheet_name, has_delay=False):
    """Read a standard deck (Initiative, Model, Data, Mitigation)."""
    ws = wb[sheet_name]
    cards = []
    for r in range(6, ws.max_row + 1):
        name = ws.cell(row=r, column=2).value
        if not name or not str(name).strip():
            continue
        card = {
            "name": str(name).strip(),
            "category": str(ws.cell(row=r, column=3).value or "").strip(),
            "description": str(ws.cell(row=r, column=4 if "Initiative" in sheet_name else 3).value or "").strip(),
            "tech_tags": str(ws.cell(row=r, column=5 if "Initiative" in sheet_name else 4).value or "").strip(),
            "gov_tags": str(ws.cell(row=r, column=6 if "Initiative" in sheet_name else 5).value or "").strip(),
        }

        if "Initiative" in sheet_name:
            card["description"] = str(ws.cell(row=r, column=4).value or "").strip()
            card["tech_tags"] = str(ws.cell(row=r, column=5).value or "").strip()
            card["gov_tags"] = str(ws.cell(row=r, column=6).value or "").strip()
            card["value"]  = ws.cell(row=r, column=7).value
            card["risk"]   = ws.cell(row=r, column=8).value
            card["trust"]  = ws.cell(row=r, column=9).value
            card["budget"] = ws.cell(row=r, column=10).value
        else:
            card["description"] = str(ws.cell(row=r, column=3).value or "").strip()
            card["tech_tags"] = str(ws.cell(row=r, column=4).value or "").strip()
            card["gov_tags"] = str(ws.cell(row=r, column=5).value or "").strip()
            card["value"]  = ws.cell(row=r, column=6).value
            card["risk"]   = ws.cell(row=r, column=7).value
            card["trust"]  = ws.cell(row=r, column=8).value
            card["budget"] = ws.cell(row=r, column=9).value
            if has_delay:
                card["delay"] = ws.cell(row=r, column=10).value

        cards.append(card)
    return cards


def read_events(wb):
    """Read the event deck, grouping 3 rows per event."""
    ws = wb["Stakeholder & Event Deck "]
    events = []
    r = 6
    while r <= ws.max_row:
        num = get_merged_val(ws, r, 1)
        name = get_merged_val(ws, r, 2)
        if not name or not str(name).strip():
            r += 1
            continue

        event = {
            "name": str(name).strip(),
            "category": str(get_merged_val(ws, r, 3) or "").strip(),
            "description": str(get_merged_val(ws, r, 4) or "").strip(),
            "options": [],
        }

        for offset in range(3):
            if r + offset > ws.max_row:
                break
            opt = {
                "outcome": str(ws.cell(row=r+offset, column=5).value or "").strip(),
                "option_letter": str(ws.cell(row=r+offset, column=6).value or "").strip(),
                "value":   ws.cell(row=r+offset, column=7).value,
                "risk":    ws.cell(row=r+offset, column=8).value,
                "trust":   ws.cell(row=r+offset, column=9).value,
                "budget":  ws.cell(row=r+offset, column=10).value,
                "delay":   ws.cell(row=r+offset, column=11).value,
                "special": ws.cell(row=r+offset, column=12).value,
            }
            event["options"].append(opt)

        events.append(event)
        r += 3

    return events


def read_roles(wb):
    """Read the role cards sheet."""
    ws = wb["Role Cards"]
    roles = []
    for r in range(6, ws.max_row + 1):
        name = ws.cell(row=r, column=3).value
        if not name or not str(name).strip():
            continue
        role = {
            "name": str(name).strip(),
            "goal": str(ws.cell(row=r, column=4).value or "").strip(),
            "formula": str(ws.cell(row=r, column=5).value or "").strip(),
            "description": str(ws.cell(row=r, column=6).value or "").strip(),
        }
        roles.append(role)
    return roles


# ═══════════════════════════════════════════════════════════════════════════
# PDF GENERATION
# ═══════════════════════════════════════════════════════════════════════════

def mirror_index(i):
    """Mirror card index for duplex back page: reverse column order within each row."""
    row_idx = i // COLS
    col_idx = i % COLS
    mirror_col = COLS - 1 - col_idx
    return row_idx * COLS + mirror_col


def generate_standard_deck_pdf(cards, deck_type, output_path, category_key="category"):
    """Generate a PDF with front + back pages for a standard deck."""
    c = canvas.Canvas(str(output_path), pagesize=landscape(A4))
    c.setTitle(f"Boardroom — {deck_type} Deck")
    c.setAuthor("Boardroom: License to Operate")

    pages = math.ceil(len(cards) / CARDS_PER_PAGE)

    for page_idx in range(pages):
        start = page_idx * CARDS_PER_PAGE
        batch = cards[start:start + CARDS_PER_PAGE]

        # ── Front page ──
        draw_cut_lines(c)
        for i, card in enumerate(batch):
            x, y = POSITIONS[i]
            draw_standard_front(c, x, y, card, deck_type)
        c.showPage()

        # ── Back page (mirrored horizontally for duplex) ──
        draw_cut_lines(c)
        for i, card in enumerate(batch):
            mi = mirror_index(i)
            x, y = POSITIONS[mi]
            cat = card.get(category_key, "") if deck_type in ("Initiative", "Event") else ""
            draw_card_back(c, x, y, deck_type, cat)
        c.showPage()

    c.save()
    print(f"  ✓ {deck_type}: {len(cards)} cards → {pages} sheets → {output_path.name}")


def generate_event_deck_pdf(events, output_path):
    """Generate the event deck PDF."""
    c = canvas.Canvas(str(output_path), pagesize=landscape(A4))
    c.setTitle("Boardroom — Event Deck")
    c.setAuthor("Boardroom: License to Operate")

    pages = math.ceil(len(events) / CARDS_PER_PAGE)

    for page_idx in range(pages):
        start = page_idx * CARDS_PER_PAGE
        batch = events[start:start + CARDS_PER_PAGE]

        # Front
        draw_cut_lines(c)
        for i, event in enumerate(batch):
            x, y = POSITIONS[i]
            draw_event_front(c, x, y, event)
        c.showPage()

        # Back (mirrored)
        draw_cut_lines(c)
        for i, event in enumerate(batch):
            mi = mirror_index(i)
            x, y = POSITIONS[mi]
            draw_card_back(c, x, y, "Event", event.get("category", ""))
        c.showPage()

    c.save()
    print(f"  ✓ Event: {len(events)} cards → {pages} sheets → {output_path.name}")


def generate_role_deck_pdf(roles, output_path):
    """Generate the role deck PDF. Front = role name, Back = secret goal."""
    c = canvas.Canvas(str(output_path), pagesize=landscape(A4))
    c.setTitle("Boardroom — Role Cards")
    c.setAuthor("Boardroom: License to Operate")

    pages = math.ceil(len(roles) / CARDS_PER_PAGE)

    for page_idx in range(pages):
        start = page_idx * CARDS_PER_PAGE
        batch = roles[start:start + CARDS_PER_PAGE]

        # Front — role name
        draw_cut_lines(c)
        for i, role in enumerate(batch):
            x, y = POSITIONS[i]
            draw_role_front(c, x, y, role)
        c.showPage()

        # Back — secret goal (mirrored for duplex)
        draw_cut_lines(c)
        for i, role in enumerate(batch):
            mi = mirror_index(i)
            x, y = POSITIONS[mi]
            draw_role_back(c, x, y, role)
        c.showPage()

    c.save()
    print(f"  ✓ Role: {len(roles)} cards → {pages} sheets → {output_path.name}")


def merge_pdfs(pdf_paths, output_path):
    """Merge multiple PDFs into one."""
    writer = PdfWriter()
    for p in pdf_paths:
        reader = PdfReader(str(p))
        for page in reader.pages:
            writer.add_page(page)
    with open(str(output_path), "wb") as f:
        writer.write(f)
    print(f"  ✓ Combined: {sum(len(PdfReader(str(p)).pages) for p in pdf_paths)} pages → {output_path.name}")


# ═══════════════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════════════

def main():
    # Parse arguments
    xlsx_path = sys.argv[1] if len(sys.argv) > 1 else None
    output_dir = Path(sys.argv[2]) if len(sys.argv) > 2 else Path("cards")

    # Auto-detect xlsx if not provided
    if not xlsx_path:
        candidates = list(Path(".").glob("Sample_Cards*.xlsx")) + \
                     list(Path(".").glob("*Cards*.xlsx"))
        if candidates:
            xlsx_path = str(sorted(candidates)[-1])  # latest version
        else:
            print("ERROR: No .xlsx card file found. Provide path as argument.")
            sys.exit(1)

    print(f"\n{'='*60}")
    print(f"  BOARDROOM: LICENSE TO OPERATE — Card Generator")
    print(f"{'='*60}")
    print(f"  Input:  {xlsx_path}")
    print(f"  Output: {output_dir}/")
    print(f"{'='*60}\n")

    output_dir.mkdir(parents=True, exist_ok=True)

    # Load workbook
    wb = load_workbook(xlsx_path)

    # Read all decks
    print("Reading card data...")
    initiatives = read_standard_deck(wb, "Initiative Deck")
    models      = read_standard_deck(wb, "Model Deck")
    data_cards  = read_standard_deck(wb, "Data Deck")
    mitigations = read_standard_deck(wb, "Mitigation Deck", has_delay=True)
    events      = read_events(wb)
    roles       = read_roles(wb)

    print(f"  Initiative: {len(initiatives)} cards")
    print(f"  Model:      {len(models)} cards")
    print(f"  Data:       {len(data_cards)} cards")
    print(f"  Mitigation: {len(mitigations)} cards")
    print(f"  Event:      {len(events)} cards")
    print(f"  Role:       {len(roles)} cards")
    print()

    # Generate PDFs
    print("Generating PDFs...")
    deck_files = []

    p = output_dir / "Cards_Initiative.pdf"
    generate_standard_deck_pdf(initiatives, "Initiative", p)
    deck_files.append(p)

    p = output_dir / "Cards_Model.pdf"
    generate_standard_deck_pdf(models, "Model", p)
    deck_files.append(p)

    p = output_dir / "Cards_Data.pdf"
    generate_standard_deck_pdf(data_cards, "Data", p)
    deck_files.append(p)

    p = output_dir / "Cards_Mitigation.pdf"
    generate_standard_deck_pdf(mitigations, "Mitigation", p)
    deck_files.append(p)

    p = output_dir / "Cards_Event.pdf"
    generate_event_deck_pdf(events, p)
    deck_files.append(p)

    p = output_dir / "Cards_Role.pdf"
    generate_role_deck_pdf(roles, p)
    deck_files.append(p)

    # Merge all
    all_path = output_dir / "Cards_ALL.pdf"
    merge_pdfs(deck_files, all_path)

    print(f"\n{'='*60}")
    print(f"  Done! All PDFs in: {output_dir}/")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    main()
