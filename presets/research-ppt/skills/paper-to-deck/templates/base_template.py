#!/usr/bin/env python3
"""Base template for academic paper PPT generation.
Provides reusable helper functions for python-pptx slide creation.

Usage:
  1. Copy this file's content as the header of your generate_ppt.py script
  2. Customize colors in the theme section
  3. Call helper functions to build slides
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

# ══════════════════════════════════════════════════
# COLOR THEMES
# ══════════════════════════════════════════════════

THEMES = {
    "blue": {
        "NAVY":  RGBColor(0x1A, 0x36, 0x5D),
        "DB":    RGBColor(0x2C, 0x5F, 0x8A),
        "MB":    RGBColor(0x3D, 0x7A, 0xB5),
        "LB":    RGBColor(0xB8, 0xD4, 0xE8),
        "VL":    RGBColor(0xED, 0xF4, 0xFA),
        "AC":    RGBColor(0xC4, 0x9A, 0x6C),
    },
    "green": {
        "NAVY":  RGBColor(0x1A, 0x3D, 0x2E),
        "DB":    RGBColor(0x2C, 0x5F, 0x42),
        "MB":    RGBColor(0x3D, 0x8A, 0x5F),
        "LB":    RGBColor(0xB8, 0xE0, 0xCC),
        "VL":    RGBColor(0xED, 0xFA, 0xF2),
        "AC":    RGBColor(0xC4, 0xA0, 0x6C),
    },
    "red": {
        "NAVY":  RGBColor(0x4A, 0x1A, 0x1A),
        "DB":    RGBColor(0x7A, 0x2C, 0x2C),
        "MB":    RGBColor(0x9A, 0x3D, 0x3D),
        "LB":    RGBColor(0xE8, 0xB8, 0xB8),
        "VL":    RGBColor(0xFA, 0xED, 0xED),
        "AC":    RGBColor(0xC4, 0x9A, 0x6C),
    },
}

# Common colors (shared across themes)
W   = RGBColor(0xFF, 0xFF, 0xFF)   # White
D   = RGBColor(0x2D, 0x2D, 0x2D)   # Dark text
M   = RGBColor(0x55, 0x55, 0x55)   # Medium text
L   = RGBColor(0x99, 0x99, 0x99)   # Light text
SEPA = RGBColor(0xE0, 0xE0, 0xE0)  # Separator line
GR   = RGBColor(0x4A, 0x8C, 0x6F)  # Green accent
RD   = RGBColor(0xA0, 0x4A, 0x4A)  # Red accent

# ══════════════════════════════════════════════════
# INITIALIZATION
# ══════════════════════════════════════════════════

def create_presentation(theme_name="blue"):
    """Create a widescreen presentation with theme colors loaded."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    theme = THEMES.get(theme_name, THEMES["blue"])
    return prs, theme

# ══════════════════════════════════════════════════
# SHAPE HELPERS
# ══════════════════════════════════════════════════

def bg(slide, color=W):
    """Set slide background color."""
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color

def rect(slide, left, top, width, height, color):
    """Add a filled rectangle with no border."""
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()
    return sh

def rrect(slide, left, top, width, height, color):
    """Add a filled rounded rectangle with no border."""
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()
    return sh

# ══════════════════════════════════════════════════
# TEXT HELPERS
# ══════════════════════════════════════════════════

def txt(slide, left, top, width, height, text, sz=18, bold=False, c=D,
        align=PP_ALIGN.LEFT, name='微软雅黑'):
    """Add a single-line text box."""
    x = slide.shapes.add_textbox(left, top, width, height)
    tf = x.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(sz)
    p.font.bold = bold
    p.font.color.rgb = c
    p.font.name = name
    p.alignment = align
    return x

def mtxt(slide, left, top, width, height, text, sz=18, bold=False, c=D,
         align=PP_ALIGN.LEFT, sp=4, name='微软雅黑'):
    """Add a multi-line text box (split by \\n)."""
    x = slide.shapes.add_textbox(left, top, width, height)
    tf = x.text_frame
    tf.word_wrap = True
    for i, ln in enumerate(text.split('\n')):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = ln
        p.font.size = Pt(sz)
        p.font.bold = bold
        p.font.color.rgb = c
        p.font.name = name
        p.alignment = align
        p.space_after = Pt(sp)
    return x

# ══════════════════════════════════════════════════
# IMAGE HELPER
# ══════════════════════════════════════════════════

def pic(slide, path, left, top, w=None, h=None):
    """Add an image (with existence check)."""
    if not os.path.exists(path):
        return None
    if w and h:
        return slide.shapes.add_picture(path, left, top, w, h)
    elif w:
        return slide.shapes.add_picture(path, left, top, width=w)
    elif h:
        return slide.shapes.add_picture(path, left, top, height=h)
    return slide.shapes.add_picture(path, left, top)

# ══════════════════════════════════════════════════
# NAVIGATION ELEMENTS
# ══════════════════════════════════════════════════

def topbar(slide, color):
    """Top navigation bar (thin line)."""
    rect(slide, Inches(0), Inches(0), slide.slide_width, Inches(0.05), color)

def botbar(slide, color):
    """Bottom navigation bar."""
    rect(slide, Inches(0), Inches(7.35), slide.slide_width, Inches(0.15), color)

def snum(slide, n, total, color=None):
    """Page number (bottom right)."""
    if color is None:
        color = L
    txt(slide, Inches(12.0), Inches(7.05), Inches(1.0), Inches(0.3),
        f"{n}/{total}", sz=9, c=color, align=PP_ALIGN.RIGHT)

# ══════════════════════════════════════════════════
# SLIDE TEMPLATES
# ══════════════════════════════════════════════════

def header(slide, title, sub="", t=None):
    """Standard content page header with top/bottom bars."""
    NAVY = t["NAVY"] if t else DB
    MB = t["MB"] if t else MB
    topbar(slide, MB)
    botbar(slide, NAVY)
    rect(slide, Inches(0.6), Inches(0.45), Inches(0.06), Inches(0.55), MB)
    txt(slide, Inches(0.9), Inches(0.4), Inches(11.5), Inches(0.6),
        title, sz=24, bold=True, c=t["DB"] if t else DB)
    if sub:
        txt(slide, Inches(0.9), Inches(0.92), Inches(11.5), Inches(0.28),
            sub, sz=12, c=L)
    rect(slide, Inches(0.6), Inches(1.3), Inches(12.1), Inches(0.012), SEPA)

def section_divider(slide, num, title_cn, title_en, t):
    """Section divider slide (dark background)."""
    NAVY = t["NAVY"]
    AC = t["AC"]
    LB = t["LB"]
    bg(slide, NAVY)
    rect(slide, Inches(0), Inches(0), slide.slide_width, Inches(0.08), AC)
    rect(slide, Inches(0), Inches(7.42), slide.slide_width, Inches(0.08), AC)
    # Large number
    txt(slide, Inches(1.0), Inches(1.5), Inches(3.0), Inches(2.5),
        f"0{num}", sz=96, bold=True, c=LB, align=PP_ALIGN.LEFT, name='Georgia')
    # Divider
    rect(slide, Inches(1.0), Inches(4.0), Inches(2.0), Inches(0.03), AC)
    # Title
    txt(slide, Inches(1.0), Inches(4.3), Inches(11.0), Inches(0.8),
        title_cn, sz=36, bold=True, c=W)
    txt(slide, Inches(1.0), Inches(5.1), Inches(11.0), Inches(0.5),
        title_en, sz=16, c=LB)

# ══════════════════════════════════════════════════
# TABLE HELPER
# ══════════════════════════════════════════════════

def make_table(slide, left, top, col_widths, headers, rows,
               hdr_c=None, alt1=None, alt2=None, hdr_sz=11, row_sz=10, t=None):
    """Draw a table-like layout using rectangles and textboxes."""
    if hdr_c is None:
        hdr_c = t["NAVY"] if t else NAVY
    if alt1 is None:
        alt1 = VL
    if alt2 is None:
        alt2 = W

    cx = [left]
    for cw in col_widths:
        cx.append(cx[-1] + cw)

    # Header
    for j, (hdr, cw) in enumerate(zip(headers, col_widths)):
        rect(slide, cx[j], top, cw - Inches(0.02), Inches(0.38), hdr_c)
        txt(slide, cx[j], top + Inches(0.04), cw - Inches(0.02), Inches(0.3),
            hdr, sz=hdr_sz, bold=True, c=W, align=PP_ALIGN.CENTER)

    # Rows
    for i, row in enumerate(rows):
        y = top + Inches(0.40) + i * Inches(0.40)
        for j, (val, cw) in enumerate(zip(row, col_widths)):
            rc = alt1 if i % 2 == 0 else alt2
            rect(slide, cx[j], y, cw - Inches(0.02), Inches(0.38), rc)
            txt(slide, cx[j] + Inches(0.05), y + Inches(0.04), cw - Inches(0.1), Inches(0.3),
                str(val), sz=row_sz, c=D, align=PP_ALIGN.CENTER)
