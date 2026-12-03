"""Builds Retrokit_Digital_Business.pptx in the RetroKit website theme (dark green + gold)."""
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION
from pptx.oxml.ns import qn
from lxml import etree
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
A = lambda n: os.path.join(HERE, 'assets', n)
OUT = os.path.join(HERE, '..', 'Retrokit_Digital_Business.pptx')

def rgb(h): return RGBColor.from_string(h)
NIGHT, SURF, SURF2, LINE = '0B1512', '111E19', '172A22', '2A3F34'
CREAM, DIM, MUTED = 'F4F1E6', 'B9C2BA', '7C897F'
GOLD, GOLDB, RED, PITCH, INK = 'E0AE2F', 'FFD35A', 'C1432B', '143A2B', '1A1204'
HEAD, BODY = 'Impact', 'Calibri'
FOOT = 'Illustrative business proposal — assumptions are for classroom/project purposes'
TOTAL = 18

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]


# ---------- helpers ----------
def new_slide(bg=NIGHT):
    s = prs.slides.add_slide(BLANK)
    s.background.fill.solid(); s.background.fill.fore_color.rgb = rgb(bg)
    return s

def set_alpha(shape, opacity):
    sf = shape._element.spPr.find(qn('a:solidFill'))
    a = etree.SubElement(sf[0], qn('a:alpha')); a.set('val', str(int(opacity * 1000)))

def box(s, x, y, w, h, fill=SURF, line=LINE, radius=0.05, shape=MSO_SHAPE.ROUNDED_RECTANGLE, lw=0.75, opacity=None, name=None):
    sh = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE: sh.adjustments[0] = radius
    sh.shadow.inherit = False
    if fill is None: sh.fill.background()
    else:
        sh.fill.solid(); sh.fill.fore_color.rgb = rgb(fill)
        if opacity is not None: set_alpha(sh, opacity)
    if line is None: sh.line.fill.background()
    else:
        sh.line.color.rgb = rgb(line); sh.line.width = Pt(lw)
    if name: sh.name = name
    return sh

def _style_run(r, size, color, bold, font, italic):
    r.font.size = Pt(size); r.font.bold = bold; r.font.italic = italic; r.font.name = font
    r.font.color.rgb = rgb(color)

def tx(s, x, y, w, h, paras, size=16, color=CREAM, bold=False, font=BODY, align='l', anchor='t',
       after=0, italic=False, bullets=False, line=None, name=None):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {'t': MSO_ANCHOR.TOP, 'm': MSO_ANCHOR.MIDDLE, 'b': MSO_ANCHOR.BOTTOM}[anchor]
    if not isinstance(paras, list): paras = [paras]
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = {'l': PP_ALIGN.LEFT, 'c': PP_ALIGN.CENTER, 'r': PP_ALIGN.RIGHT}[align]
        if after: para.space_after = Pt(after)
        if line: para.line_spacing = line
        runs = p if isinstance(p, list) else [(p, {})]
        for t, o in runs:
            r = para.add_run(); r.text = t
            _style_run(r, o.get('size', size), o.get('color', color), o.get('bold', bold), o.get('font', font), o.get('italic', italic))
        if bullets:
            pPr = para._p.get_or_add_pPr()
            pPr.set('marL', '228600'); pPr.set('indent', '-228600')
            bc = etree.SubElement(pPr, qn('a:buClr')); c = etree.SubElement(bc, qn('a:srgbClr')); c.set('val', GOLD)
            bu = etree.SubElement(pPr, qn('a:buChar')); bu.set('char', '•')
    if name: tb.name = name
    return tb

def pic(s, fn, x, y, w=None, h=None, rot=0, name=None):
    iw, ih = Image.open(A(fn)).size
    if w is None: w = h * iw / ih
    if h is None: h = w * ih / iw
    p = s.shapes.add_picture(A(fn), Inches(x), Inches(y), Inches(w), Inches(h))
    p.rotation = rot
    if name: p.name = name
    return p

def circle_num(s, x, y, d, label, fill=GOLD, color=INK, size=16):
    c = box(s, x, y, d, d, fill=fill, line=None, shape=MSO_SHAPE.OVAL)
    tf = c.text_frame; tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = label; _style_run(r, size, color, False, HEAD, False)
    return c

def frame(n, kicker, title, lead=None, footer=FOOT, lead_size=17):
    s = new_slide()
    tx(s, 0.6, 0.42, 1.2, 0.3, kicker, size=16, color=GOLD, font=HEAD, name='Kicker')
    tx(s, 0.6, 0.72, 10.6, 0.8, title, size=38, color=CREAM, font=HEAD, name='Title')
    pic(s, 'logo_dark_compact.png', 10.75, 0.5, w=1.98, name='Logo')
    if lead: tx(s, 0.6, 1.42, 12.1, 0.4, lead, size=lead_size, color=DIM, name='Lead')
    tx(s, 0.6, 7.03, 10.5, 0.25, footer, size=10, color=MUTED, name='Footer')
    tx(s, 11.73, 7.03, 1.0, 0.25, f'{n:02d} / {TOTAL}', size=10, color=MUTED, align='r', name='Page')
    return s

def card(s, x, y, w, h, fill=SURF, line=LINE):
    return box(s, x, y, w, h, fill=fill, line=line, radius=0.045)

def label(s, x, y, w, text, color=GOLD, size=13):
    return tx(s, x, y, w, 0.3, text.upper(), size=size, color=color, font=BODY, bold=True)

def set_cell_border(cell, color=LINE, w=9525):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ('a:lnL', 'a:lnR', 'a:lnT'):
        ln = etree.Element(qn(tag), w='0'); etree.SubElement(ln, qn('a:noFill')); tcPr.insert(0, ln)
    ln = etree.Element(qn('a:lnB'), w=str(w)); sf = etree.SubElement(ln, qn('a:solidFill'))
    c = etree.SubElement(sf, qn('a:srgbClr')); c.set('val', color)
    tcPr.insert(3, ln)

def table(s, x, y, colw, rows, rowh, size=13, hl_col=None, header_fill=PITCH, first_bold=True, last_bold=False, hrow=None):
    nr, nc = len(rows), len(colw)
    gs = s.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(sum(colw)), Inches(rowh * nr))
    tbl = gs.table
    tblPr = tbl._tbl.tblPr
    tblPr.set('firstRow', '0'); tblPr.set('bandRow', '0')
    sid = tblPr.find(qn('a:tableStyleId'))
    if sid is None: sid = etree.SubElement(tblPr, qn('a:tableStyleId'))
    sid.text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
    for j, w in enumerate(colw): tbl.columns[j].width = Inches(w)
    for i in range(nr): tbl.rows[i].height = Inches(hrow[i] if hrow else rowh)
    for i, r in enumerate(rows):
        for j, t in enumerate(r):
            c = tbl.cell(i, j)
            head = (i == 0)
            lastrow = last_bold and i == nr - 1
            c.fill.solid()
            c.fill.fore_color.rgb = rgb(header_fill if head else (SURF2 if lastrow else (SURF if i % 2 else NIGHT)))
            if hl_col is not None and j == hl_col:
                c.fill.fore_color.rgb = rgb(GOLD if head else '1B2B1C')
            c.margin_left = c.margin_right = Inches(0.14); c.margin_top = c.margin_bottom = Inches(0.05)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = c.text_frame; tf.word_wrap = True
            p = tf.paragraphs[0]; run = p.add_run(); run.text = t
            if head:
                col = INK if (hl_col is not None and j == hl_col) else GOLD
                _style_run(run, size, col, True, BODY, False)
            else:
                bold = (first_bold and j == 0) or lastrow or (hl_col is not None and j == hl_col)
                col = GOLDB if (lastrow or (hl_col is not None and j == hl_col)) else (CREAM if j == 0 else DIM)
                _style_run(run, size, col, bold, BODY, False)
            set_cell_border(c)
    return gs

def style_chart_text(chart, size=12):
    chart.font.size = Pt(size); chart.font.name = BODY; chart.font.color.rgb = rgb(DIM)

def axis_style(ax, grid=True, fmt=None, size=12):
    ax.tick_labels.font.size = Pt(size); ax.tick_labels.font.color.rgb = rgb(DIM)
    ax.format.line.color.rgb = rgb(LINE)
    if fmt: ax.tick_labels.number_format = fmt; ax.tick_labels.number_format_is_linked = False
    ax.has_major_gridlines = grid
    if grid: ax.major_gridlines.format.line.color.rgb = rgb(LINE); ax.major_gridlines.format.line.width = Pt(0.5)


