"""Builds Retrokit_Digital_Business_Project_v2.pptx in the RetroKit website theme (dark green + gold)."""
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
OUT = os.path.join(HERE, '..', 'Retrokit_Digital_Business_Project_v2.pptx')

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


# ================= 1. COVER =================
s = new_slide()
c = box(s, 7.9, 1.0, 5.0, 5.0, fill=GOLD, line=None, shape=MSO_SHAPE.OVAL, opacity=12, name='Glow')
c2 = box(s, 8.5, 1.6, 3.8, 3.8, fill=None, line=GOLD, shape=MSO_SHAPE.OVAL, lw=1.25, name='Ring')
pic(s, 'j_arsenal2.png', 7.5, 2.15, h=3.2, rot=-9, name='Jersey Arsenal')
pic(s, 'j_barca.png', 10.3, 2.0, h=3.35, rot=8, name='Jersey Barcelona')
pic(s, 'j_realmadrid2.png', 9.0, 1.45, h=4.3, name='Jersey Real Madrid')
pic(s, 'logo_dark.png', 0.7, 0.6, w=3.9, name='Logo')
tx(s, 0.7, 2.55, 6.5, 0.3, 'DIGITAL BUSINESS PROJECT', size=16, color=GOLD, bold=True)
tx(s, 0.7, 2.95, 6.7, 1.7, 'Designing a Profitable and Feasible E-Business', size=48, font=HEAD, line=0.95, name='Title')
tx(s, 0.7, 4.65, 6.3, 0.6, 'Example concept: an online retro football jersey brand in Bangkok.', size=17, color=DIM)
card(s, 0.7, 5.3, 6.4, 1.5)
tx(s, 0.95, 5.42, 3, 0.28, 'GROUP MEMBERS', size=12, color=GOLD, bold=True)
tx(s, 0.95, 5.75, 3.1, 1.0, ['Paing Htoo Kyaw / 240702404711', 'Thuta Aung / 240702404701', 'Pyae Phyoe Naing / 240702404806'], size=12.5, color=CREAM, after=2)
tx(s, 4.0, 5.75, 3.1, 1.0, ['Htin Lin Aung / 240702404612', 'Kaung Htoo Tint / 240702404707', 'Banyar Kyaw / 250702402653'], size=12.5, color=CREAM, after=2)
tx(s, 0.7, 7.0, 6, 0.25, 'Prepared as a classroom business proposal', size=10, color=MUTED)

# ================= 2. OBJECTIVE =================
s = frame(2, '01', 'Project Objective')
items = [('Create customer value', 'Use digital technologies to solve a clear customer problem and make the buying experience convenient.'),
         ('Generate sustainable profit', 'Show how the business attracts customers, generates revenue, controls costs, and remains financially viable.'),
         ('Remain feasible', 'Demonstrate that the market, technology, operations, finances, and legal/ethical requirements are achievable.')]
for i, (h, t) in enumerate(items):
    x = 0.6 + i * 4.14
    card(s, x, 1.75, 3.85, 2.95)
    circle_num(s, x + 0.3, 2.05, 0.62, f'0{i+1}')
    tx(s, x + 0.3, 2.85, 3.3, 0.4, h, size=20, bold=True)
    tx(s, x + 0.3, 3.35, 3.3, 1.3, t, size=15, color=DIM, line=1.05)
box(s, 0.6, 5.0, 12.13, 1.8, fill=PITCH, line=GOLD, lw=1)
label(s, 0.95, 5.25, 4, 'Key principle')
tx(s, 0.95, 5.65, 8.6, 1.1, 'A good e-business is an idea that customers want, can be implemented realistically, and can generate sustainable profit.', size=22, font=BODY, bold=True, line=1.05)
pic(s, 'j_bayern.png', 10.65, 4.55, h=2.1, rot=6, name='Jersey Bayern')

# ================= 3. CONCEPT =================
s = frame(3, '02', 'Business Concept: RetroKit', 'An online retro and throwback football jersey brand designed for football fans across Thailand.')
card(s, 0.6, 2.05, 5.95, 4.7)
box(s, 0.9, 2.3, 0.2, 0.2, fill=RED, line=None, shape=MSO_SHAPE.OVAL)
tx(s, 1.25, 2.22, 4, 0.4, 'The problem', size=22, font=HEAD, color=CREAM)
tx(s, 0.9, 2.85, 5.4, 3.8, ['Football fans want to relive iconic kits from past eras, but retro jerseys are hard to find locally and often overpriced.',
   'Existing options are inconsistent: resale marketplaces, secondhand pages, or unofficial sellers with unreliable sizing and quality.',
   'RetroKit simplifies the decision: browse by club and era, choose your size, pay digitally, and receive a quality-checked jersey.'],
   size=17, color=DIM, after=12, bullets=True, line=1.05)
card(s, 6.78, 2.05, 5.95, 4.7, fill=SURF2, line=GOLD)
box(s, 7.08, 2.3, 0.2, 0.2, fill=GOLD, line=None, shape=MSO_SHAPE.OVAL)
tx(s, 7.43, 2.22, 4, 0.4, 'The solution', size=22, font=HEAD, color=CREAM)
tx(s, 7.08, 2.85, 3.75, 3.8, ['Curated retro and throwback jerseys from iconic clubs and national teams.',
   'Classic designs with optional name, number, and patch personalization.',
   'Digital ordering through a mobile-friendly website and LINE.',
   'Size guide and quality-grading system for buyer confidence.'],
   size=17, color=CREAM, after=12, bullets=True, line=1.05)
pic(s, 'j_manutd.png', 11.1, 2.95, h=1.65, rot=5, name='Jersey Man Utd')
pic(s, 'j_mancity.png', 10.9, 4.85, h=1.6, rot=-5, name='Jersey Man City')

# ================= 4. VALUE PROPOSITION =================
s = frame(4, '03', 'Value Proposition & Differentiation', 'Why should customers choose RetroKit instead of existing alternatives?')
vp = [('Authentic-style', 'Faithful recreations of iconic current season kits, true to the original design details.'),
      ('Personalized', 'Custom name, number, and club patches added on request.'),
      ('Convenient', 'Mobile ordering, digital payment, scheduled delivery, and LINE customer support.'),
      ('Transparent', 'Every listing shows fabric quality grade, sizing chart, and print type.')]
for i, (h, t) in enumerate(vp):
    x = 0.6 + i * 3.09
    card(s, x, 2.05, 2.85, 2.75)
    circle_num(s, x + 0.25, 2.3, 0.55, f'0{i+1}', size=15)
    tx(s, x + 0.25, 3.0, 2.4, 0.4, h, size=19, bold=True)
    tx(s, x + 0.25, 3.45, 2.4, 1.3, t, size=14, color=DIM, line=1.05)
box(s, 0.6, 5.05, 12.13, 1.75, fill=GOLD, line=None)
tx(s, 0.95, 5.25, 4, 0.3, 'COMPETITIVE ADVANTAGE', size=13, color=INK, bold=True)
tx(s, 0.95, 5.65, 9.0, 1.1, 'RetroKit positions itself between cheap unofficial reproductions and expensive vintage collector resale: nostalgic and well made, but accessible and affordable.', size=19, color=INK, bold=True, line=1.05)
pic(s, 'j_chelsea.png', 10.8, 4.75, h=2.0, rot=-6, name='Jersey Chelsea')

# ================= 5. TARGET MARKET =================
s = frame(5, '04', 'Target Market', 'Primary market: football fans and jersey collectors in Bangkok.')
stats = [('18–40', 'Primary age range'), ('Bangkok', 'Initial service area'), ('฿990', 'Target average order'), ('Mobile-first', 'Buying behavior'), ('Weekly', 'Digital engagement')]
for i, (n, l) in enumerate(stats):
    x = 0.6 + i * 2.46
    card(s, x, 2.0, 2.3, 1.55, fill=SURF2)
    tx(s, x, 2.18, 2.3, 0.75, n, size=34, font=HEAD, color=GOLD, align='c', anchor='m')
    tx(s, x, 3.0, 2.3, 0.4, l, size=13, color=DIM, align='c')
card(s, 0.6, 3.8, 12.13, 3.0)
rows = [('Demographics: ', 'university students, young professionals, supporters’-club members, and vintage sportswear collectors.'),
        ('Lifestyle: ', 'passionate about football culture, active on social media, follow local and international leagues.'),
        ('Purchasing behavior: ', 'comfortable with mobile ordering, QR/PromptPay/card payments, promotions, and reviews.'),
        ('Digital habits: ', 'Instagram, TikTok, Facebook fan groups, LINE, and football forums.'),
        ('Needs: ', 'authentic-feeling designs, correct sizing, fast delivery, fair pricing, and a trustworthy seller reputation.')]
tx(s, 0.95, 4.05, 11.4, 2.7, [[(a, {'bold': True, 'color': GOLD}), (b, {'color': CREAM})] for a, b in rows], size=17, after=12)

# ================= 6. E-BUSINESS MODEL =================
s = frame(6, '05', 'E-Business Model', 'RetroKit uses a B2C direct-to-consumer model with limited-drop releases.')
steps = [('Discover', 'TikTok / Instagram / Google'), ('Order', 'Website / LINE'), ('Pay', 'PromptPay / card / e-wallet'),
         ('Prepare', 'Print & personalize'), ('Deliver', 'Scheduled courier delivery'), ('Retain', 'Reviews / loyalty / drops')]
ln = s.shapes.add_connector(1, Inches(1.2), Inches(2.4), Inches(12.1), Inches(2.4)); ln.line.color.rgb = rgb(GOLD); ln.line.width = Pt(1.5)
for i, (h, t) in enumerate(steps):
    x = 0.6 + i * 2.06
    card(s, x, 2.0, 1.9, 1.95, fill=SURF2 if i % 2 else SURF)
    circle_num(s, x + 0.65, 2.1, 0.6, str(i + 1), size=18)
    tx(s, x, 2.85, 1.9, 0.4, h, size=19, bold=True, align='c')
    tx(s, x + 0.1, 3.27, 1.7, 0.6, t, size=12.5, color=DIM, align='c', line=1.0)
card(s, 0.6, 4.2, 12.13, 2.6)
label(s, 0.95, 4.38, 6, 'Digital infrastructure')
infra = [('E-commerce website: ', 'jersey catalogue, club/era filters, size guide, cart, checkout, delivery scheduling.'),
         ('Social media: ', 'Instagram + TikTok for discovery and drop announcements; Facebook groups for community; LINE for retention.'),
         ('Payment: ', 'PromptPay/QR, credit/debit cards, and selected e-wallets.'),
         ('Fulfillment: ', 'sourcing → quality check → personalization → sealed packaging → scheduled delivery.'),
         ('Customer service: ', 'LINE chat, social DMs, FAQ, and post-purchase support.')]
tx(s, 0.95, 4.75, 11.5, 2.0, [[(a, {'bold': True, 'color': GOLDB}), (b, {})] for a, b in infra], size=16, color=CREAM, after=9)

# ================= 7. PRODUCTS & PRICING =================
s = frame(7, '06', 'Products & Pricing', 'Pricing is designed to balance affordability, perceived value, and contribution margin.')
table(s, 0.6, 2.0, [3.0, 1.5, 1.65, 1.45], [
    ['Product / plan', 'Customer price', 'Variable cost', 'Contribution'],
    ['Premium Special-Edition Jersey', '฿1,490', '฿780', '฿710'],
    ['Personalization Add-on', '฿150', '฿60', '฿90'],
    ['Jersey + Shorts + Socks Bundle', '฿1,690', '฿950', '฿740']], 0.62, size=13.5)
label(s, 0.6, 4.75, 5, 'Special limited kits')
for i, f in enumerate(['s_forlan.png', 's_klose.png', 's_mbappe.png', 's_ronaldo.png']):
    pic(s, f, 0.6 + i * 1.95, 5.1, w=1.55, name=f'Special kit {i+1}')
cards7 = [('Pricing strategy', 'Value-based introductory pricing, then protect margin through personalization add-ons and bundles.'),
          ('Promotions', 'First-order voucher, referral credit, matchday flash sale, and limited-drop pre-order discounts.'),
          ('Expected profit per sale', 'At ฿990 average price and ฿520 variable cost, contribution is approximately ฿470 before fixed costs.')]
for i, (h, t) in enumerate(cards7):
    y = 2.0 + i * 1.62
    card(s, 8.5, y, 4.23, 1.5, fill=SURF2 if i == 2 else SURF, line=GOLD if i == 2 else LINE)
    tx(s, 8.75, y + 0.15, 3.8, 0.3, h, size=16, bold=True, color=GOLDB)
    tx(s, 8.75, y + 0.5, 3.8, 0.95, t, size=13.5, color=CREAM, line=1.0)

# ================= 8. REVENUE MODEL =================
s = frame(8, '07', 'Revenue Model', 'The business earns primarily from jersey sales and personalization/bundle add-ons.')
cd = CategoryChartData(); cd.categories = ['Direct jersey sales', 'Personalization & bundles', 'Fan-club & group orders']; cd.add_series('Revenue mix', (70, 22, 8))
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(0.6), Inches(1.95), Inches(5.7), Inches(4.85), cd); ch = gf.chart
style_chart_text(ch, 13); ch.has_title = False
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
ch.legend.font.size = Pt(13); ch.legend.font.color.rgb = rgb(CREAM)
plot = ch.plots[0]; ser = plot.series[0]
for i, (col, tcol, lab) in enumerate([(GOLD, INK, '70%'), (CREAM, INK, '22%'), (RED, CREAM, '8%')]):
    pt = ser.points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(col)
    pt.format.line.color.rgb = rgb(NIGHT); pt.format.line.width = Pt(2)
    dl = pt.data_label; tf = dl.text_frame; tf.text = lab
    r = tf.paragraphs[0].runs[0]; r.font.size = Pt(20); r.font.bold = True; r.font.name = HEAD; r.font.color.rgb = rgb(tcol)
hs = plot._element.find(qn('c:holeSize'))
if hs is None: hs = etree.SubElement(plot._element, qn('c:holeSize'))
hs.set('val', '62')
tx(s, 2.45, 3.55, 2.0, 0.6, 'Revenue mix', size=16, font=HEAD, color=CREAM, align='c')
logic = [('Primary revenue', 'customers purchase individual jerseys directly through the RetroKit digital storefront.'),
         ('Recurring revenue', 'new club drops and seasonal releases increase repeat purchases and retention.'),
         ('Secondary revenue', 'supporters’-club group orders, corporate/futsal team orders, and matchday pop-up sales.'),
         ('Future option', 'limited-edition collector drops or artist collaborations, without making the core model dependent on it.')]
for i, (h, t) in enumerate(logic):
    y = 1.95 + i * 1.23
    card(s, 6.6, y, 6.13, 1.13)
    tx(s, 6.85, y + 0.12, 5.7, 0.3, h.upper(), size=12.5, bold=True, color=GOLD)
    tx(s, 6.85, y + 0.42, 5.7, 0.7, t[0].upper() + t[1:], size=14, color=CREAM, line=1.0)

# ================= 9. COST STRUCTURE =================
s = frame(9, '08', 'Cost Structure', 'Major costs are separated into variable costs per jersey and monthly fixed operating costs.')
table(s, 0.6, 1.95, [4.0, 1.85], [['Variable cost per jersey', 'Estimate'], ['Blank jersey / fabric sourcing', '฿350'], ['Printing / personalization', '฿90'],
      ['Packaging & delivery', '฿50'], ['Payment processing / transaction', '฿30'], ['Total variable cost', '฿520']], 0.4, size=13, last_bold=True)
table(s, 6.85, 1.95, [4.0, 1.88], [['Monthly fixed cost', 'Estimate'], ['Warehouse / storage space', '฿20,000'], ['Labor / operations', '฿40,000'],
      ['Digital advertising', '฿25,000'], ['Website / software', '฿6,000'], ['Admin / utilities / contingency', '฿9,000'], ['Total fixed cost', '฿100,000']], 0.4, size=13, last_bold=True)
label(s, 0.6, 5.0, 6, 'Cost-control priorities')
cc = ['Use standardized size templates and bulk fabric sourcing to control unit costs.',
      'Batch printing runs and drop-based ordering can lower unsold-stock waste.',
      'Schedule delivery windows to reduce failed deliveries and courier cost.',
      'Track advertising cost per acquired customer and stop low-performing campaigns.']
for i, t in enumerate(cc):
    x = 0.6 + i * 3.09
    card(s, x, 5.4, 2.95, 1.45, fill=SURF2)
    tx(s, x + 0.2, 5.52, 2.6, 1.25, t, size=13, color=CREAM, line=1.0)

# ================= 10. PROFITABILITY =================
s = frame(10, '09', 'Monthly Profitability Projection', 'Illustrative base case: 700 jerseys sold per month.')
kp = [('฿693,000', 'Monthly revenue'), ('฿364,000', 'Variable costs'), ('฿100,000', 'Fixed costs'), ('฿229,000', 'Estimated profit')]
for i, (n, l) in enumerate(kp):
    x = 0.6 + i * 3.077; hi = (i == 3)
    box(s, x, 1.95, 2.9, 1.4, fill=GOLD if hi else SURF2, line=None if hi else LINE, radius=0.06)
    tx(s, x, 2.1, 2.9, 0.7, n, size=34, font=HEAD, color=INK if hi else GOLD, align='c', anchor='m')
    tx(s, x, 2.85, 2.9, 0.35, l, size=14, color=INK if hi else DIM, align='c', bold=hi)
cd = CategoryChartData(); cd.categories = ['Revenue', 'Variable costs', 'Fixed costs', 'Profit']; cd.add_series('Baht per month', (693000, 364000, 100000, 229000))
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(3.6), Inches(6.9), Inches(3.3), cd); ch = gf.chart
style_chart_text(ch); ch.has_legend = False; ch.has_title = False
pl = ch.plots[0]; pl.gap_width = 55; pl.has_data_labels = True
dl = pl.data_labels; dl.number_format = '฿#,##0'; dl.number_format_is_linked = False; dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(13); dl.font.bold = True; dl.font.color.rgb = rgb(CREAM)
for i, col in enumerate([GOLD, RED, MUTED, GOLDB]):
    pt = pl.series[0].points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(col)
axis_style(ch.category_axis, grid=False, size=13); axis_style(ch.value_axis, fmt='฿#,##0', size=11)
ch.value_axis.maximum_scale = 800000; ch.value_axis.major_unit = 200000
card(s, 7.8, 3.6, 4.93, 3.3, fill=SURF2)
label(s, 8.05, 3.8, 4, 'Calculation')
tx(s, 8.05, 4.15, 4.5, 0.9, 'Expected Revenue − Total Costs = Expected Profit', size=15, color=DIM, line=1.0)
tx(s, 8.05, 4.9, 4.5, 0.9, '฿693,000 − (฿364,000 + ฿100,000) = ฿229,000', size=17, bold=True, color=GOLDB, line=1.0)
label(s, 8.05, 5.75, 4, 'Annualized base case')
tx(s, 8.05, 6.08, 4.5, 0.8, 'If sustained: annual revenue ≈ ฿8,316,000; annual operating profit ≈ ฿2,748,000.', size=13.5, color=CREAM, line=1.0)

# ================= 11. BREAK-EVEN =================
s = frame(11, '10', 'Break-Even Analysis', 'How many jerseys must RetroKit sell before it begins making a profit?')
be = [('213', 'Break-even jerseys / month'), ('฿210,870', 'Break-even sales / month'), ('฿470', 'Contribution / jersey')]
for i, (n, l) in enumerate(be):
    x = 0.6 + i * 4.09; hi = (i == 0)
    box(s, x, 1.95, 3.95, 1.25, fill=GOLD if hi else SURF2, line=None if hi else LINE, radius=0.06)
    tx(s, x, 2.05, 3.95, 0.65, n, size=34, font=HEAD, color=INK if hi else GOLD, align='c', anchor='m')
    tx(s, x, 2.72, 3.95, 0.35, l, size=14, color=INK if hi else DIM, align='c', bold=hi)
xd = XyChartData()
r = xd.add_series('Revenue'); [r.add_data_point(x, x * 990) for x in (0, 400)]
c_ = xd.add_series('Total cost'); [c_.add_data_point(x, 100000 + 520 * x) for x in (0, 400)]
b = xd.add_series('Break-even'); b.add_data_point(213, 210870)
gf = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS, Inches(0.6), Inches(3.4), Inches(7.5), Inches(3.5), xd); ch = gf.chart
style_chart_text(ch); ch.has_title = False; ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM
ch.legend.include_in_layout = False; ch.legend.font.size = Pt(12); ch.legend.font.color.rgb = rgb(CREAM)
for ser, col in zip(ch.plots[0].series, [GOLD, RED, GOLDB]):
    ser.format.line.color.rgb = rgb(col); ser.format.line.width = Pt(3); ser.smooth = False
    ser.marker.style = XL_MARKER_STYLE.NONE
bs = ch.plots[0].series[2]; bs.format.line.fill.background()
bs.marker.style = XL_MARKER_STYLE.CIRCLE; bs.marker.size = 14
bs.marker.format.fill.solid(); bs.marker.format.fill.fore_color.rgb = rgb(GOLDB); bs.marker.format.line.color.rgb = rgb(NIGHT)
axis_style(ch.value_axis, fmt='฿#,##0', size=11); axis_style(ch.category_axis, grid=False, fmt='0', size=11)
ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 400000; ch.value_axis.major_unit = 100000
ch.category_axis.minimum_scale = 0; ch.category_axis.maximum_scale = 400; ch.category_axis.major_unit = 100
card(s, 8.35, 3.4, 4.38, 3.5, fill=SURF2)
label(s, 8.6, 3.6, 4, 'Formula')
tx(s, 8.6, 3.95, 3.9, 1.2, 'Break-Even Point = Fixed Costs ÷ (Selling Price − Variable Cost per Unit)', size=15, color=DIM, line=1.0)
tx(s, 8.6, 5.15, 3.9, 1.6, ['= ฿100,000 ÷ (฿990 − ฿520)', '= 100,000 ÷ ฿470', '≈ 213 jerseys'], size=18, bold=True, color=GOLDB, after=3)

# ================= 12. MARKETING =================
s = frame(12, '11', 'Digital Marketing Strategy', 'Prioritize channels where the target market discovers football culture, nostalgia content, and drops.')
mk = [('Instagram', 'High-quality jersey photography, Reels, unboxing content, and club-history throwbacks.'),
      ('TikTok', 'Short videos on jersey history, styling tips, drop countdowns, and creator collaborations.'),
      ('LINE', 'Order updates, restock alerts, loyalty rewards, and customer service.'),
      ('SEO / Google', 'Capture high-intent searches such as “retro football jersey Bangkok”.'),
      ('Influencers', 'Micro-influencers in football fan communities, streetwear, and university sports clubs.'),
      ('Paid advertising', 'Retarget website visitors and test different offers using a controlled monthly budget.'),
      ('Reviews & referrals', 'Encourage verified customers to share unboxing content and give referral credits.')]
for i, (h, t) in enumerate(mk):
    if i < 4: x, y, w, h_ = 0.6 + i * 3.09, 2.05, 2.95, 2.2
    else: x, y, w, h_ = 0.6 + (i - 4) * 4.09, 4.45, 3.95, 2.35
    card(s, x, y, w, h_, fill=SURF2 if i % 2 else SURF)
    circle_num(s, x + 0.22, y + 0.2, 0.42, str(i + 1), size=14)
    tx(s, x + 0.78, y + 0.22, w - 0.95, 0.4, h, size=20, font=HEAD, color=GOLDB, anchor='m')
    tx(s, x + 0.22, y + 0.82, w - 0.44, h_ - 0.95, t, size=14, color=CREAM, line=1.05)

# ================= 13. COMPETITORS =================
s = frame(13, '12', 'Competitor Analysis', 'The comparison uses illustrative Bangkok retro-jersey offerings; prices/features can change and should be rechecked before launch.',
          footer='Competitor references: illustrative examples based on common Bangkok retro-jersey resale channels.', lead_size=15)
table(s, 0.6, 2.05, [2.2, 3.3, 3.3, 3.33], [
    ['Factor', 'RetroKit', 'Classic Kits Thailand', 'JerseyVault BKK'],
    ['Positioning', 'Affordable + personalized', 'Vintage specialist + resale', 'Premium licensed replicas'],
    ['Example price', '฿990 target', 'From ~฿750/jersey', 'From ~฿1,800/jersey'],
    ['Digital ordering', 'Website + LINE', 'Facebook page + DM orders', 'Website + scheduled delivery'],
    ['Authenticity signal', 'Quality-graded + size guide', 'Seller reputation only', 'Official licensing'],
    ['Flexibility', 'One-time + drops + bundles', 'One-time resale only', 'One-time + pre-order'],
    ['Key advantage', 'Accessible personalization', 'Established vintage sourcing', 'Premium licensed accuracy']], 0.66, size=14.5, hl_col=1)

# ================= 14. FEASIBILITY =================
s = frame(14, '13', 'Feasibility Analysis', 'A strong concept must be feasible across five dimensions.')
fe = [('Market feasibility', 'Demand is plausible because football fandom, retro fashion trends, and mobile purchasing are all strong locally. Validate through a small pilot drop.'),
      ('Technical feasibility', 'A website, payment gateway, LINE account, analytics, and delivery integrations are accessible without building complex proprietary technology.'),
      ('Operational feasibility', 'A small warehouse, standardized printing workflow, packaging, scheduled delivery windows, and quality checks can support a pilot launch.')]
for i, (h, t) in enumerate(fe):
    x = 0.6 + i * 4.09
    card(s, x, 1.95, 3.95, 2.15)
    circle_num(s, x + 0.22, 2.1, 0.42, str(i + 1), size=14)
    tx(s, x + 0.78, 2.1, 3.0, 0.42, h, size=17, bold=True, anchor='m')
    tx(s, x + 0.22, 2.7, 3.55, 1.4, t, size=13.5, color=DIM, line=1.0)
fe2 = [('Financial feasibility', 'At the base-case assumptions, 700 jerseys/month generates about 229,000 baht operating profit before tax/financing. Break-even is about 213 jerseys/month.'),
       ('Legal / ethical feasibility', 'Comply with intellectual-property, consumer protection, payment security, and privacy requirements, with truthful retro-style product labeling.')]
for i, (h, t) in enumerate(fe2):
    x = 0.6 + i * 6.14
    card(s, x, 4.25, 5.99, 1.5)
    circle_num(s, x + 0.22, 4.4, 0.42, str(i + 4), size=14)
    tx(s, x + 0.78, 4.4, 4.5, 0.42, h, size=17, bold=True, anchor='m')
    tx(s, x + 0.22, 4.95, 5.55, 0.8, t, size=13.5, color=DIM, line=1.0)
box(s, 0.6, 5.95, 12.13, 0.95, fill=PITCH, line=GOLD, lw=1)
tx(s, 0.9, 6.07, 2.2, 0.7, 'PILOT-FIRST APPROACH', size=13, bold=True, color=GOLD, anchor='m')
tx(s, 3.2, 6.05, 9.3, 0.75, 'Start with one club/era drop, a limited catalogue, and 100–150 pilot customers. Use actual order, repeat-purchase, delivery, and cost data before scaling.', size=14, bold=True, anchor='m', line=1.0)

# ================= 15. RISK =================
s = frame(15, '14', 'Risk Analysis', 'Identify what could go wrong and how management would reduce the impact.')
table(s, 0.6, 2.0, [2.9, 3.4, 5.83], [
    ['Risk', 'Potential effect', 'Mitigation'],
    ['Low customer demand', 'Sales below break-even', 'Pilot launch, customer interviews, A/B testing, targeted promotions'],
    ['Fabric/printing cost inflation', 'Lower contribution margin', 'Supplier alternatives, bulk purchasing, controlled print runs'],
    ['Delivery delays', 'Poor reviews / refunds', 'Delivery windows, backup couriers, zone-based scheduling'],
    ['IP / trademark disputes', 'Legal exposure, takedown risk', 'Clear retro-style labeling, avoid unauthorized branding, legal review'],
    ['Quality / sizing complaints', 'Returns, reputation damage', 'Strict quality checks, accurate size guide, sample fit photos'],
    ['Data/privacy incident', 'Loss of trust + compliance risk', 'Minimize data, secure access, clear privacy practices']], 0.68, size=14)

# ================= 16. ROADMAP =================
s = frame(16, '15', 'Implementation Roadmap', 'A phased launch reduces financial and operational risk.')
ph = [('Phase 1', 'Validate', 'Weeks 1–2', 'Customer interviews, landing page, drop concept test, competitor price check'),
      ('Phase 2', 'Pilot', 'Weeks 3–6', '100–150 customers, one club/era drop, collect feedback'),
      ('Phase 3', 'Optimize', 'Months 2–3', 'Improve print quality, packaging, delivery, ads, retention'),
      ('Phase 4', 'Scale', 'Months 4–12', 'Expand club/era catalogue, partnerships, group orders, automation')]
ln = s.shapes.add_connector(1, Inches(1.0), Inches(2.45), Inches(10.3), Inches(2.45)); ln.line.color.rgb = rgb(GOLD); ln.line.width = Pt(2)
for i, (p, h, w_, t) in enumerate(ph):
    x = 0.6 + i * 3.09
    circle_num(s, x + 0.1, 2.12, 0.66, str(i + 1), size=22)
    card(s, x, 3.05, 2.95, 3.5, fill=SURF2 if i % 2 else SURF)
    tx(s, x + 0.25, 3.25, 2.5, 0.3, p.upper(), size=12.5, bold=True, color=GOLD)
    tx(s, x + 0.25, 3.58, 2.5, 0.6, h, size=32, font=HEAD, color=CREAM)
    tx(s, x + 0.25, 4.3, 2.5, 0.35, w_, size=16, bold=True, color=GOLDB)
    tx(s, x + 0.25, 4.85, 2.5, 1.7, t, size=16, color=DIM, line=1.05)

# ================= 17. RECOMMENDATION =================
s = frame(17, '16', 'Final Business Recommendation', 'Should RetroKit be launched?')
tx(s, 0.6, 1.95, 12.1, 0.7, 'YES — but launch as a controlled pilot first.', size=36, font=HEAD, color=GOLD)
rec = ['The target customer has a clear problem: finding trustworthy, well-made retro jerseys locally is difficult and inconsistent.',
       'The digital model is technically realistic because customers can discover, order, pay, communicate, and review through existing platforms.',
       'The base-case financial model is positive at 700 jerseys/month, with an estimated operating profit of about 229,000 baht per month.',
       'The break-even level of approximately 213 jerseys/month gives a measurable sales target for management.',
       'The biggest uncertainty is not technology—it is whether enough customers will trust and repeatedly buy at the required price and quality.',
       'Therefore, RetroKit should validate demand with a small pilot drop before investing heavily in inventory or large-scale advertising.']
for i, t in enumerate(rec):
    col, row = i % 2, i // 2
    x, y = 0.6 + col * 6.14, 2.85 + row * 1.12
    card(s, x, y, 5.99, 1.02)
    circle_num(s, x + 0.18, y + 0.24, 0.52, str(i + 1), size=16)
    tx(s, x + 0.9, y + 0.04, 4.95, 0.94, t, size=14, color=CREAM, anchor='m', line=1.0)
box(s, 0.6, 6.25, 12.13, 0.68, fill=GOLD, line=None)
tx(s, 0.9, 6.25, 2.0, 0.68, 'DECISION RULE', size=13, bold=True, color=INK, anchor='m')
tx(s, 2.9, 6.25, 9.6, 0.68, 'Scale only when customer retention, unit economics, product quality, and delivery reliability are consistently proven.', size=14, bold=True, color=INK, anchor='m', line=1.0)

# ================= 18. CLOSING =================
s = new_slide()
box(s, 7.0, 0.9, 5.7, 5.7, fill=GOLD, line=None, shape=MSO_SHAPE.OVAL, opacity=9, name='Glow')
pic(s, 'logo_dark.png', 0.7, 0.7, w=4.4, name='Logo')
tx(s, 0.7, 2.35, 6.0, 1.9, 'A good e-business is not simply creative.', size=44, font=HEAD, line=0.95, name='Title')
tx(s, 0.7, 4.2, 5.8, 1.0, 'It is wanted by customers, feasible to operate, financially viable, and sustainable over time.', size=19, color=DIM, line=1.05)
tx(s, 0.7, 5.5, 6, 0.9, 'Thank you', size=54, font=HEAD, color=GOLD)
tx(s, 0.7, 6.4, 6, 0.4, 'Questions & discussion', size=17, color=CREAM)
for i, (f, x, y, hgt, rot) in enumerate([('s_forlan.png', 7.1, 1.1, 2.6, -5), ('s_klose.png', 9.9, 1.4, 2.35, 5), ('s_mbappe.png', 7.3, 3.9, 2.6, 4), ('s_ronaldo.png', 10.0, 4.2, 2.35, -4)]):
    pic(s, f, x, y, h=hgt, rot=rot, name=f'Special kit {i+1}')

prs.save(OUT)
print('saved', os.path.abspath(OUT))
