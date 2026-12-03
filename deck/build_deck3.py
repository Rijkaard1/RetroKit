"""RetroKit deck v3: split-rail layout, website numbers. Output: ../Retrokit_Digital_Business.pptx"""
import os
exec(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'helpers3.py'), encoding='utf-8').read())
OUT = os.path.join(HERE, '..', 'Retrokit_Digital_Business.pptx')
X0, W = 4.4, 8.55          # content area
RAIL = 3.95


def slide(n, num, title, lead, art=None, footer=FOOT):
    s = new_slide()
    box(s, 0, 0, RAIL, 7.5, fill=PITCH, line=None, shape=MSO_SHAPE.RECTANGLE, name='Rail')
    box(s, RAIL, 0, 0.05, 7.5, fill=GOLD, line=None, shape=MSO_SHAPE.RECTANGLE, name='Rail edge')
    tx(s, 0.45, 0.3, 3.2, 1.0, num, size=60, font=HEAD, color=GOLD, name='Number')
    tx(s, 0.45, 1.3, 3.2, 1.7, title, size=30, font=HEAD, color=CREAM, line=0.95, name='Title')
    tx(s, 0.45, 3.0, 3.2, 1.4, lead, size=14, color=DIM, line=1.05, name='Lead')
    # jerseys only on first and last slide (art ignored)
    pic(s, 'logo_dark_compact.png', 0.45, 6.82, w=1.6, name='Logo')
    tx(s, X0, 7.08, 7.0, 0.25, footer, size=10, color=MUTED, name='Footer')
    tx(s, 11.95, 7.08, 1.0, 0.25, f'{n:02d} / {TOTAL}', size=10, color=MUTED, align='r', name='Page')
    return s


def row(s, y, h, head, text, hw=2.3, hsize=18, tsize=14, fill=SURF, color=CREAM):
    card(s, X0, y, W, h, fill=fill)
    box(s, X0, y + 0.12, 0.07, h - 0.24, fill=GOLD, line=None, shape=MSO_SHAPE.RECTANGLE)
    tx(s, X0 + 0.3, y, hw, h, head, size=hsize, font=HEAD, color=GOLDB, anchor='m', line=0.95)
    tx(s, X0 + 0.3 + hw + 0.15, y, W - hw - 0.8, h, text, size=tsize, color=color, anchor='m', line=1.02)


def jersey(f, x, y, h, rot=0):
    return lambda s: pic(s, f, x, y, h=h, rot=rot, name='Jersey')


# website-based model
PRICE, VAR, FIXED, BE, BASE = 1450, 650, 48000, 60, 150
CM = PRICE - VAR
fm = lambda v: '฿{:,}'.format(v)
rev, vc = BASE * PRICE, BASE * VAR
prof = rev - vc - FIXED

# ===== 1 COVER =====
s = new_slide()
box(s, 0, 0, 6.2, 7.5, fill=PITCH, line=None, shape=MSO_SHAPE.RECTANGLE)
box(s, 6.2, 0, 0.06, 7.5, fill=GOLD, line=None, shape=MSO_SHAPE.RECTANGLE)
box(s, 0.55, 1.5, 5.1, 5.1, fill=GOLD, line=None, shape=MSO_SHAPE.OVAL, opacity=14)
pic(s, 'j_arsenal2.png', 0.5, 2.6, h=2.9, rot=-9, name='Jersey Arsenal')
pic(s, 'j_manutd.png', 3.4, 2.5, h=3.0, rot=9, name='Jersey Man Utd')
pic(s, 'j_realmadrid2.png', 1.35, 1.75, h=3.9, name='Jersey Real Madrid')
tx(s, 0.5, 6.4, 5.2, 0.4, '2026/27 SEASON KITS  ·  WORLD CUP & UCL LEGENDS', size=12, color=GOLDB, bold=True, align='c')
pic(s, 'logo_dark.png', 6.85, 0.65, w=3.9, name='Logo')
tx(s, 6.85, 2.25, 6, 0.3, 'DIGITAL BUSINESS PROJECT', size=15, color=GOLD, bold=True)
tx(s, 6.85, 2.65, 6.0, 1.9, 'Designing a Profitable and Feasible E-Business', size=40, font=HEAD, line=0.95, name='Title')
tx(s, 6.85, 4.4, 5.9, 0.6, 'Example concept: an online football jersey brand in Bangkok.', size=16, color=DIM)
card(s, 6.85, 5.15, 5.95, 1.65)
tx(s, 7.1, 5.27, 3, 0.28, 'GROUP MEMBERS', size=12, color=GOLD, bold=True)
tx(s, 7.1, 5.6, 2.9, 1.1, ['Paing Htoo Kyaw / 240702404711', 'Thuta Aung / 240702404701', 'Pyae Phyoe Naing / 240702404806'], size=11.5, color=CREAM, after=3)
tx(s, 9.9, 5.6, 2.9, 1.1, ['Htin Lin Aung / 240702404612', 'Kaung Htoo Tint / 240702404707', 'Banyar Kyaw / 250702402653'], size=11.5, color=CREAM, after=3)
tx(s, 6.85, 7.05, 6, 0.25, 'Prepared as a classroom business proposal', size=10, color=MUTED)

# ===== 2 OBJECTIVE =====
s = slide(2, '01', 'Project Objective', 'The project evaluates an e-business as a real business, not only as a creative idea.', art=jersey('j_bayern.png', 0.9, 4.2, 2.4, -6))
items = [('Create customer value', 'Use digital technologies to solve a clear customer problem and make the buying experience convenient.'),
         ('Generate sustainable profit', 'Show how the business attracts customers, generates revenue, controls costs, and remains financially viable.'),
         ('Remain feasible', 'Demonstrate that the market, technology, operations, finances, and legal/ethical requirements are achievable.')]
for i, (h, t) in enumerate(items):
    row(s, 0.55 + i * 1.5, 1.35, h, t, hw=2.4, hsize=19, fill=SURF2 if i % 2 else SURF)
box(s, X0, 5.2, W, 1.6, fill=GOLD, line=None)
tx(s, X0 + 0.35, 5.35, 4, 0.3, 'KEY PRINCIPLE', size=13, color=INK, bold=True)
tx(s, X0 + 0.35, 5.7, W - 0.7, 1.0, 'A good e-business is an idea that customers want, can be implemented realistically, and can generate sustainable profit.', size=19, color=INK, bold=True, line=1.05)

# ===== 3 CONCEPT =====
def art3(s):
    pic(s, 'j_mancity.png', 0.5, 4.4, h=2.1, rot=-7); pic(s, 'j_chelsea.png', 2.0, 4.5, h=2.1, rot=7)


s = slide(3, '02', 'Business Concept: RetroKit', 'An online football jersey brand — this season’s kits plus legendary World Cup and Champions League shirts — for fans across Thailand.', art=art3)
card(s, X0, 0.55, W, 3.05)
box(s, X0 + 0.3, 0.82, 0.2, 0.2, fill=RED, line=None, shape=MSO_SHAPE.OVAL)
tx(s, X0 + 0.65, 0.72, 4, 0.4, 'The problem', size=22, font=HEAD)
tx(s, X0 + 0.3, 1.3, W - 0.6, 2.3, ['Football fans want authentic-feeling kits of their club, but imported shirts carry heavy markups.',
   'Existing options are inconsistent: resale marketplaces, secondhand pages, or unofficial sellers with unreliable sizing and quality.',
   'RetroKit simplifies the decision: browse by club, choose your size, pay digitally, and receive a quality-checked jersey.'], size=15.5, color=DIM, after=8, bullets=True, line=1.03)
card(s, X0, 3.8, W, 3.05, fill=SURF2, line=GOLD)
box(s, X0 + 0.3, 4.07, 0.2, 0.2, fill=GOLD, line=None, shape=MSO_SHAPE.OVAL)
tx(s, X0 + 0.65, 3.97, 4, 0.4, 'The solution', size=22, font=HEAD)
tx(s, X0 + 0.3, 4.55, W - 0.6, 2.3, ['2026/27 club kits from 18 clubs, plus six limited special kits of World Cup and Champions League legends.',
   'Optional name and number printing on any season kit.',
   'Digital ordering through a mobile-friendly website and LINE, with card, PromptPay and bank transfer.',
   'Size guide (S–XXL), 7-day exchanges and a free member card for buyer confidence.'], size=15.5, color=CREAM, after=8, bullets=True, line=1.03)

# ===== 4 VALUE PROP =====
s = slide(4, '03', 'Value Proposition & Differentiation', 'Why should customers choose RetroKit instead of existing alternatives?', art=jersey('j_psg.png', 0.9, 4.2, 2.4, 6))
vp = [('Authentic-style', 'True-to-kit colors and printing quality, sourced through authorized replica suppliers.'),
      ('Personalized', 'Custom name and number on any season kit for +฿150; one free print per quarter for members.'),
      ('Convenient', 'Ships within 48 hours, free delivery on orders above 3,000 baht, secure checkout and LINE support.'),
      ('Transparent', 'Every listing shows the size chart, price and print type; 7-day exchanges on unprinted shirts.')]
for i, (h, t) in enumerate(vp):
    x, y = X0 + (i % 2) * 4.35, 0.55 + (i // 2) * 2.45
    card(s, x, y, 4.2, 2.3, fill=SURF2 if i in (1, 2) else SURF)
    circle_num(s, x + 0.25, y + 0.25, 0.55, f'0{i+1}', size=15)
    tx(s, x + 0.95, y + 0.25, 3.1, 0.55, h, size=19, font=HEAD, color=GOLDB, anchor='m')
    tx(s, x + 0.25, y + 1.0, 3.7, 1.25, t, size=15, color=CREAM, line=1.05)
box(s, X0, 5.55, W, 1.3, fill=GOLD, line=None)
tx(s, X0 + 0.3, 5.65, 5, 0.3, 'COMPETITIVE ADVANTAGE', size=12.5, color=INK, bold=True)
tx(s, X0 + 0.3, 5.98, W - 0.6, 0.85, 'RetroKit sits between costly import markups and unreliable unofficial sellers: authentic-feeling, personalized, and priced at about ฿1,450.', size=16, color=INK, bold=True, line=1.02)

# ===== 5 TARGET MARKET =====
s = slide(5, '04', 'Target Market', 'Primary market: football fans and jersey collectors in Bangkok.', art=jersey('j_barca.png', 0.9, 4.2, 2.4, -6))
stats = [('18–40', 'Primary age range'), ('Bangkok', 'Initial service area'), (fm(PRICE), 'Average shirt price'), ('Mobile', 'Buying behavior'), ('Weekly', 'Digital engagement')]
for i, (n, l) in enumerate(stats):
    x = X0 + i * 1.72
    card(s, x, 0.55, 1.6, 1.55, fill=SURF2)
    tx(s, x, 0.72, 1.6, 0.7, n, size=24, font=HEAD, color=GOLD, align='c', anchor='m')
    tx(s, x + 0.08, 1.45, 1.44, 0.55, l, size=12, color=DIM, align='c')
card(s, X0, 2.35, W, 4.5)
rows = [('Demographics: ', 'university students, young professionals, supporters’-club members, and football-shirt collectors.'),
        ('Lifestyle: ', 'passionate about football culture, active on social media, follow local and international leagues.'),
        ('Purchasing behavior: ', 'comfortable with mobile ordering, QR/PromptPay/card payments, promotions, and reviews.'),
        ('Digital habits: ', 'Instagram, TikTok, Facebook fan groups, LINE, and football forums.'),
        ('Needs: ', 'authentic-feeling designs, correct sizing, fast delivery, fair pricing, and a trustworthy seller reputation.')]
tx(s, X0 + 0.35, 2.6, W - 0.7, 4.2, [[(a, {'bold': True, 'color': GOLD}), (b, {'color': CREAM})] for a, b in rows], size=17.5, after=14, line=1.05)

# ===== 6 E-BUSINESS MODEL =====
s = slide(6, '05', 'E-Business Model', 'RetroKit uses a B2C direct-to-consumer model with a free member card and limited-drop special kits.', art=jersey('j_chelsea.png', 0.9, 4.4, 2.2, 6))
steps = [('Discover', 'TikTok / Instagram / Google'), ('Order', 'Website / LINE'), ('Pay', 'PromptPay / card / bank transfer'),
         ('Prepare', 'Print & personalize'), ('Deliver', 'Ships in 48 hours (specials: 7 days)'), ('Retain', 'Member card / reviews / drops')]
for i, (h, t) in enumerate(steps):
    x, y = X0 + (i % 3) * 2.9, 0.55 + (i // 3) * 1.65
    card(s, x, y, 2.75, 1.5, fill=SURF2 if (i + i // 3) % 2 else SURF)
    circle_num(s, x + 0.2, y + 0.2, 0.5, str(i + 1), size=15)
    tx(s, x + 0.85, y + 0.2, 1.8, 0.5, h, size=20, font=HEAD, color=CREAM, anchor='m')
    tx(s, x + 0.2, y + 0.85, 2.4, 0.6, t, size=13.5, color=DIM, line=1.0)
card(s, X0, 3.95, W, 2.9, fill=SURF2, line=GOLD)
label(s, X0 + 0.3, 4.1, 4, 'Digital infrastructure')
inf = [('E-commerce website: ', 'jersey catalogue, club filters, size guide, cart, checkout, order tracking.'),
       ('Social media: ', 'Instagram + TikTok for discovery and drop announcements; LINE for retention.'),
       ('Payment: ', 'PromptPay QR, credit/debit cards, and bank transfer.'),
       ('Fulfillment: ', 'sourcing → quality check → printing → sealed packaging → courier.'),
       ('Customer service: ', 'LINE chat, email, FAQ, and 7-day exchange support.')]
tx(s, X0 + 0.3, 4.5, W - 0.6, 2.3, [[(a, {'bold': True, 'color': GOLDB}), (b, {})] for a, b in inf], size=15, color=CREAM, after=9, line=1.0)

# ===== 7 PRODUCTS & PRICING =====
def art7(s):
    for i, f in enumerate(['s_forlan.png', 's_klose.png', 's_mbappe.png', 's_ronaldo.png']):
        pic(s, f, 0.55 + (i % 2) * 1.6, 3.55 + (i // 2) * 1.55, w=1.4, name=f'Special kit {i+1}')


s = slide(7, '06', 'Products & Pricing', 'Pricing balances affordability, perceived value, and margin.', art=art7)
table(s, X0, 0.55, [3.15, 1.9, 1.75, 1.75], [['Product / plan', 'Customer price', 'Variable cost', 'Contribution'],
    ['Season kit (avg, S–XXL)', fm(PRICE), fm(VAR), fm(CM)],
    ['Name & number print', '+฿150', '฿60', '฿90'],
    ['Special Limited Kit (pre-order)', '฿4,950 avg', '฿2,600', '฿2,350'],
    ['Member price (10% off)', '฿1,305', fm(VAR), '฿655']], 0.62, size=13.5)
cards7 = [('Pricing strategy', 'Season kits ฿1,350–1,550; specials ฿4,700–5,200. Protect margin with print add-ons.'),
          ('Promotions', 'Free member card (10% off), free delivery above 3,000 baht, one free print per quarter.'),
          ('Expected profit per sale', f'At 1,450 baht average price and 650 baht variable cost, contribution is 800 baht before fixed costs.')]
for i, (h, t) in enumerate(cards7):
    x = X0 + i * 2.9
    card(s, x, 3.9, 2.75, 2.95, fill=SURF2 if i == 2 else SURF, line=GOLD if i == 2 else LINE)
    tx(s, x + 0.2, 4.05, 2.4, 0.4, h, size=16, font=HEAD, color=GOLDB)
    tx(s, x + 0.2, 4.55, 2.4, 2.2, t, size=15, color=CREAM, line=1.05)

# ===== 8 REVENUE =====
s = slide(8, '07', 'Revenue Model', 'The business earns primarily from season-kit sales, with personalization and special kits adding margin.', art=jersey('j_mancity.png', 0.9, 4.4, 2.2, -6))
cd = CategoryChartData(); cd.categories = ['Season kits', 'Special Limited Kits', 'Personalization & membership']; cd.add_series('Revenue mix', (75, 15, 10))
gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(X0 - 0.1), Inches(0.5), Inches(3.9), Inches(6.35), cd); ch = gf.chart
style_chart_text(ch, 12); ch.has_title = False
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
ch.legend.font.size = Pt(12); ch.legend.font.color.rgb = rgb(CREAM)
plot = ch.plots[0]; ser = plot.series[0]
for i, (col, tcol, lab) in enumerate([(GOLD, INK, '75%'), (CREAM, INK, '15%'), (RED, CREAM, '10%')]):
    pt = ser.points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(col)
    pt.format.line.color.rgb = rgb(NIGHT); pt.format.line.width = Pt(2)
    tf = pt.data_label.text_frame; tf.text = lab
    r = tf.paragraphs[0].runs[0]; r.font.size = Pt(18); r.font.bold = True; r.font.name = HEAD; r.font.color.rgb = rgb(tcol)
hs = plot._element.find(qn('c:holeSize'))
if hs is None: hs = etree.SubElement(plot._element, qn('c:holeSize'))
hs.set('val', '58')
tx(s, X0 + 0.85, 2.75, 2.0, 0.5, 'Revenue mix', size=14, font=HEAD, color=CREAM, align='c')
logic = [('Primary revenue', 'Customers buy 2026/27 season kits directly through the RetroKit storefront.'),
         ('Margin boosters', 'Name & number printing (+฿150) and limited-run special kits at ฿4,700–5,200.'),
         ('Recurring revenue', 'Free member card, new season drops and early access drive repeat purchases.'),
         ('Future option', 'Group and supporters’-club orders, or collector collaborations, without depending on them.')]
for i, (h, t) in enumerate(logic):
    y = 0.55 + i * 1.62
    card(s, X0 + 4.0, y, 4.55, 1.5)
    tx(s, X0 + 4.2, y + 0.14, 4.2, 0.3, h.upper(), size=12, bold=True, color=GOLD)
    tx(s, X0 + 4.2, y + 0.48, 4.2, 1.0, t, size=14.5, color=CREAM, line=1.02)

# ===== 9 COST STRUCTURE =====
s = slide(9, '08', 'Cost Structure', 'Major costs are split into variable costs per shirt and monthly fixed operating costs.', art=jersey('j_manutd.png', 0.9, 4.4, 2.2, 6))
table(s, X0, 0.55, [2.85, 1.3], [['Variable cost per shirt', 'Estimate'], ['Replica shirt sourcing', '฿480'], ['Packaging & labeling', '฿45'],
      ['Delivery (free-shipping share)', '฿80'], ['Payment processing', '฿45'], ['Total variable cost', fm(VAR)]], 0.46, size=13, last_bold=True)
table(s, X0 + 4.4, 0.55, [2.85, 1.3], [['Monthly fixed cost', 'Estimate'], ['Warehouse / storage', '฿10,000'], ['Part-time ops & support', '฿18,000'],
      ['Marketing & content', '฿12,000'], ['Website / software', '฿3,000'], ['Admin / contingency', '฿5,000'], ['Total fixed cost', fm(FIXED)]], 0.46, size=13, last_bold=True)
label(s, X0, 4.2, 6, 'Cost-control priorities')
cc = ['Bulk-order popular sizes with authorized suppliers to cut unit cost.', 'Print name & number to order only; specials are pre-order, so no unsold stock.',
      'Ship in batches and use scheduled courier pickups to limit delivery cost.', 'Track ad spend per customer and pause low-performing campaigns.']
for i, t in enumerate(cc):
    x, y = X0 + (i % 2) * 4.35, 4.6 + (i // 2) * 1.15
    card(s, x, y, 4.2, 1.05, fill=SURF2)
    tx(s, x + 0.2, y, 3.85, 1.05, t, size=14, color=CREAM, anchor='m', line=1.0)

# ===== 10 PROFITABILITY =====
s = slide(10, '09', 'Monthly Profitability Projection', f'Illustrative base case: {BASE} shirts sold per month, 2.5× the break-even level.', art=jersey('j_realmadrid2.png', 0.9, 4.2, 2.4, -5))
kp = [(fm(rev), 'Monthly revenue'), (fm(vc), 'Variable costs'), (fm(FIXED), 'Fixed costs'), (fm(prof), 'Estimated profit')]
for i, (n, l) in enumerate(kp):
    x = X0 + i * 2.17; hi = i == 3
    box(s, x, 0.55, 2.05, 1.3, fill=GOLD if hi else SURF2, line=None if hi else LINE, radius=0.06)
    tx(s, x, 0.68, 2.05, 0.6, n, size=24, font=HEAD, color=INK if hi else GOLD, align='c', anchor='m')
    tx(s, x, 1.32, 2.05, 0.35, l, size=12.5, color=INK if hi else DIM, align='c', bold=hi)
cd = CategoryChartData(); vols = [30, 60, 90, 120, 150]; cd.categories = [f'{v} shirts' for v in vols]
cd.add_series('Monthly profit', [v * CM - FIXED for v in vols])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(X0), Inches(2.05), Inches(4.9), Inches(4.8), cd); ch = gf.chart
style_chart_text(ch, 12); ch.has_title = False; ch.has_legend = False
ser = ch.plots[0].series[0]; ch.plots[0].gap_width = 45; ser.invert_if_negative = False
for i, v in enumerate(vols):
    pt = ser.points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(RED if v * CM - FIXED < 0 else (GOLDB if v == BASE else GOLD))
for d in ser._element.findall(qn('c:dPt')):
    inv = etree.Element(qn('c:invertIfNegative')); inv.set('val', '0'); d.insert(1, inv)
ch.plots[0].has_data_labels = True; dl = ch.plots[0].data_labels
dl.number_format = '฿#,##0;-฿#,##0'; dl.number_format_is_linked = False; dl.font.size = Pt(12); dl.font.bold = True; dl.font.color.rgb = rgb(CREAM)
dl.position = XL_LABEL_POSITION.OUTSIDE_END
axis_style(ch.value_axis, fmt='฿#,##0', size=11); axis_style(ch.category_axis, grid=False, size=11)
ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
ch.value_axis.minimum_scale = -40000; ch.value_axis.maximum_scale = 100000; ch.value_axis.major_unit = 20000
card(s, X0 + 5.1, 2.05, 3.45, 4.8, fill=SURF2)
label(s, X0 + 5.3, 2.25, 3, 'Calculation')
tx(s, X0 + 5.3, 2.6, 3.1, 0.9, 'Expected Revenue − Total Costs = Expected Profit', size=13.5, color=DIM, line=1.0)
tx(s, X0 + 5.3, 3.5, 3.1, 1.3, f'{fm(rev)} − ({fm(vc)} + {fm(FIXED)}) = {fm(prof)}', size=16, bold=True, color=GOLDB, line=1.0)
label(s, X0 + 5.3, 4.95, 3, 'Annualized base case')
tx(s, X0 + 5.3, 5.3, 3.1, 1.5, f'If sustained: annual revenue ≈ {rev*12:,} baht; annual operating profit ≈ {prof*12:,} baht.', size=13, color=CREAM, line=1.0)

# ===== 11 BREAK-EVEN =====
s = slide(11, '10', 'Break-Even Analysis', 'How many shirts must RetroKit sell each month before it begins making a profit? Matches the interactive tracker on the website.', art=jersey('j_bayern.png', 0.9, 4.4, 2.2, 5))
be = [(f'{BE}', 'Break-even shirts / month'), (fm(BE * PRICE), 'Break-even sales / month'), (fm(CM), 'Contribution / shirt')]
for i, (n, l) in enumerate(be):
    x = X0 + i * 2.9; hi = i == 0
    box(s, x, 0.55, 2.75, 1.25, fill=GOLD if hi else SURF2, line=None if hi else LINE, radius=0.06)
    tx(s, x, 0.65, 2.75, 0.65, n, size=32, font=HEAD, color=INK if hi else GOLD, align='c', anchor='m')
    tx(s, x, 1.33, 2.75, 0.35, l, size=12.5, color=INK if hi else DIM, align='c', bold=hi)
xd = XyChartData()
r = xd.add_series('Revenue'); [r.add_data_point(x, x * PRICE) for x in (0, 150)]
c_ = xd.add_series('Total cost'); [c_.add_data_point(x, FIXED + VAR * x) for x in (0, 150)]
b = xd.add_series('Break-even'); b.add_data_point(BE, BE * PRICE)
gf = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS, Inches(X0), Inches(2.0), Inches(5.0), Inches(4.85), xd); ch = gf.chart
style_chart_text(ch, 12); ch.has_title = False; ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM
ch.legend.include_in_layout = False; ch.legend.font.size = Pt(12); ch.legend.font.color.rgb = rgb(CREAM)
for ser, col in zip(ch.plots[0].series, [GOLD, RED, GOLDB]):
    ser.format.line.color.rgb = rgb(col); ser.format.line.width = Pt(3); ser.smooth = False; ser.marker.style = XL_MARKER_STYLE.NONE
bs = ch.plots[0].series[2]; bs.format.line.fill.background()
bs.marker.style = XL_MARKER_STYLE.CIRCLE; bs.marker.size = 14
bs.marker.format.fill.solid(); bs.marker.format.fill.fore_color.rgb = rgb(GOLDB); bs.marker.format.line.color.rgb = rgb(NIGHT)
axis_style(ch.value_axis, fmt='฿#,##0', size=11); axis_style(ch.category_axis, grid=False, fmt='0', size=11)
ch.value_axis.minimum_scale = 0; ch.value_axis.maximum_scale = 250000; ch.value_axis.major_unit = 50000
ch.category_axis.minimum_scale = 0; ch.category_axis.maximum_scale = 150; ch.category_axis.major_unit = 30
card(s, X0 + 5.2, 2.0, 3.35, 4.85, fill=SURF2)
label(s, X0 + 5.4, 2.2, 3, 'Formula')
tx(s, X0 + 5.4, 2.55, 3.0, 1.5, 'Break-Even Point = Fixed Costs ÷ (Selling Price − Variable Cost per Unit)', size=13, color=DIM, line=1.0)
tx(s, X0 + 5.4, 4.0, 3.0, 1.2, [f'= {fm(FIXED)} ÷ ({fm(PRICE)} − {fm(VAR)})', f'= {FIXED:,} ÷ {fm(CM)}', f'= {BE} shirts'], size=15, bold=True, color=GOLDB, after=3)
tx(s, X0 + 5.4, 5.3, 3.0, 1.5, f'A {BASE}-shirt target gives a {BASE - BE}-shirt buffer above break-even.', size=13, color=CREAM, line=1.0)

# ===== 12 MARKETING =====
s = slide(12, '11', 'Digital Marketing Strategy', 'Prioritize channels where football fans discover shirts, news, and drops.', art=jersey('j_psg.png', 0.9, 4.2, 2.4, -6))
mk = [('Instagram', 'Jersey photography, Reels, unboxing content, and club-history throwbacks.'),
      ('TikTok', 'Short videos on kit stories, styling, drop countdowns, and creator collabs.'),
      ('LINE', 'Order updates, restock alerts, member rewards, and customer service.'),
      ('SEO / Google', 'Capture searches such as “2026/27 football jersey Bangkok”.'),
      ('Influencers', 'Micro-influencers in football fan groups, streetwear, and university clubs.'),
      ('Paid ads', 'Retarget website visitors; test offers with a controlled monthly budget.'),
      ('Reviews & referrals', 'Verified-buyer reviews and member referral perks.'),
      ('Priority funnel', 'Discover → Trust → Trial → Repeat → Refer')]
for i, (h, t) in enumerate(mk):
    x, y = X0 + (i % 2) * 4.35, 0.55 + (i // 2) * 1.58
    last = i == 7
    card(s, x, y, 4.2, 1.45, fill=GOLD if last else (SURF2 if (i // 2 + i) % 2 else SURF), line=None if last else LINE)
    tx(s, x + 0.22, y + 0.12, 3.8, 0.4, h, size=18, font=HEAD, color=INK if last else GOLDB)
    tx(s, x + 0.22, y + 0.56, 3.8, 0.85, t, size=13, color=INK if last else CREAM, bold=last, line=1.0)

# ===== 13 COMPETITORS =====
s = slide(13, '12', 'Competitor Analysis', 'Illustrative Bangkok jersey offerings; prices and features can change and should be rechecked before launch.',
          art=jersey('j_arsenal2.png', 0.9, 4.4, 2.2, 5), footer='Competitor references: illustrative examples based on common Bangkok jersey resale channels.')
table(s, X0, 0.6, [1.65, 2.3, 2.3, 2.3], [
    ['Factor', 'RetroKit', 'Classic Kits Thailand', 'JerseyVault BKK'],
    ['Positioning', 'Affordable + personalized', 'Vintage specialist + resale', 'Premium licensed replicas'],
    ['Example price', f'{fm(PRICE)} average', 'From ~฿750/jersey', 'From ~฿1,800/jersey'],
    ['Digital ordering', 'Website + LINE', 'Facebook page + DM orders', 'Website + scheduled delivery'],
    ['Authenticity signal', 'Authorized suppliers + size guide', 'Seller reputation only', 'Official licensing'],
    ['Flexibility', 'Season kits + specials + print', 'One-time resale only', 'One-time + pre-order'],
    ['Key advantage', 'Accessible personalization', 'Established vintage sourcing', 'Premium licensed accuracy']], 0.95, size=13, hl_col=1)

# ===== 14 FEASIBILITY =====
s = slide(14, '13', 'Feasibility Analysis', 'A strong concept must be feasible across five dimensions.', art=jersey('j_chelsea.png', 0.9, 4.4, 2.2, -6))
fe = [('Market', 'Demand is plausible because football fandom and mobile purchasing are strong locally. Validate through a small pilot drop.'),
      ('Technical', 'A website, payment gateway, LINE account, analytics, and delivery integrations are accessible without complex proprietary technology.'),
      ('Operational', 'A small warehouse, standardized printing workflow, packaging, and quality checks support a 48-hour ship time.'),
      ('Financial', f'At {BASE} shirts/month, operating profit is about {fm(prof)} before tax/financing. Break-even is about {BE} shirts/month.'),
      ('Legal / ethical', 'Comply with intellectual-property, consumer-protection, payment-security, and privacy rules, with truthful kit labeling.')]
for i, (h, t) in enumerate(fe):
    row(s, 0.55 + i * 1.0, 0.9, h, t, hw=1.9, hsize=17, tsize=14, fill=SURF2 if i % 2 else SURF)
box(s, X0, 5.7, W, 1.15, fill=PITCH, line=GOLD, lw=1)
tx(s, X0 + 0.3, 5.7, 2.1, 1.15, 'PILOT-FIRST APPROACH', size=12.5, bold=True, color=GOLD, anchor='m')
tx(s, X0 + 2.5, 5.7, W - 2.8, 1.15, 'Start with one drop, a limited catalogue, and 100–150 pilot customers. Use real order, repeat-purchase, delivery, and cost data before scaling.', size=13.5, bold=True, anchor='m', line=1.0)

# ===== 15 RISK =====
s = slide(15, '14', 'Risk Analysis', 'Identify what could go wrong and how management would reduce the impact.', art=jersey('j_manutd.png', 0.9, 4.4, 2.2, 6))
table(s, X0, 0.6, [2.15, 2.2, 4.2], [
    ['Risk', 'Potential effect', 'Mitigation'],
    ['Low customer demand', 'Sales below 60-shirt break-even', 'Pilot launch, interviews, A/B testing, targeted promotions'],
    ['Supplier / printing cost rise', 'Lower contribution margin', 'Supplier alternatives, bulk purchasing, controlled print runs'],
    ['Delivery delays', 'Poor reviews / refunds', 'Delivery windows, backup couriers, batch shipping'],
    ['IP / trademark disputes', 'Legal exposure, takedown risk', 'Authorized suppliers, clear labeling, legal review'],
    ['Quality / sizing complaints', 'Returns, reputation damage', 'Quality checks, accurate size chart, 7-day exchanges'],
    ['Data / privacy incident', 'Loss of trust + compliance risk', 'Minimize data, secure access, clear privacy practices']], 0.88, size=12.5)

# ===== 16 ROADMAP =====
s = slide(16, '15', 'Implementation Roadmap', 'A phased launch reduces financial and operational risk.', art=jersey('j_barca.png', 0.9, 4.2, 2.4, -5))
ph = [('Validate', 'Weeks 1–2', 'Customer interviews, landing page, drop concept test, competitor price check.'),
      ('Pilot', 'Weeks 3–6', '100–150 customers, one club drop, collect feedback.'),
      ('Optimize', 'Months 2–3', 'Improve print quality, packaging, delivery, ads, retention.'),
      ('Scale', 'Months 4–12', 'Expand club catalogue, special kits, partnerships, group orders, automation.')]
ln = s.shapes.add_connector(1, Inches(X0 + 0.45), Inches(1.0), Inches(X0 + 0.45), Inches(6.2)); ln.line.color.rgb = rgb(GOLD); ln.line.width = Pt(2)
for i, (h, w_, t) in enumerate(ph):
    y = 0.55 + i * 1.62
    circle_num(s, X0, y + 0.275, 0.9, str(i + 1), size=28)
    card(s, X0 + 1.2, y, W - 1.2, 1.45, fill=SURF2 if i % 2 else SURF)
    tx(s, X0 + 1.5, y + 0.15, 2.2, 0.6, h, size=28, font=HEAD, color=CREAM)
    tx(s, X0 + 1.5, y + 0.85, 2.2, 0.4, w_, size=15, bold=True, color=GOLDB)
    tx(s, X0 + 3.8, y, W - 3.95, 1.45, t, size=16, color=DIM, anchor='m', line=1.03)

# ===== 17 RECOMMENDATION =====
s = slide(17, '16', 'Final Business Recommendation', 'Should RetroKit be launched?', art=jersey('j_realmadrid2.png', 0.9, 4.0, 2.6, -5))
tx(s, X0, 0.5, W, 0.7, 'YES — but launch as a controlled pilot first.', size=30, font=HEAD, color=GOLD)
rec = ['The target customer has a clear problem: finding trustworthy, well-made shirts locally without import markups.',
       'The digital model is realistic because customers can discover, order, pay, communicate, and review through existing platforms.',
       f'The base-case model is positive at {BASE} shirts/month, with an estimated operating profit of about 72,000 baht per month.',
       f'Break-even is approximately {BE} shirts/month, a measurable sales target for management.',
       'The biggest uncertainty is not technology — it is whether enough customers will trust and repeatedly buy.',
       'Therefore, RetroKit should validate demand with a small pilot drop before investing heavily in inventory or advertising.']
for i, t in enumerate(rec):
    y = 1.3 + i * 0.77
    card(s, X0, y, W, 0.69)
    circle_num(s, X0 + 0.15, y + 0.105, 0.48, str(i + 1), size=15)
    tx(s, X0 + 0.8, y, W - 0.95, 0.69, t, size=14, color=CREAM, anchor='m', line=1.0)
box(s, X0, 6.0, W, 0.85, fill=GOLD, line=None)
tx(s, X0 + 0.3, 6.0, 1.8, 0.85, 'DECISION RULE', size=12.5, bold=True, color=INK, anchor='m')
tx(s, X0 + 2.1, 6.0, W - 2.35, 0.85, 'Scale only when retention, unit economics, product quality, and delivery reliability are consistently proven.', size=13, bold=True, color=INK, anchor='m', line=1.0)

# ===== 18 CLOSING =====
s = new_slide()
box(s, 7.3, 0, 6.03, 7.5, fill=PITCH, line=None, shape=MSO_SHAPE.RECTANGLE)
box(s, 7.27, 0, 0.06, 7.5, fill=GOLD, line=None, shape=MSO_SHAPE.RECTANGLE)
pic(s, 'logo_dark.png', 0.7, 0.7, w=4.4, name='Logo')
tx(s, 0.7, 2.35, 6.2, 1.9, 'A good e-business is not simply creative.', size=44, font=HEAD, line=0.95, name='Title')
tx(s, 0.7, 4.2, 5.9, 1.0, 'It is wanted by customers, feasible to operate, financially viable, and sustainable over time.', size=19, color=DIM, line=1.05)
tx(s, 0.7, 5.5, 6, 0.9, 'Thank you', size=54, font=HEAD, color=GOLD)
tx(s, 0.7, 6.4, 6, 0.4, 'Questions & discussion', size=17, color=CREAM)
specials = [('s_forlan.png', 7.45, 0.9, -5), ('s_klose.png', 9.35, 1.1, 5), ('s_mbappe.png', 11.2, 0.9, -4),
            ('s_ronaldo.png', 7.45, 3.9, 4), ('s_cr7.png', 9.35, 3.8, -5), ('s_messi.png', 11.2, 3.9, 5)]
for i, (f, x, y, rot) in enumerate(specials):
    pic(s, f, x, y, w=1.85, rot=rot, name=f'Special kit {i+1}')

prs.save(OUT)
print('saved', os.path.abspath(OUT))
