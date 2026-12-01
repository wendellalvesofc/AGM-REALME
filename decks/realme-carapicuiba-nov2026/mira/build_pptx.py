"""Gera a versão PowerPoint editável do deck realme Carapicuíba (novembro 2026).

Uso:  python3 mira/build_pptx.py  (a partir da pasta do deck)
Saída: mira/entregas/realme-carapicuiba-nov2026.pptx

Coordenadas em "px" de um palco 1920x1080 (mesmo grid do index.html).
Gráficos de atingimento, pilares da equipe e medidor do Pitzi são gráficos
nativos do PowerPoint (editáveis em "Editar dados").
"""
from pathlib import Path
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn
from lxml import etree

OUT = Path(__file__).parent / 'entregas' / 'realme-carapicuiba-nov2026.pptx'
FONT = 'Inter'

BG = RGBColor(0x0A, 0x0A, 0x0A)
YEL = RGBColor(0xFF, 0xC9, 0x15)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SOFT = RGBColor(0xA3, 0xA3, 0xA3)
SOFTER = RGBColor(0x6B, 0x6B, 0x6B)
LINE = RGBColor(0x2E, 0x2E, 0x2E)
CARD = RGBColor(0x1A, 0x1A, 0x1A)
BAR = RGBColor(0xE9, 0xE9, 0xE9)
BARDIM = RGBColor(0x3A, 0x3A, 0x3A)
UP = RGBColor(0x4A, 0xDE, 0x80)
DOWN = RGBColor(0xFF, 0x6B, 0x6B)

PX = 6350  # EMU por px (12192000 / 1920)


def px(v):
    return Emu(int(round(v * PX)))


def fs(v):
    """tamanho de fonte em px do palco -> pt"""
    return Pt(v * 0.5)


prs = Presentation()
prs.slide_width = px(1920)
prs.slide_height = px(1080)
BLANK = prs.slide_layouts[6]


# ----------------------------------------------------------------- helpers
def text(slide, x, y, w, h, runs, size=20, color=WHITE, bold=False, align='l',
         anchor='t', spacing=None, line=None, name=None):
    """runs: str | list[(texto, {size,color,bold})] | list de parágrafos (list[list])."""
    tb = slide.shapes.add_textbox(px(x), px(y), px(w), px(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'):
        setattr(tf, m, 0)
    tf.vertical_anchor = {'t': MSO_ANCHOR.TOP, 'm': MSO_ANCHOR.MIDDLE, 'b': MSO_ANCHOR.BOTTOM}[anchor]
    if isinstance(runs, str):
        paras = [[(runs, {})]]
    elif runs and isinstance(runs[0], list):
        paras = runs
    else:
        paras = [runs]
    for i, pr in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {'l': PP_ALIGN.LEFT, 'c': PP_ALIGN.CENTER, 'r': PP_ALIGN.RIGHT}[align]
        if line:
            p.line_spacing = line
        for t, o in pr:
            r = p.add_run()
            r.text = t
            f = r.font
            f.name = FONT
            f.size = fs(o.get('size', size))
            f.bold = o.get('bold', bold)
            f.color.rgb = o.get('color', color)
            sp = o.get('spacing', spacing)
            if sp is not None:  # em -> centésimos de ponto
                r._r.get_or_add_rPr().set('spc', str(int(sp * o.get('size', size) * 0.5 * 100)))
    return tb


def box(slide, x, y, w, h, fill=None, line=None, shape=MSO_SHAPE.RECTANGLE, radius=None,
        dash=None, lw=1.5, name=None):
    s = slide.shapes.add_shape(shape, px(x), px(y), px(w), px(h))
    if name:
        s.name = name
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(lw)
        if dash:
            s.line.dash_style = dash
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = radius
    s.shadow.inherit = False
    if s.has_text_frame:
        s.text_frame.text = ''
    return s


def hline(slide, x, y, w, color=LINE, t=2):
    return box(slide, x, y, w, t, fill=color)


def label(slide, x, y, w, t, color=SOFT, size=18):
    return text(slide, x, y, w, size * 1.6, t.upper(), size=size, color=color, bold=True, spacing=.2)


def chip(slide, x, y, t, size=17, w=None):
    w = w or (len(t) * size * 0.56 + 30)
    s = box(slide, x, y, w, 38, line=LINE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.5, lw=1)
    tf = s.text_frame
    for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'):
        setattr(tf, m, 0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = t
    r.font.name = FONT
    r.font.size = fs(size)
    r.font.bold = True
    r.font.color.rgb = WHITE
    return w


def pill(slide, x, y, t, filled=True, size=14):
    w = len(t) * size * 0.72 + 30
    s = box(slide, x, y, w, 30, fill=YEL if filled else None, line=None if filled else YEL,
            shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.5, lw=1.5)
    tf = s.text_frame
    for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'):
        setattr(tf, m, 0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = t
    r.font.name = FONT
    r.font.size = fs(size)
    r.font.bold = True
    r.font.color.rgb = BG if filled else YEL
    r._r.get_or_add_rPr().set('spc', str(int(.08 * size * 50)))
    return w


def base(slide, n, sub, kicker, title):
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = BG
    # geometria: faixa diagonal sutil + marca amarela no canto
    g = box(slide, 1180, -200, 760, 1500, fill=RGBColor(0x11, 0x11, 0x11), shape=MSO_SHAPE.PARALLELOGRAM,
            name='Geometria')
    g.adjustments[0] = 0.32
    box(slide, 0, 860, 14, 220, fill=YEL, name='Marca')
    text(slide, 100, 50, 200, 50, 'realme', size=34, color=YEL, bold=True, anchor='m')
    box(slide, 240, 62, 1, 26, fill=LINE)
    text(slide, 268, 50, 1000, 50, sub.upper(), size=20, color=SOFT, spacing=.14, anchor='m')
    text(slide, 1620, 50, 200, 50, [(f'0{n}', {'color': YEL, 'bold': True}), (' / 03', {'bold': True})],
         size=20, align='r', anchor='m', spacing=.05)
    text(slide, 100, 126, 1100, 32, kicker.upper(), size=20, color=YEL, bold=True, spacing=.2)
    text(slide, 100, 160, 1500, 80, title, size=58, bold=True, spacing=-.03)


def source(slide, t):
    text(slide, 620, 1030, 1200, 24, t, size=15, color=SOFTER, align='r')


def notes(slide, lines):
    slide.notes_slide.notes_text_frame.text = '\n'.join('• ' + l for l in lines)


def message(slide, y, runs):
    box(slide, 100, y, 6, 64, fill=YEL)
    text(slide, 132, y, 1690, 64, runs, size=28, anchor='m')


def set_chart_layout(chart, x, y, w, h):
    """layout manual (inner) da área de plotagem, em frações do quadro do gráfico."""
    plotArea = chart._chartSpace.find('.//' + qn('c:plotArea'))
    old = plotArea.find(qn('c:layout'))
    if old is not None:
        plotArea.remove(old)
    lay = etree.SubElement(plotArea, qn('c:layout'))
    plotArea.remove(lay)
    plotArea.insert(0, lay)
    ml = etree.SubElement(lay, qn('c:manualLayout'))
    for tag, val in (('layoutTarget', 'inner'), ('xMode', 'edge'), ('yMode', 'edge'),
                     ('x', x), ('y', y), ('w', w), ('h', h)):
        etree.SubElement(ml, qn('c:' + tag)).set('val', str(val))


def no_chart_bg(chart):
    cs = chart._chartSpace
    for parent in (cs.find(qn('c:chart')).find(qn('c:plotArea')), cs):
        sp = parent.find(qn('c:spPr'))
        if sp is None:
            sp = etree.SubElement(parent, qn('c:spPr'))
        for c in list(sp):
            sp.remove(c)
        etree.SubElement(sp, qn('a:noFill'))
        ln = etree.SubElement(sp, qn('a:ln'))
        etree.SubElement(ln, qn('a:noFill'))
    # spPr do chartSpace precisa vir antes de txPr/externalData etc.: reposiciona
    sp = cs.find(qn('c:spPr'))
    cs.remove(sp)
    cs.insert(list(cs).index(cs.find(qn('c:chart'))) + 1, sp)


def color_point(series, idx, rgb):
    pt = series.points[idx]
    pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = rgb


# ================================================================ SLIDE 1
s1 = prs.slides.add_slide(BLANK)
base(s1, 1, 'L1 · Carapicuíba · 01/11 a 30/11/2026', '01 · O que entreguei?', 'Meta 3 superada em Aparelhos e Acessórios')

label(s1, 100, 318, 700, 'Faturamento total · novembro')
text(s1, 100, 348, 1000, 190, [('R$ ', {'size': 64, 'color': YEL}), ('363.480,75', {'size': 150})],
     bold=True, anchor='b', spacing=-.04, name='Faturamento')
pv = box(s1, 100, 526, 250, 44, fill=RGBColor(0x14, 0x2B, 0x1C), shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.5)
text(s1, 100, 526, 250, 44, '▲ 13,9% vs outubro', size=22, bold=True, color=UP, align='c', anchor='m')

kx = 100
for lab, val, cur, dt, up in (('Vendas', '247', False, '▲ 43,6%', True), ('Ticket médio', '1.471,58', True, '▼ 20,7%', False),
                      ('Margem', '46,8%', False, '▼ 1,5 p.p.', False), ('Lucro bruto', '169.963,70', True, '▲ 10,3%', True)):
    wv = len(val) * 40 * 0.62 + (60 if cur else 0)
    label(s1, kx, 648, max(wv, 200), lab, size=15)
    runs = ([('R$ ', {'size': 24, 'color': SOFT})] if cur else []) + [(val, {})]
    text(s1, kx, 678, wv + 30, 60, runs, size=42, bold=True)
    text(s1, kx, 736, max(wv, 200), 24, [(dt, {'bold': True, 'color': UP if up else DOWN}), (' vs out.', {'color': SOFTER})], size=16)
    kx += wv + 30
    if lab != 'Lucro bruto':
        box(s1, kx, 648, 1, 110, fill=LINE)
        kx += 34

# --- gráfico de atingimento (nativo: colunas empilhadas até a meta + excedente)
label(s1, 1130, 272, 500, 'Atingimento da Meta 3')
bw = pill(s1, 1530, 264, '2 DE 3 ACIMA DA META 3', size=16)
CHX, CHY, CHW, CHH = 1130, 350, 690, 440
cd = CategoryChartData()
cd.categories = ['Aparelhos', 'Acessórios + cases', 'Pitzi / Seguro']
cd.add_series('Até a Meta 3', (100.0, 100.0, 47.4), number_format='0.0"%"')
cd.add_series('Acima da Meta 3', (13.5, 11.7, 0.0), number_format='0.0"%"')
gf = s1.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, px(CHX), px(CHY), px(CHW), px(CHH), cd)
gf.name = 'Gráfico atingimento Meta 3'
ch = gf.chart
ch.has_legend = False
ch.has_title = False
ch.font.name = FONT
ch.font.size = Pt(9)
no_chart_bg(ch)
plot = ch.plots[0]
plot.gap_width = 47
plot.overlap = 100
sA, sB = plot.series
sA.format.fill.solid(); sA.format.fill.fore_color.rgb = BAR
sB.format.fill.solid(); sB.format.fill.fore_color.rgb = YEL
color_point(sA, 2, BARDIM)
va = ch.value_axis
va.minimum_scale = 0
va.maximum_scale = 120
va.major_unit = 100
va.has_major_gridlines = False
va.visible = False
ca = ch.category_axis
ca.visible = False
ca.format.line.color.rgb = LINE
PL_X, PL_Y, PL_W, PL_H = 0.03, 0.0, 0.94, 1.0
set_chart_layout(ch, PL_X, PL_Y, PL_W, PL_H)
# rótulos (caixas de texto alinhadas à geometria do gráfico)
px0, pw = CHX + PL_X * CHW, PL_W * CHW
catw = pw / 3


def yv(v):
    return CHY + CHH * (1 - v / 120)


hline(s1, CHX, CHY + CHH, CHW, LINE, 2)
ml = s1.shapes.add_connector(1, px(CHX), px(yv(100)), px(CHX + CHW), px(yv(100)))
ml.name = 'Linha Meta 3 (100%)'
ml.line.color.rgb = YEL
ml.line.width = Pt(1.5)
ml.line.dash_style = MSO_LINE_DASH_STYLE.DASH
text(s1, CHX + CHW - 120, yv(100) - 28, 120, 22, 'META 3', size=16, color=YEL, bold=True, align='r', spacing=.1)
cats = [('Aparelhos', '113,5%', 113.5, 'R$ 342,2 mil', 'meta R$ 301,5 mil', WHITE, SOFTER),
        ('Acessórios + cases', '111,7%', 111.7, 'R$ 20,7 mil', 'meta R$ 18,5 mil', WHITE, SOFTER),
        ('Pitzi / Seguro', '47,4%', 47.4, 'R$ 4,7 mil', 'faltaram R$ 5.223,21', SOFT, DOWN)]
for i, (nm, pct, v, real, meta, pc, mc) in enumerate(cats):
    cx = px0 + catw * (i + 0.5)
    top = yv(v)
    if v < 100:
        gx = cx - catw / (1 + 0.47) / 2
        box(s1, gx, yv(100), catw / 1.47, yv(v) - yv(100), line=DOWN, dash=MSO_LINE_DASH_STYLE.DASH, lw=1.25, name='Falta para a Meta 3')
    text(s1, cx - 120, top - 66, 240, 56, pct, size=46, bold=True, color=pc, align='c', anchor='b')
    text(s1, cx - 120, CHY + CHH + 14, 240, 30, nm, size=22, bold=True, align='c')
    text(s1, cx - 120, CHY + CHH + 44, 240, 24, real, size=17, color=SOFT, align='c')
    text(s1, cx - 120, CHY + CHH + 68, 240, 24, meta, size=16, color=mc, align='c', bold=(i == 2))

team = [('Gabriela', 74416.50), ('Felipe', 72855.69), ('Carolaine', 72753.57), ('Nayara', 72115.00),
        ('Ana Paula', 71332.99)]


def brl(v):
    s = f'{v:,.2f}'.replace(',', 'X').replace('.', ',').replace('X', '.')
    return 'R$ ' + s


message(s1, 906, [('Crescemos pelo volume: ', {'bold': True}), ('+43,6% em vendas. ', {'bold': True, 'color': UP}),
                   ('As alavancas de dezembro são ', {'color': SOFT}), ('ticket médio e seguro.', {'bold': True, 'color': YEL})])
source(s1, 'Fonte: PDV Nalu, 01–30/11/2026 · Carta Meta Gerente, Novembro/2026')
notes(s1, ['Novembro fechou em R$ 363,5 mil, 13,9% acima de outubro.',
           'Superamos a Meta 3 em Aparelhos (113,5%) e Acessórios (111,7%): 2 das 3 categorias.',
           'Pitzi ficou em 47,4%: é o ponto fraco do mês e é prioridade em dezembro.',
           'O crescimento veio do volume: 247 vendas, +43,6%. O ticket caiu 20,7% e a margem 1,5 p.p.'])

# ================================================================ SLIDE 2
s2 = prs.slides.add_slide(BLANK)
base(s2, 2, 'L1 · Carapicuíba · Novembro 2026', '02 · Por que entreguei?', 'Ações que viraram resultado')


def col_title(slide, x, w, sym, t, filled, col=YEL):
    o = box(slide, x, 290, 30, 30, fill=col if filled else None, line=None if filled else col,
            shape=MSO_SHAPE.OVAL, lw=2)
    text(slide, x, 290, 30, 30, sym, size=14, bold=True, color=BG if filled else col, align='c', anchor='m')
    text(slide, x + 44, 290, w - 44, 30, t.upper(), size=18, bold=True, spacing=.2, anchor='m')
    hline(slide, x, 338, w, LINE, 2)


col_title(s2, 100, 500, '▲', 'O que eu fiz → resultado', True)
drivers = [('2 de 3', WHITE, 'Acompanhamento diário', '', 'categorias na Meta 3'),
           ('5 de 5', WHITE, 'Feedback individual', '', 'vendedores na Meta 3'),
           ('+333%', UP, 'Financeira própria PayMobi', '', 'de 10 para 42 vendas'),
           ('+31,5%', UP, 'Redes sociais', '', 'digital: 54,8% do faturamento'),
           ('+18,3%', UP, 'Indicações', '', '37 vendas + 5 pelo WhatsApp')]
for i, (b, bc, t1, t1b, t2) in enumerate(drivers):
    y = 350 + i * 72
    text(s2, 100, y + 10, 190, 54, b, size=42, bold=True, color=bc, anchor='m')
    text(s2, 302, y + 10, 300, 54, [[(t1, {'bold': True, 'color': WHITE}), (t1b, {})], [(t2, {})]], size=19, color=SOFT, anchor='m', line=1.05)
    if i < 4:
        hline(s2, 100, y + 72, 500, RGBColor(0x24, 0x24, 0x24), 1)

col_title(s2, 660, 520, '▼', 'O que ficou abaixo', False, DOWN)
# medidor Pitzi (rosca nativa)
gd = CategoryChartData()
gd.categories = ['Realizado', 'Falta para a Meta 3']
gd.add_series('Pitzi', (47.4, 52.6))
gauge = s2.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, px(660), px(368), px(140), px(140), gd)
gauge.name = 'Medidor Pitzi 47,4%'
gc = gauge.chart
gc.has_legend = False
gc.has_title = False
no_chart_bg(gc)
gser = gc.plots[0].series[0]
color_point(gser, 0, BAR)
color_point(gser, 1, DOWN)
for pt_i in (0, 1):
    gser.points[pt_i].format.line.fill.background()
hole = gc._chartSpace.find('.//' + qn('c:holeSize'))
if hole is not None:
    hole.set('val', '78')
text(s2, 824, 380, 356, 30, 'Pitzi / Seguro', size=24, bold=True)
text(s2, 824, 408, 356, 36, '47,4% da Meta 3', size=26, bold=True)
text(s2, 824, 448, 356, 76, [[('▼ 72,8%', {'bold': True, 'color': DOWN}), (' vs outubro', {})],
                             [('Seguro virou anual e passou a consumir o limite do cartão', {})]], size=19, color=SOFT, line=1.1)
hline(s2, 660, 528, 520, RGBColor(0x24, 0x24, 0x24), 1)
text(s2, 660, 550, 210, 80, '▼ 20,7%', size=44, bold=True, color=DOWN, anchor='m')
text(s2, 878, 546, 302, 32, 'Ticket médio', size=24, bold=True)
text(s2, 878, 580, 302, 50, 'R$ 1.471,58 · vendemos mais, por venda menor', size=19, color=SOFT, line=1.1)
hline(s2, 660, 652, 520, RGBColor(0x24, 0x24, 0x24), 1)
text(s2, 660, 670, 520, 32, 'Não executei em novembro', size=24, bold=True)
text(s2, 660, 712, 520, 90, [[('✕  ', {'bold': True, 'color': DOWN}), ('Reativação da base pelo WhatsApp', {})],
                             [('✕  ', {'bold': True, 'color': DOWN}), ('Provas sociais (vídeos de clientes)', {})],
                             [('→ entram no plano de dezembro', {'bold': True, 'color': YEL})]], size=19, color=SOFT, line=1.15)

col_title(s2, 1240, 580, '5', 'Equipe · 5 de 5 na Meta 3', False)
box(s2, 1240, 388, 580, 44, fill=YEL, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08, name='Plataforma')
text(s2, 1240, 388, 580, 44, 'R$ 363,4 mil · resultado da loja', size=24, bold=True, color=BG, align='c',
     anchor='m')
pd = CategoryChartData()
pd.categories = [n for n, _ in team]
pd.add_series('Faturamento novembro', [v for _, v in team], number_format='#,##0.00')
pc = s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, px(1240), px(432), px(580), px(314), pd)
pc.name = 'Pilares da equipe'
pch = pc.chart
pch.has_legend = False
pch.has_title = False
no_chart_bg(pch)
pplot = pch.plots[0]
pplot.gap_width = 26
pser = pplot.series[0]
pser.format.fill.solid(); pser.format.fill.fore_color.rgb = BAR
color_point(pser, 0, YEL)
pva = pch.value_axis
pva.minimum_scale = 0
pva.maximum_scale = 74416.50 / 0.955
pva.has_major_gridlines = False
pva.visible = False
pch.category_axis.visible = False
set_chart_layout(pch, 0.0, 0.0, 1.0, 1.0)
hline(s2, 1240, 746, 580, LINE, 2)
pw2 = 580 / 5
for i, (nm, v) in enumerate(team):
    cx = 1240 + pw2 * (i + 0.5)
    text(s2, cx - 70, 756, 140, 28, nm, size=19, bold=True, align='c')
    text(s2, cx - 70, 784, 140, 24, f'{v / 1000:.1f} mil'.replace('.', ','), size=17, color=SOFT, align='c')
for i in range(5):
    text(s2, 1240 + pw2 * (i + 0.5) - 70, 812, 140, 22, '✓ Meta 3', size=16, bold=True, color=YEL, align='c')
text(s2, 1240, 848, 580, 34, 'Todos os 5 vendedores bateram a Meta 3.', size=22, bold=True)

message(s2, 922, [('Resultado se lê com números ', {'bold': True}),
                              ('e com pessoas. ', {'bold': True, 'color': YEL}),
                              ('Estrutura completa é a base para transformar capacidade em produtividade.',
                               {'color': SOFT})])
source(s2, 'Fonte: PDV Nalu, 01–30/11/2026 · comparativos da loja vs 01–30/10/2026 · PayMobi: formas de pagamento')
notes(s2, ['Acompanhamento diário e correção de desvios: 2 das 3 categorias na Meta 3.',
           'Feedback individual: todos os 5 vendedores bateram a Meta 3.',
           'PayMobi, nossa financeira própria: de 10 para 42 vendas (+333%).',
           'Redes sociais: digital +31,5%, já é 54,8% do faturamento. Indicações: +18,3%, mais 5 vendas por indicação no WhatsApp.',
           'Seguro caiu 72,8%: virou anual e consome o limite do cartão; só a UME financia junto. Ticket caiu 20,7%.',
           'Não executei: reativação da base no WhatsApp e provas sociais. Entram em dezembro.'])

# ================================================================ SLIDE 3
s3 = prs.slides.add_slide(BLANK)
base(s3, 3, 'L1 · Carapicuíba · Dezembro 2026', '03 · Como vou evoluir?', 'Plano para o pico do Natal')
box(s3, 1220, 128, 600, 118, line=YEL, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1,
    dash=MSO_LINE_DASH_STYLE.DASH, lw=1.5, name='Objetivo dezembro')
text(s3, 1248, 150, 560, 24, 'OBJETIVO COMERCIAL DE DEZEMBRO', size=16, bold=True, color=YEL, spacing=.2)
text(s3, 1248, 178, 400, 50, 'R$ ______________', size=40, bold=True, name='Meta dezembro (preencher)')
text(s3, 1560, 204, 236, 24, 'a definir pelo gerente', size=17, color=SOFTER, bold=True, align='r')

cards = [
    ('01', '● DIÁRIA', True, 'Performance comercial',
     ['Seguro em todo atendimento, valor por mês', 'UME: seguro no boleto · cartão: parcelado', 'Pouco limite no cartão: seguro de Tela', 'Elevar ticket médio e venda agregada'],
     ['Faturamento', 'Ticket médio', 'Acessórios por venda', 'Atingimento Pitzi'],
     [('R$ 1.471,58', 'ticket médio'), ('14 de 247', 'vendas com seguro')]),
    ('02', '◆ FEEDBACK SEMANAL', False, 'Desenvolvimento da equipe',
     ['Objetivos individuais acompanhados no dia a dia', 'Feedback individual e pontos de melhoria', 'Boas práticas de abordagem e fechamento'],
     ['Atingimento individual', 'Produtividade', 'Ticket médio', 'Venda agregada'],
     [('5 de 5', 'vendedores na Meta 3')]),
    ('03', '● DIÁRIA', True, 'Operação de Natal',
     ['Redes sociais com provas sociais', 'Reativar a base de clientes pelo WhatsApp', 'Escala nos picos e estoque sem ruptura'],
     ['Faturamento diário', 'Evolução da meta', 'Disponibilidade', 'Produtividade'],
     [('R$ 12,1 mil', 'faturamento por dia'), ('54,8%', 'faturamento digital')]),
]
CW, CG, CY, CH = (1720 - 60) / 3, 30, 282, 574
for ci, (num, freq, filled, name, acts, kpis, starts) in enumerate(cards):
    x = 100 + ci * (CW + CG)
    box(s3, x, CY, CW, CH, fill=CARD, line=RGBColor(0x23, 0x23, 0x23), shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.03, lw=1, name=f'Cartão {num}')
    box(s3, x + 14, CY, CW - 28, 4, fill=RGBColor(0x6B, 0x57, 0x10))
    ix, iw = x + 32, CW - 64
    text(s3, ix, CY + 30, 80, 30, num, size=22, bold=True, color=YEL, anchor='m', spacing=.1)
    pw_ = len(freq) * 14 * 0.72 + 30
    pill(s3, x + CW - 32 - pw_, CY + 30, freq, filled=filled)
    text(s3, ix, CY + 74, iw, 44, name, size=36, bold=True, spacing=-.02)
    text(s3, ix, CY + 144, iw, 20, 'O QUE VOU FAZER', size=14, bold=True, color=SOFT, spacing=.2)
    text(s3, ix, CY + 166, iw, 120, [[('–  ', {'color': YEL, 'bold': True}), (a, {})] for a in acts], size=19, color=SOFT, line=1.12)
    text(s3, ix, CY + 300 + 28 * (len(acts) - 3), iw, 20, 'COMO VOU MEDIR', size=14, bold=True, color=SOFT, spacing=.2)
    cx_, cy_ = ix, CY + 328 + 28 * (len(acts) - 3)
    for k in kpis:
        w_ = len(k) * 16 * 0.56 + 26
        if cx_ + w_ > ix + iw:
            cx_, cy_ = ix, cy_ + 46
        chip(s3, cx_, cy_, k, size=16, w=w_)
        cx_ += w_ + 8
    hline(s3, ix, CY + 450, iw, LINE, 1)
    text(s3, ix, CY + 464, iw, 20, 'PONTO DE PARTIDA · NOVEMBRO', size=14, bold=True, color=YEL, spacing=.2)
    sx = ix
    for big, small in starts:
        bw_ = max(len(big) * 40 * 0.6, len(small) * 17 * 0.55)
        text(s3, sx, CY + 488, bw_ + 20, 50, big, size=40, bold=True)
        text(s3, sx, CY + 538, bw_ + 40, 24, small, size=17, color=SOFT)
        sx += bw_ + 40

box(s3, 100, 878, 1720, 88, fill=RGBColor(0x26, 0x20, 0x08), line=RGBColor(0x6B, 0x57, 0x10), shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.18, lw=1, name='Foco nº 1')
pill(s3, 132, 907, 'FOCO Nº 1', size=15)
text(s3, 300, 878, 900, 88, [('1 seguro por dia', {'bold': True, 'color': YEL}), (' leva o Pitzi à Meta 3', {'bold': True})], size=30, anchor='m')
text(s3, 1180, 878, 608, 88, [[('≈ 30 seguros', {'bold': True, 'color': WHITE}), (' no mês × R$ 336,63 de ticket médio', {})],
                              [('em novembro foram ', {}), ('14', {'bold': True, 'color': WHITE}), (' · faltaram ≈ 16', {})]], size=17, color=SOFT, align='r', anchor='m', line=1.1)
text(s3, 100, 1016, 1200, 28, [('Responsável: ', {}), ('gerente da unidade', {'bold': True, 'color': WHITE}),
                               (' · Equipe completa: ', {}), ('5 vendedores', {'bold': True, 'color': WHITE})],
     size=18, color=SOFT)
source(s3, 'PDV Nalu, 01–30/11/2026 · ticket médio de seguro = R$ 4.712,79 ÷ 14 · Meta 3 dos vendedores: informada pelo gerente')
notes(s3, ['Três frentes para o pico do Natal: o que vou fazer, como vou medir e com que frequência.',
           'Foco nº 1 é o seguro: 1 por dia leva o Pitzi à Meta 3 (≈ 30 no mês; em novembro foram 14).',
           'Como: oferecer em todo atendimento falando do valor por mês (≈ R$ 28); na UME, seguro no boleto e acessório à parte; no cartão, parcelado; sem limite, o seguro de Tela, que é mais barato.',
           'Equipe (feedback semanal): manter os 5 de 5 na Meta 3 com objetivos individuais e boas práticas.',
           'Natal (diária): redes com provas sociais, reativação da base no WhatsApp, escala reforçada nos horários de maior movimento e estoque sem ruptura.',
           'Fechar com o objetivo de dezembro: R$ ______.'])

OUT.parent.mkdir(parents=True, exist_ok=True)
prs.save(OUT)
print('ok ->', OUT)
