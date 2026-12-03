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
    # roteiro fica só no roteiro.md (não vai para o arquivo compartilhado)
    return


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
box(s1, 362, 526, 240, 44, fill=RGBColor(0x14, 0x2B, 0x1C), shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.5)
text(s1, 362, 526, 240, 44, '▲ 18,9% vs nov/25', size=22, bold=True, color=UP, align='c', anchor='m')
box(s1, 614, 526, 392, 44, line=LINE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.5, lw=1)
text(s1, 614, 526, 392, 44, '88,7% da meta desafio de R$ 410 mil', size=20, bold=True, color=SOFT, align='c', anchor='m')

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
    text(s1, cx - 120, CHY + CHH + 42, 240, 28, real, size=21, bold=True, color=WHITE, align='c')
    text(s1, cx - 120, CHY + CHH + 70, 240, 24, meta, size=16, color=mc, align='c', bold=(i == 2))

team = [('Gabriela', 74416.50), ('Felipe', 72855.69), ('Carolaine', 72753.57), ('Nayara', 72115.00),
        ('Ana Paula', 71332.99)]


def brl(v):
    s = f'{v:,.2f}'.replace(',', 'X').replace('.', ',').replace('X', '.')
    return 'R$ ' + s


# por que o ticket caiu (ação Black do fone a R$ 1)
box(s1, 100, 786, 980, 98, fill=CARD if 'CARD' in globals() else RGBColor(0x15, 0x15, 0x15), shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.12, name='Por que o ticket caiu')
box(s1, 100, 786, 4, 98, fill=YEL)
text(s1, 126, 798, 900, 20, 'POR QUE O TICKET CAIU', size=13, bold=True, color=YEL, spacing=.2)
text(s1, 126, 822, 930, 56, [('47 vendas do fone a R$ 1', {'bold': True, 'color': WHITE}), (' (ação Black para quem comprou na pré-Black) entram na conta. Sem elas, o ticket é ', {}), ('R$ 1.842,87', {'bold': True, 'color': YEL}), (': só ', {}), ('0,7% abaixo', {'bold': True, 'color': WHITE}), (' de outubro.', {})], size=19, color=SOFT, line=1.1)

message(s1, 906, [('Crescemos pelo volume. ', {'bold': True}),
                   ('Para dezembro, as alavancas são ', {'color': SOFT}), ('ticket médio e acessórios.', {'bold': True, 'color': YEL})])
source(s1, 'Fonte: PDV Nalu, 01–30/11/2026 · Carta Meta Gerente, novembro/2026')
notes(s1, ['Novembro fechou em R$ 363,5 mil: +13,9% sobre outubro e +18,9% sobre novembro do ano passado.',
           'Ficamos em 88,7% da meta desafio de R$ 410 mil: o recorde não veio, mas o salto sobre 2025 foi real.',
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
acts2 = [('Financeira própria PayMobi', '+333%', 'de 10 para 42 vendas'),
         ('Redes sociais', '+31,5%', 'no digital · já é 54,8% do faturamento'),
         ('Indicações', '+18,3%', 'em indicações · +5 vendas pelo WhatsApp')]
for i, (k, v, sub) in enumerate(acts2):
    y = 360 + i * 157
    text(s2, 100, y, 500, 28, k, size=20, bold=True)
    text(s2, 100, y + 26, 500, 72, v, size=60, bold=True, color=UP, spacing=-.03)
    text(s2, 100, y + 100, 500, 26, sub, size=18, color=SOFT)
    if i < 2:
        hline(s2, 100, y + 142, 500, RGBColor(0x24, 0x24, 0x24), 1)

col_title(s2, 660, 520, '▼', 'O que travou', False, DOWN)
text(s2, 660, 360, 520, 28, 'Seguro Pitzi', size=20, bold=True)
text(s2, 660, 386, 520, 72, '▼ 72,8%', size=60, bold=True, color=DOWN, spacing=-.03)
text(s2, 660, 460, 520, 26, 'vs outubro · a regra mudou:', size=18, color=SOFT)
for i, (tag, col, t) in enumerate([('ANTES', SOFTER, 'mensal, sem usar o limite do cartão'),
                                   ('AGORA', DOWN, 'anual, consome o limite do cartão'),
                                   ('SÓ UME', DOWN, 'financia o seguro + combo de acessório à parte')]):
    yy = 498 + i * 33
    text(s2, 660, yy + 3, 86, 22, tag, size=13, bold=True, color=col, spacing=.12)
    text(s2, 746, yy, 434, 26, t, size=18, color=SOFT)
hline(s2, 660, 612, 520, RGBColor(0x24, 0x24, 0x24), 1)
text(s2, 660, 634, 520, 28, 'Não executei', size=20, bold=True)
text(s2, 660, 666, 520, 90, [[('✕  ', {'bold': True, 'color': DOWN}), ('Reativação da base pelo WhatsApp', {})],
                             [('✕  ', {'bold': True, 'color': DOWN}), ('Provas sociais com clientes', {})],
                             [('→ entram no plano de dezembro', {'bold': True, 'color': YEL})]], size=19, color=SOFT, line=1.15)

col_title(s2, 1240, 580, '5', 'Gestão da equipe → 5 de 5 na Meta 3', False)
base_y, pw2 = 712, 580 / 5
for i, (nm, v) in enumerate(team):
    first = i == 0
    h = 270 * v / team[0][1]
    cx = 1240 + pw2 * (i + 0.5)
    text(s2, cx - 70, base_y - h - 40, 140, 30, f'R$ {v / 1000:.1f} mil'.replace('.', ','), size=19, bold=True, color=YEL if first else WHITE, align='c')
    b = box(s2, cx - 42, base_y - h, 84, h, fill=YEL if first else RGBColor(0xDC, 0xDC, 0xDC), shape=MSO_SHAPE.ROUND_2_SAME_RECTANGLE, name=f'Coluna {nm}')
    b.adjustments[0] = 0.17
    text(s2, cx - 70, base_y + 12, 140, 28, nm, size=19, bold=True, align='c')
    box(s2, cx - 48, base_y + 46, 96, 30, fill=RGBColor(0x2A, 0x23, 0x08), line=RGBColor(0x8A, 0x70, 0x12), shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.5, lw=1)
    text(s2, cx - 48, base_y + 46, 96, 30, '✓ Meta 3', size=15, bold=True, color=YEL, align='c', anchor='m')
hline(s2, 1240, base_y, 580, LINE, 2)
text(s2, 1240, 816, 580, 56, [[('Acompanhamento diário e feedback individual:', {})], [('todos os 5 vendedores bateram a Meta 3.', {'bold': True, 'color': WHITE})]], size=20, color=SOFT, line=1.1)

message(s2, 922, [('O crescimento veio do time, com gestão de perto. ', {'bold': True}),
                  ('O que travou foi o seguro, e ele ', {'color': SOFT}),
                  ('tem plano próprio para dezembro.', {'bold': True, 'color': YEL})])
source(s2, 'Fonte: PDV Nalu, comparativos vs 01–30/10/2026 · Meta 3 dos vendedores: informada pelo gerente')
notes(s2, ['O crescimento veio de gestão: PayMobi, nossa financeira própria, foi de 10 para 42 vendas (+333%).',
           'Redes sociais: o digital cresceu 31,5% e já é 54,8% do faturamento. Indicações: +18,3%.',
           'Acompanhamento diário e feedback individual: todos os 5 vendedores bateram a Meta 3.',
           'O que travou foi o seguro (−72,8%): virou anual e consome o limite do cartão; só a UME financia junto.',
           'Não executei a reativação da base no WhatsApp nem as provas sociais. Entram em dezembro.'])

# ================================================================ SLIDE 3
s3 = prs.slides.add_slide(BLANK)
base(s3, 3, 'L1 · Carapicuíba · Dezembro 2026', '03 · Como vou evoluir?', 'Plano para o pico do Natal')
box(s3, 1220, 128, 600, 118, line=YEL, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1,
    dash=MSO_LINE_DASH_STYLE.DASH, lw=1.5, name='Objetivo dezembro')
text(s3, 1248, 150, 560, 24, 'META DESAFIO DE DEZEMBRO', size=16, bold=True, color=YEL, spacing=.2)
text(s3, 1248, 178, 230, 56, 'R$ 400 mil', size=40, bold=True, anchor='m', name='Meta dezembro')
text(s3, 1494, 178, 310, 56, [[('+10% vs nov/26', {})], [('R$ 13,3 mil por dia aberto', {})]], size=17, bold=True, color=SOFT, anchor='m', line=1.05)

cards = [
    ('01', '● DIÁRIA', True, 'Performance comercial',
     ['Acompanhar a meta do dia', 'Elevar o ticket com venda completa', 'Corrigir desvios da meta no mesmo dia'],
     ['Faturamento', 'Ticket médio', 'Acessórios por venda']),
    ('02', '◆ FEEDBACK SEMANAL', False, 'Desenvolvimento da equipe',
     ['Objetivo individual para cada vendedor', 'Feedback individual toda semana', 'Simulação de vendas semanal no horário calmo'],
     ['Atingimento individual', 'Produtividade', 'Venda agregada']),
    ('03', '● DIÁRIA', True, 'Operação de Natal',
     ['Provas sociais nas redes', 'Reativar a base de clientes pelo WhatsApp', 'Escala planejada para os picos', 'Antecipar a ruptura dos mais vendidos'],
     ['Faturamento diário', 'Clientes reativados', 'Ruptura de estoque']),
]
CW, CG, CY, CH = (1720 - 60) / 3, 30, 282, 430
for ci, (num, freq, filled, name, acts, kpis) in enumerate(cards):
    x = 100 + ci * (CW + CG)
    box(s3, x, CY, CW, CH, fill=CARD, line=RGBColor(0x23, 0x23, 0x23), shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.04, lw=1, name=f'Cartão {num}')
    box(s3, x + 14, CY, CW - 28, 4, fill=RGBColor(0x6B, 0x57, 0x10))
    ix, iw = x + 32, CW - 64
    text(s3, ix, CY + 30, 80, 30, num, size=22, bold=True, color=YEL, anchor='m', spacing=.1)
    pw_ = len(freq) * 14 * 0.72 + 30
    pill(s3, x + CW - 32 - pw_, CY + 30, freq, filled=filled)
    text(s3, ix, CY + 74, iw, 44, name, size=34, bold=True, spacing=-.02)
    text(s3, ix, CY + 140, iw, 20, 'O QUE VOU FAZER', size=14, bold=True, color=SOFT, spacing=.2)
    text(s3, ix, CY + 166, iw, 120, [[('–  ', {'color': YEL, 'bold': True}), (a, {})] for a in acts], size=19, color=SOFT, line=1.12)
    ex = 28 * (len(acts) - 3)
    text(s3, ix, CY + 270 + ex, iw, 20, 'COMO VOU MEDIR', size=14, bold=True, color=SOFT, spacing=.2)
    cx_, cy_ = ix, CY + 298 + ex
    for k in kpis:
        w_ = len(k) * 16 * 0.56 + 26
        if cx_ + w_ > ix + iw:
            cx_, cy_ = ix, cy_ + 46
        chip(s3, cx_, cy_, k, size=16, w=w_)
        cx_ += w_ + 8

# faixa do foco nº 1: seguro
box(s3, 100, 740, 1720, 220, fill=RGBColor(0x26, 0x20, 0x08), line=RGBColor(0x8A, 0x70, 0x12), shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08, lw=1, name='Meta 3 · Seguro')
pill(s3, 140, 772, 'META 3 · SEGURO', size=15)
text(s3, 140, 812, 800, 64, [('1 seguro por dia', {'bold': True, 'color': YEL}), (' leva o Pitzi à Meta 3', {'bold': True})], size=44, spacing=-.02, anchor='m')
text(s3, 140, 880, 800, 28, '≈ 30 no mês · seguro oferecido em 100% das vendas · acompanhamento diário', size=19, color=SOFT)
box(s3, 960, 770, 1, 160, fill=RGBColor(0x8A, 0x70, 0x12))
text(s3, 1000, 776, 780, 20, 'COMO VOU VENDER', size=14, bold=True, color=YEL, spacing=.2)
text(s3, 1000, 804, 800, 150, [[('→  ', {'bold': True, 'color': YEL}), (k, {'bold': True, 'color': WHITE}), (t, {})] for k, t in [
    ('Em toda venda: ', 'oferecer acessório e seguro'),
    ('UME: ', 'seguro no boleto, acessório no cartão ou PIX'),
    ('PayJoy e PayMobi: ', 'acessório no boleto, seguro no cartão'),
    ('Cliente com pouco limite: ', 'oferecer o seguro de Tela')]], size=20, color=SOFT, line=1.3)
text(s3, 100, 1016, 1200, 28, [('Responsável: ', {}), ('Gerente Carapicuíba', {'bold': True, 'color': WHITE})], size=18, color=SOFT)
source(s3, 'Seguro: ≈ 30 no mês para a Meta 3, pelo valor médio do seguro em novembro')
notes(s3, ['Foco nº 1 é o seguro: 1 por dia leva o Pitzi à Meta 3 (≈ 30 no mês; em novembro foram 14).',
           'Como: em toda venda, oferecer acessório e seguro. UME: seguro no boleto e acessório no cartão ou PIX. PayJoy e PayMobi: acessório no boleto e seguro no cartão. Cliente com pouco limite: seguro de Tela.',
           'Performance (diária): acessório e seguro em toda venda, ticket médio e correção de desvios no mesmo dia.',
           'Equipe (feedback semanal): objetivo individual e simulação de vendas uma vez por semana, no horário de menor movimento: um faz o cliente, o outro pratica a oferta de acessório e seguro.',
           'Natal (diária): provas sociais, reativação da base no WhatsApp, escala planejada para os picos (sexta à noite e sábado) e gestão da ruptura: pedir os mais vendidos antes de acabar.',
           'Meta desafio de dezembro: R$ 400 mil (+10% sobre novembro, R$ 12,9 mil por dia). Se perguntarem: em 2025, dezembro vendeu 2,6% mais que novembro, então dezembro não costuma cair.'])

OUT.parent.mkdir(parents=True, exist_ok=True)
prs.save(OUT)
print('ok ->', OUT)
