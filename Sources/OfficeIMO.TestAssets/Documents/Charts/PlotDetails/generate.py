"""Reproduce the chart plot-detail cohort using the existing Office chart package writer."""
import importlib.util
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('automatic_colors', HERE.parent / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)
g.SLIDES = []

QUARTERS = ["Q1", "Q2", "Q3", "Q4", "Q5", "Q6"]
IDS = '<c:axId val="5001"/><c:axId val="5002"/>'
NO_FILL = '<a:noFill/>'


def solid(color):
    return '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % color


def paint(fill='', line='', width=None):
    outline = '<a:ln%s>%s</a:ln>' % (' w="%d"' % width if width else '', line) if line else ''
    return '<c:spPr>%s%s</c:spPr>' % (fill, outline)


def marker(symbol, size=7, properties=''):
    return '<c:marker><c:symbol val="%s"/><c:size val="%d"/>%s</c:marker>' % (symbol, size, properties)


NO_MARKER = '<c:marker><c:symbol val="none"/></c:marker>'


def end(body, extra):
    return body.replace('</c:ser>', extra + '</c:ser>')


def add(title, group, axes=None, legend=False, after_axes=''):
    chart = g.chart_xml(title, group, (g.axes() if axes is None else axes) + after_axes, legend=legend)
    g.SLIDES.append((title, chart, None, None))


def line(sets, categories=QUARTERS, extras=None, smooth=True, tail=''):
    body = ''.join(end(g.series(i, v, categories, extra=extras[i] if extras else ''),
                       '<c:smooth val="%d"/>' % smooth) for i, v in enumerate(sets))
    return ('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' + body + tail +
            '<c:marker val="1"/>' + IDS + '</c:lineChart>')


def scatter(sets, extras=None, style='smoothMarker'):
    body = ''
    for i, (x, y) in enumerate(sets):
        item = g.series(i, y, None, scatter=True, extra=extras[i] if extras else '')
        item = item.replace(g.num_cache(range(1, len(y) + 1)), g.num_cache(x), 1)
        # Every series keeps its own X values in the worksheet, from column N on.
        item = item.replace('Sheet1!$A$2:$A$', 'Sheet1!$%s$2:$%s$' % (chr(ord('N') + i), chr(ord('N') + i)))
        body += end(item, '<c:smooth val="1"/>')
    return '<c:scatterChart><c:scatterStyle val="%s"/><c:varyColors val="0"/>%s%s</c:scatterChart>' % (style, body, IDS)


def bars(sets, categories=QUARTERS, direction='col', grouping='clustered', extra='', tail=''):
    body = ''.join(g.series(i, v, categories, extra=extra) for i, v in enumerate(sets))
    overlap = '' if grouping == 'clustered' else '<c:overlap val="100"/>'
    return ('<c:barChart><c:barDir val="%s"/><c:grouping val="%s"/><c:varyColors val="0"/>%s<c:gapWidth val="150"/>%s%s%s</c:barChart>'
            % (direction, grouping, body, overlap, tail, IDS))


def area(sets, categories=QUARTERS, extra='', tail=''):
    body = ''.join(g.series(i, v, categories, extra=extra) for i, v in enumerate(sets))
    return '<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>%s%s%s</c:areaChart>' % (body, tail, IDS)


LABELS = ('<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="1"/><c:showSerName val="0"/>'
          '<c:showPercent val="1"/><c:showBubbleSize val="0"/><c:showLeaderLines val="1"/></c:dLbls>')


def of_pie(kind, values, details='', labels=''):
    names = ["Slice %d" % (i + 1) for i in range(len(values))]
    return ('<c:ofPieChart><c:ofPieType val="%s"/><c:varyColors val="1"/>%s%s<c:serLines/></c:ofPieChart>'
            % (kind, g.series(0, values, names, extra=labels), details or '<c:gapWidth val="100"/><c:secondPieSize val="75"/>'))


def stock(sets, names, tail):
    hidden = paint(line=NO_FILL, width=19050) + NO_MARKER
    body = ''
    for i, values in enumerate(sets):
        body += end(g.series(i, values, QUARTERS, extra=hidden).replace('Series %d' % (i + 1), names[i]), '<c:smooth val="0"/>')
    return '<c:stockChart>' + body + tail + IDS + '</c:stockChart>'


SMOOTH_A, SMOOTH_B = [2, 9, 3, 8, 1, 6], [5, 5, 5, 1, 7, 7]
GAP = ('<c:gapWidth val="150"/>')
UP_DOWN = '<c:upDownBars>' + GAP + '<c:upBars/><c:downBars/></c:upDownBars>'
STYLED = ('<c:upDownBars><c:gapWidth val="50"/><c:upBars>' + paint(solid('4EA72E'), solid('196B24'), 19050) +
          '</c:upBars><c:downBars>' + paint(solid('E97132'), NO_FILL) + '</c:downBars></c:upDownBars>')
OPEN, HIGH, LOW, CLOSE = [20, 27, 24, 30, 33, 26], [30, 32, 31, 38, 36, 31], [16, 21, 19, 26, 22, 20], [27, 24, 29, 34, 25, 26]

add('Smoothed line with markers', line([SMOOTH_A, SMOOTH_B]))
add('Smoothed line without markers', line([SMOOTH_A], extras=[NO_MARKER]))
add('Smoothed line with two and three points', line([[2, 7, 3], [6, 4, 4]], categories=QUARTERS[:3]))
add('Smoothed scatter uneven spacing', scatter([([1, 1.5, 4, 4.5, 9], [2, 8, 3, 9, 4])]), g.axes(scatter=True))
add('Smoothed scatter turning back', scatter([([1, 5, 5, 1, 1], [1, 1, 5, 5, 2])], extras=[NO_MARKER]), g.axes(scatter=True))
add('Smoothed scatter two points', scatter([([1, 5], [1, 4]), ([1, 3, 5], [4, 1, 3])]), g.axes(scatter=True))

SLICES = [40, 25, 15, 8, 6, 4, 2]
add('Pie of pie', of_pie('pie', SLICES), '', legend=True)
add('Bar of pie', of_pie('bar', SLICES), '', legend=True)
COMBINED = '<c:dPt><c:idx val="7"/><c:bubble3D val="0"/>' + paint(solid('FFC000')) + '</c:dPt>'
add('Pie of pie last two', of_pie('pie', SLICES, '<c:gapWidth val="100"/><c:splitType val="pos"/><c:splitPos val="2"/><c:secondPieSize val="75"/>', labels=COMBINED), '')
add('Bar of pie by percentage', of_pie('bar', SLICES, '<c:gapWidth val="200"/><c:splitType val="percent"/><c:splitPos val="10"/><c:secondPieSize val="50"/>'), '')
add('Pie of pie by value', of_pie('pie', SLICES, '<c:gapWidth val="0"/><c:splitType val="val"/><c:splitPos val="16"/><c:secondPieSize val="120"/>'), '')
add('Bar of pie custom', of_pie('bar', SLICES, '<c:gapWidth val="100"/><c:splitType val="cust"/><c:custSplit><c:secondPiePt val="1"/><c:secondPiePt val="5"/></c:custSplit><c:secondPieSize val="75"/>'), '')
add('Pie of pie labels', of_pie('pie', SLICES, labels=LABELS), '')
add('Bar of pie labels', of_pie('bar', SLICES, labels=LABELS), '')

add('Stock open high low close', stock([OPEN, HIGH, LOW, CLOSE], ['Open', 'High', 'Low', 'Close'], '<c:hiLowLines/>' + UP_DOWN))
add('Stock styled up and down bars', stock([OPEN, HIGH, LOW, CLOSE], ['Open', 'High', 'Low', 'Close'], '<c:hiLowLines/>' + STYLED))
add('Line with up and down bars', line([OPEN, HIGH, CLOSE], smooth=False, tail=UP_DOWN))
add('Line with drop lines', line([SMOOTH_A, SMOOTH_B], smooth=False, tail='<c:dropLines/>'))
add('Area with drop lines', area([SMOOTH_A], tail='<c:dropLines/>'))
add('Column series lines', bars([SMOOTH_A, SMOOTH_B], grouping='stacked', tail='<c:serLines/>'))
add('Bar series lines', bars([SMOOTH_A, SMOOTH_B], direction='bar', grouping='percentStacked', tail='<c:serLines/>'), g.axes('l', 'b'))

add('Unfilled markers', line([SMOOTH_A, SMOOTH_B], smooth=False, extras=[
    marker('circle', 10, paint(NO_FILL, solid('E97132'), 19050)), marker('square', 10, paint(NO_FILL, solid('156082')))]), legend=True)
add('Markers without outlines', line([SMOOTH_A, SMOOTH_B], smooth=False, extras=[
    marker('circle', 10, paint(solid('E97132'), NO_FILL)), marker('x', 10, paint(NO_FILL, solid('156082'), 19050))]), legend=True)
GRADIENT = ('<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="156082"/></a:gs>'
            '<a:gs pos="100000"><a:srgbClr val="FFD966"/></a:gs></a:gsLst><a:lin ang="%d" scaled="%d"/></a:gradFill>')
add('Column gradient down', bars([SMOOTH_A], extra=paint(GRADIENT % (5400000, 0))), legend=True)
add('Column gradient diagonal', bars([SMOOTH_A], extra=paint(GRADIENT % (2700000, 1))), legend=True)
add('Area gradient', area([SMOOTH_A], extra=paint(GRADIENT % (5400000, 0))), legend=True)

NEGATIVE = [4, -3, 6, -5, 2, -1]
add('Invert if negative automatic', bars([NEGATIVE], extra='<c:invertIfNegative val="1"/>'))
INVERTED = ('<c:extLst><c:ext uri="{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart">'
            '<c14:invertSolidFillFmt><c14:spPr>' + solid('C00000') + '</c14:spPr></c14:invertSolidFillFmt></c:ext></c:extLst>')
add('Invert if negative stored fill', end(bars([NEGATIVE], extra=paint(solid('4EA72E')) + '<c:invertIfNegative val="1"/>'), INVERTED))
RADAR = ''.join(g.series(i, v, QUARTERS) for i, v in enumerate([SMOOTH_A, SMOOTH_B]))
add('Filled radar', '<c:radarChart><c:radarStyle val="filled"/><c:varyColors val="0"/>' + RADAR + IDS + '</c:radarChart>', legend=True)
add('Data table', bars([SMOOTH_A, SMOOTH_B]), after_axes='<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>')

g.build_presentation(HERE / 'plot-details.pptx')
g.build_document(HERE / 'plot-details.docx')
g.build_workbook(HERE / 'plot-details.xlsx')

g.SLIDES = []
for angle in (45, 30, 120):
    for scaled in (0, 1):
        fill = paint(GRADIENT % (angle * 60000, scaled))
        add('Col %d %d' % (angle, scaled), bars([SMOOTH_A], extra=fill))
        add('Bar %d %d' % (angle, scaled), bars([SMOOTH_A], direction='bar', extra=fill), g.axes('l', 'b'))
g.build_presentation(HERE / 'gradient-angles.pptx')
