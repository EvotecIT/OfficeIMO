"""Reproduce the data label cohort using the chart package writer of the AutomaticColors fixtures."""
import importlib.util
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
CHARTS = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE.parent
spec = importlib.util.spec_from_file_location('automatic_colors', CHARTS / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)

FOUR, MANY = [40, 30, 20, 10], [30, 22, 15, 10, 7, 5, 4, 3, 2, 2]
LONG = ['Northern region', 'Southern region with islands', 'East', 'Western region and the coast']
FORMAT = '<c:numFmt formatCode="General" sourceLinked="1"/>'
IDS = '<c:axId val="5001"/><c:axId val="5002"/>'
C15 = 'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"'
EXT = '<c:extLst><c:ext uri="{%s}" ' + C15 + '>%s</c:ext></c:extLst>'
LABEL_EXT, SERIES_EXT = 'CE6537A1-D6FC-4f65-9D91-7224C49458BB', '02D57815-91ED-43cb-92C2-25804820EDAC'


def flags(**shown):
    names = (('showLegendKey', 'key'), ('showVal', 'val'), ('showCatName', 'cat'), ('showSerName', 'ser'), ('showPercent', 'pct'), ('showBubbleSize', 'size'))
    return ''.join('<c:%s val="%d"/>' % (name, shown.get(short, 0)) for name, short in names)


def labels(position='', points='', text='', shape='', separator='', leaders=1, leader_style='', extension='', number_format='', **shown):
    return '<c:dLbls>%s%s%s%s%s%s%s<c:showLeaderLines val="%d"/>%s%s</c:dLbls>' % (
        points, number_format, shape, text, '<c:dLblPos val="%s"/>' % position if position else '', flags(**shown),
        '<c:separator>%s</c:separator>' % separator if separator else '', leaders, leader_style, extension)


def point(index, inside='', position='', extension='', **shown):
    return '<c:dLbl><c:idx val="%d"/>%s%s%s%s</c:dLbl>' % (index, inside, '<c:dLblPos val="%s"/>' % position if position else '', flags(**shown), extension)


def moved(x, y):
    return '<c:layout><c:manualLayout><c:x val="%s"/><c:y val="%s"/></c:manualLayout></c:layout>' % (x, y)


def size(width, height):
    return EXT % (LABEL_EXT, '<c15:layout><c:manualLayout><c:w val="%s"/><c:h val="%s"/></c:manualLayout></c15:layout>' % (width, height))


def run(points):
    return '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="%d"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>' % (points * 100)


BOX = '<c:spPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr>'


def names(count):
    return ['Slice %d' % (i + 1) for i in range(count)]


def end(series, tail):
    return series.replace('</c:ser>', tail + '</c:ser>')


def pie(values, extra='', categories=None, angle=0):
    return '<c:pieChart><c:varyColors val="1"/>%s<c:firstSliceAng val="%d"/></c:pieChart>' % (g.series(0, values, categories or names(len(values)), extra=extra), angle)


def rings(sets, extras, categories=None, hole=50):
    body = ''.join(g.series(i, v, categories or names(len(v)), extra=extras[i]) for i, v in enumerate(sets))
    return '<c:doughnutChart><c:varyColors val="1"/>%s<c:firstSliceAng val="0"/><c:holeSize val="%d"/></c:doughnutChart>' % (body, hole)


def of_pie(kind, values, extra='', categories=None, size=75, gap=100):
    return ('<c:ofPieChart><c:ofPieType val="%s"/><c:varyColors val="1"/>%s<c:gapWidth val="%d"/><c:secondPieSize val="%d"/><c:serLines/></c:ofPieChart>'
            % (kind, g.series(0, values, categories or names(len(values)), extra=extra), gap, size))


def bars(extra='', direction='col', grouping='clustered', sets=((4, 7, 3, 6),), categories=None, tail=''):
    body = ''.join(end(g.series(i, v, categories or names(len(v)), extra='<c:invertIfNegative val="0"/>' + (extra if i == 0 else '')), tail if i == 0 else '')
                   for i, v in enumerate(sets))
    return ('<c:barChart><c:barDir val="%s"/><c:grouping val="%s"/><c:varyColors val="0"/>%s<c:gapWidth val="100"/>%s%s</c:barChart>'
            % (direction, grouping, body, '' if grouping == 'clustered' else '<c:overlap val="100"/>', IDS))


def lines(extra='', tail=''):
    return ('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>%s<c:marker val="1"/>%s</c:lineChart>'
            % (end(g.series(0, [4, 7, 3, 6], names(4), extra=extra), '<c:smooth val="0"/>' + tail), IDS))


def scatter(extra='', tail=''):
    return ('<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>%s%s</c:scatterChart>'
            % (end(g.series(0, [4, 7, 3, 6], names(4), scatter=True, extra=extra), '<c:smooth val="0"/>' + tail), IDS))


def area(extra='', tail=''):
    return ('<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>%s%s</c:areaChart>'
            % (end(g.series(0, [4, 7, 3, 6], names(4), extra=extra), tail), IDS))


def add(title, group, axes='', legend=None):
    xml = g.chart_xml(title, group, axes, legend=bool(legend))
    g.SLIDES.append((title, xml.replace('<c:legendPos val="b"/>', '<c:legendPos val="%s"/>' % legend), None, None))


PLACES = (('bestFit', 'best fit'), ('outEnd', 'outside end'), ('inEnd', 'inside end'), ('ctr', 'center'))

# --- radial-labels.pptx ---------------------------------------------------------------------------------------------
g.SLIDES = []
add('Pie without labels', pie(FOUR))
for place, name in PLACES + (('', 'no position'),):
    add('Pie values, ' + name, pie(FOUR, labels(place, val=1)))
    add('Pie long names and shares, ' + name, pie(FOUR, labels(place, cat=1, pct=1), LONG))
    add('Pie of many slices, ' + name, pie(MANY, labels(place, cat=1, pct=1)))
add('Pie of many slices, best fit without leader lines', pie(MANY, labels('bestFit', leaders=0, cat=1, pct=1)))
add('Pie of many slices, outside end, 14 points', pie(MANY, labels('outEnd', text=run(14), cat=1, pct=1)))
add('Pie of many slices, best fit, 14 points', pie(MANY, labels('bestFit', text=run(14), cat=1, pct=1)))
add('Pie of many slices, best fit, turned', pie(MANY, labels('bestFit', cat=1, pct=1), angle=120))
add('Pie values, best fit, 20 points', pie(FOUR, labels('bestFit', text=run(20), val=1)))
add('Pie values, outside end, 20 points', pie(FOUR, labels('outEnd', text=run(20), val=1)))
add('Pie values, inside end, 20 points', pie(FOUR, labels('inEnd', text=run(20), val=1)))
add('Pie outside end with boxes', pie(FOUR, labels('outEnd', shape=BOX, cat=1, pct=1)))
add('Pie inside end with boxes', pie(FOUR, labels('inEnd', shape=BOX, val=1)))
add('Pie best fit with a line break', pie(FOUR, labels('bestFit', separator='\n', cat=1, pct=1)))
add('Pie outside end with a line break', pie(FOUR, labels('outEnd', separator='\n', cat=1, pct=1)))
for side in 'rb':
    add('Pie outside end with legend ' + side, pie(FOUR, labels('outEnd', cat=1, pct=1)), legend=side)
add('Pie outside end with legend keys', pie(FOUR, labels('outEnd', key=1, val=1)))
add('Pie pulled apart, outside end', pie(FOUR, '<c:explosion val="25"/>' + labels('outEnd', val=1)))
add('Pie pulled apart, best fit', pie(FOUR, '<c:explosion val="25"/>' + labels('bestFit', cat=1, pct=1)))
add('Pie with zero values, best fit', pie([40, 0, 20, 0], labels('bestFit', cat=1, val=1)))
add('Pie with zero values, outside end', pie([40, 0, 20, 0], labels('outEnd', cat=1, val=1)))
add('Pie with zero values, inside end', pie([40, 0, 20, 0], labels('inEnd', cat=1, val=1)))
add('Pie with one slice, best fit', pie([40], labels('bestFit', cat=1, val=1)))
add('Pie with one slice, outside end', pie([40], labels('outEnd', cat=1, val=1)))
STEPS = ((0.05, 0), (0.1, 0.1), (-0.15, 0.05), (-0.2, -0.2))
for place, name in PLACES:
    add('Pie labels moved from ' + name, pie(FOUR, labels(place, ''.join(point(i, moved(*STEPS[i]), place, val=1) for i in range(4)), val=1)))
add('Pie labels moved without leader lines', pie(FOUR, labels('outEnd', ''.join(point(i, moved(*STEPS[i]), 'outEnd', val=1) for i in range(4)), leaders=0, val=1)))
for distance in (0.01, 0.02, 0.03, 0.04):
    add('Pie labels moved by %s' % distance, pie([25] * 4, labels('outEnd', ''.join(point(i, moved(x * distance, y * distance), 'outEnd', val=1)
        for i, (x, y) in enumerate(((1, -1), (1, 1), (-1, 1), (-1, -1)))), val=1), angle=0))
add('Pie labels moved into the pie', pie(FOUR, labels('outEnd', ''.join(point(i, moved(x, y), 'outEnd', val=1) for i, (x, y) in enumerate(((-0.12, 0), (0, -0.2), (0.12, -0.1), (0.05, 0.2)))), val=1)))
add('Pie labels moved, long names', pie(FOUR, labels('outEnd', ''.join(point(i, moved(*STEPS[i]), 'outEnd', cat=1, pct=1) for i in range(4)), cat=1, pct=1), LONG))
add('Pie labels moved, red dashed leader lines', pie(FOUR, labels('outEnd', ''.join(point(i, moved(*STEPS[i]), 'outEnd', val=1) for i in range(4)), val=1,
    leader_style='<c:leaderLines><c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr></c:leaderLines>')))
add('Pie labels moved, boxes', pie(FOUR, labels('outEnd', ''.join(point(i, moved(*STEPS[i]) + BOX, 'outEnd', val=1) for i in range(4)), shape=BOX, val=1)))
add('Pie label sizes', pie(FOUR, labels('outEnd', ''.join(point(i, moved(*STEPS[i]) + BOX, 'outEnd', size(w, h), cat=1, pct=1) for i, (w, h) in enumerate(((0.1, 0.2), (0.3, 0.1), (0.2, 0.2), (0.15, 0.1)))), cat=1, pct=1), LONG))
add('Pie label sizes without a move', pie(FOUR, labels('outEnd', ''.join(point(i, BOX, 'outEnd', size(w, h), cat=1, pct=1) for i, (w, h) in enumerate(((0.1, 0.2), (0.3, 0.1), (0.2, 0.2), (0.15, 0.1)))), cat=1, pct=1), LONG))
add('Pie points with own positions', pie(FOUR, labels('outEnd', point(0, position='inEnd', val=1) + point(1, position='ctr', cat=1) + point(2, run(18), 'outEnd', val=1), val=1)))
add('Doughnut values', rings([FOUR], [labels(val=1)]))
add('Doughnut long names and shares', rings([FOUR], [labels(cat=1, pct=1)], LONG))
add('Doughnut of many slices', rings([MANY], [labels(cat=1, pct=1)]))
add('Doughnut with a large hole', rings([FOUR], [labels(cat=1, pct=1)], hole=75))
add('Doughnut with two rings', rings([FOUR, [10, 20, 30, 40]], [labels(val=1), labels(val=1)]))
add('Doughnut with two rings, names', rings([FOUR, [10, 20, 30, 40]], [labels(cat=1, pct=1), labels(cat=1, pct=1)]))
add('Doughnut labels moved', rings([FOUR], [labels('', ''.join(point(i, moved(*STEPS[i]), val=1) for i in range(4)), val=1)]))
add('Doughnut with zero values', rings([[40, 0, 20, 0]], [labels(cat=1, val=1)]))
SEVEN = [30, 22, 15, 10, 9, 8, 6]
for kind in ('pie', 'bar'):
    add('%s-of-pie without labels' % kind, of_pie(kind, SEVEN))
    for place, name in PLACES + (('', 'no position'),):
        add('%s-of-pie values, %s' % (kind, name), of_pie(kind, SEVEN, labels(place, val=1)))
        add('%s-of-pie names and shares, %s' % (kind, name), of_pie(kind, SEVEN, labels(place, cat=1, pct=1)))
    add('%s-of-pie labels moved' % kind, of_pie(kind, SEVEN, labels('outEnd', ''.join(point(i, moved(x, y), 'outEnd', val=1) for i, (x, y) in ((0, (-0.1, 0.1)), (4, (0.1, -0.05)), (5, (-0.1, 0.1)))), val=1)))
    add('%s-of-pie with legend' % kind, of_pie(kind, SEVEN, labels('outEnd', cat=1, pct=1)), legend='r')
add('bar-of-pie long names', of_pie('bar', [40, 30, 12, 10, 8], labels('outEnd', cat=1, pct=1), LONG + ['Another long name']))
for percent, gap in ((50, 100), (100, 50), (75, 50), (75, 200)):
    add('Pie of pie with size %d and gap %d' % (percent, gap), of_pie('pie', SEVEN, size=percent, gap=gap))
g.build_presentation(HERE / 'radial-labels.pptx')
print(len(g.SLIDES))

# --- label-fields.pptx ----------------------------------------------------------------------------------------------
g.SLIDES = []
FIELD = '<a:fld id="{%08X-B4A5-4697-8899-AABBCCDDEEFF}" type="%s"><a:rPr lang="en-US"%s/><a:pPr/><a:t>[%s]</a:t></a:fld>'
AXES, XY = g.axes(), g.axes(scatter=True)


def text(value, properties=''):
    return '<a:r><a:rPr lang="en-US"%s/><a:t>%s</a:t></a:r>' % (properties, value)


def field(kind, properties=''):
    return FIELD % (0x10000000 + abs(sum(map(ord, kind))), kind, properties, kind)


def rich(*parts):
    """Each part is a paragraph."""
    return '<c:tx><c:rich><a:bodyPr/><a:lstStyle/>%s</c:rich></c:tx>' % ''.join('<a:p>%s</a:p>' % part for part in parts)


def own(index, content, position='', table=True, before='', after='', **shown):
    return point(index, before + content + after, position, EXT % (LABEL_EXT, '<c15:dlblFieldTable/><c15:showDataLabelsRange val="%d"/>' % shown.pop('range', 0)) if table else '', **shown)


CELLS = ['Best', 'Second &amp; good', '', 'Last of all']


def cells(values=CELLS):
    points = ''.join('<c:pt idx="%d"><c:v>%s</c:v></c:pt>' % (i, v) for i, v in enumerate(values) if v)
    return EXT % (SERIES_EXT, '<c15:datalabelsRange><c15:f>Sheet1!$E$2:$E$%d</c15:f><c15:dlblRangeCache><c:ptCount val="%d"/>%s</c15:dlblRangeCache></c15:datalabelsRange>' % (len(values) + 1, len(values), points))


RANGE = EXT % (LABEL_EXT, '<c15:showDataLabelsRange val="1"/>')
KINDS = ('VALUE', 'CATEGORYNAME', 'SERIESNAME', 'CELLRANGE')
FIELDS = ''.join(own(i, rich(field(kind)), 'outEnd', val=1, range=int(kind == 'CELLRANGE')) for i, kind in enumerate(KINDS))
add('Column fields', bars(labels('outEnd', FIELDS, val=1), tail=cells(['a', 'b', 'c', 'From cell'])), AXES)
add('Column fields and typed text', bars(labels('outEnd', own(0, rich(text('Sum ') + field('VALUE') + text(' pcs')), 'outEnd', val=1) + own(1, rich(field('CATEGORYNAME'), field('VALUE')), 'outEnd', val=1, cat=1)
    + own(2, rich(field('SERIESNAME', ' b="1"') + text(': ') + field('VALUE', ' i="1"')), 'outEnd', val=1, ser=1), val=1)), AXES)
add('Column fields without shown parts', bars(labels('outEnd', ''.join(own(i, rich(field(kind)), 'outEnd') for i, kind in enumerate(KINDS)), val=1), tail=cells(['a', 'b', 'c', 'From cell'])), AXES)
add('Column fields without a field table', bars(labels('outEnd', ''.join(own(i, rich(field(kind)), 'outEnd', table=False, val=1) for i, kind in enumerate(KINDS)), val=1), tail=cells(['a', 'b', 'c', 'From cell'])), AXES)
add('Column fields with a number format', bars(labels('outEnd', own(0, rich(field('VALUE')), 'outEnd', after='<c:numFmt formatCode="0.00" sourceLinked="0"/>', val=1), number_format='<c:numFmt formatCode="0.0" sourceLinked="0"/>', val=1)), AXES)
add('Column field for another cell', bars(labels('outEnd', point(0, rich('<a:fld id="{12345678-B4A5-4697-8899-AABBCCDDEEFF}" type="CELLREF"><a:rPr lang="en-US"/><a:pPr/><a:t>[CELLREF]</a:t></a:fld>'), 'outEnd',
    EXT % (LABEL_EXT, '<c15:dlblFieldTable><c15:dlblFTEntry><c15:txfldGUID>{12345678-B4A5-4697-8899-AABBCCDDEEFF}</c15:txfldGUID><c15:f>Sheet1!$G$1</c15:f><c15:dlblFieldTableCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Cached cell</c:v></c:pt></c15:dlblFieldTableCache></c15:dlblFTEntry></c15:dlblFieldTable>'), val=1), val=1)), AXES)
add('Column text from cells', bars(labels('outEnd', extension=RANGE), tail=cells()), AXES)
add('Column text from cells and values', bars(labels('outEnd', extension=RANGE, val=1), tail=cells()), AXES)
add('Column text from cells and everything', bars(labels('outEnd', extension=RANGE, val=1, cat=1, ser=1), tail=cells()), AXES)
add('Column text from cells with a separator', bars(labels('outEnd', extension=RANGE, separator=' | ', val=1), tail=cells()), AXES)
add('Column text from cells without a range', bars(labels('outEnd', extension=RANGE, val=1)), AXES)
add('Column text from cells of one point', bars(labels('outEnd', point(1, '', 'outEnd', RANGE, val=1), val=1), tail=cells()), AXES)
add('Bar text from cells', bars(labels('inEnd', extension=RANGE), 'bar', tail=cells()), g.axes('l', 'b'))
add('Line text from cells', lines(labels('t', extension=RANGE), cells()), AXES)
add('Line text from cells to the right', lines(labels('r', extension=RANGE, val=1), cells()), AXES)
add('Area text from cells', area(labels(extension=RANGE), cells()), AXES)
add('Scatter fields', scatter(labels('r', own(0, rich(field('XVALUE')), 'r', val=1) + own(1, rich(field('YVALUE')), 'r', val=1) + own(2, rich(field('CELLRANGE')), 'r', range=1), val=1), cells(['a', 'b', 'From cell', 'd'])), XY)
add('Scatter text from cells', scatter(labels('t', extension=RANGE), cells()), XY)
add('Pie fields', pie(FOUR, labels('outEnd', own(0, rich(field('CATEGORYNAME') + text(': ') + field('PERCENTAGE')), 'outEnd', cat=1, pct=1) + own(1, rich(field('VALUE')), 'outEnd', val=1), val=1)))
add('Pie text from cells', end(pie(FOUR, labels('bestFit', extension=RANGE, pct=1)), '').replace('</c:ser>', cells() + '</c:ser>'))
add('Column typed text', bars(labels('outEnd', own(0, rich(text('Typed')), 'outEnd') + own(1, rich(text('Two'), text('lines')), 'outEnd', val=1) + own(2, rich(text('A longer text that needs several lines to be shown')), 'outEnd', val=1), val=1)), AXES)
add('Column typed text in colours', bars(labels('outEnd', own(0, rich(text('Red ', ' sz="1400" b="1"').replace('/><a:t>', '><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>') + text('plain')), 'outEnd', val=1), val=1)), AXES)
for place in ('ctr', 'inEnd', 'inBase'):
    add('Column typed text at ' + place, bars(labels(place, own(1, rich(text('Typed'), text('two')), place, val=1), val=1)), AXES)
add('Bar typed text', bars(labels('outEnd', own(1, rich(text('Typed text'), text('two')), 'outEnd', val=1), val=1), 'bar'), g.axes('l', 'b'))
add('Stacked columns typed text', bars(labels('ctr', own(1, rich(text('Typed')), 'ctr', val=1), val=1), grouping='stacked', sets=((4, 7, 3, 6), (2, 3, 4, 5))), AXES)
for name, chart, axes, place in (('Column', bars, AXES, 'outEnd'), ('Line', lines, AXES, 'r'), ('Area', area, AXES, ''), ('Scatter', scatter, XY, 'r')):
    add(name + ' labels moved', chart(labels(place, ''.join(point(i, moved(x, y), place, val=1) for i, (x, y) in enumerate(((0.05, 0.1), (-0.1, 0.1), (0, -0.2)))), val=1)), axes)
add('Bar labels moved', bars(labels('outEnd', ''.join(point(i, moved(x, y), 'outEnd', val=1) for i, (x, y) in enumerate(((0.05, 0.1), (-0.1, 0.1), (0, -0.2)))), val=1), 'bar'), g.axes('l', 'b'))
add('Column labels moved, leader lines', bars(labels('outEnd', ''.join(point(i, moved(x, y), 'outEnd', val=1) for i, (x, y) in enumerate(((0.05, 0.1), (-0.1, 0.1), (0, -0.2)))), val=1).replace('<c:showLeaderLines val="1"/>', '')
    .replace('</c:dLbls>', EXT % (LABEL_EXT, '<c15:showLeaderLines val="1"/><c15:leaderLines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr></c15:leaderLines>') + '</c:dLbls>')), AXES)
add('Column points with own positions', bars(labels('outEnd', point(0, position='inEnd', val=1) + point(1, position='ctr', cat=1) + point(2, run(18), 'outEnd', val=1) + point(3, BOX, 'inBase', val=1), val=1)), AXES)
add('Line points with own positions', lines(labels('t', point(0, position='b', val=1) + point(1, position='r', cat=1) + point(2, run(18), 't', val=1) + point(3, BOX, 'l', val=1), val=1)), AXES)
add('Column series with own labels', bars(labels('outEnd', val=1), sets=((4, 7, 3, 6), (2, 3, 4, 5))).replace('<c:cat>', labels('ctr', text=run(14), val=1, ser=1) + '<c:cat>', 2).replace('</c:dLbls>' + labels('ctr', text=run(14), val=1, ser=1), '</c:dLbls>'), AXES)
add('Column labels with boxes', bars(labels('outEnd', shape=BOX, val=1)), AXES)
add('Column labels with legend keys', bars(labels('outEnd', key=1, val=1)), AXES)
add('Column label sizes', bars(labels('outEnd', ''.join(point(i, moved(0, -0.05) + BOX, 'outEnd', size(w, h), cat=1, val=1) for i, (w, h) in enumerate(((0.05, 0.2), (0.3, 0.1)))), cat=1, val=1)), AXES)
add('Stacked columns without a position', bars(labels(val=1), grouping='stacked', sets=((4, 7, 3, 6),)), AXES)
add('Negative columns', bars(labels('outEnd', val=1), sets=((4, -7, 3, -6),)), AXES)
add('Negative columns without a position', bars(labels(val=1), sets=((4, -7, 3, -6),)), AXES)
add('Negative columns, inside end', bars(labels('inEnd', val=1), sets=((4, -7, 3, -6),)), AXES)
add('Line without a position', lines(labels(val=1)), AXES)
add('Line below, with legend keys', lines(labels('b', key=1, val=1)), AXES)
add('Line without markers', lines('<c:marker><c:symbol val="none"/></c:marker>' + labels('t', val=1)), AXES)
add('Line with large markers', lines('<c:marker><c:symbol val="square"/><c:size val="20"/></c:marker>' + labels('r', val=1)), AXES)
add('Area with legend keys', area(labels(key=1, val=1)), AXES)
RADAR = '<c:radarChart><c:radarStyle val="%s"/><c:varyColors val="0"/>%s' + IDS + '</c:radarChart>'
for shape in ('marker', 'filled'):
    add('Radar labels, ' + shape, RADAR % (shape, g.series(0, [4, 7, 3, 6], names(4), extra=labels(val=1))), AXES)
add('Pie text from cells and names', pie(FOUR, labels('outEnd', extension=RANGE, cat=1, pct=1)).replace('</c:ser>', cells() + '</c:ser>'))
add('Pie names, values and shares', pie(FOUR, labels('outEnd', cat=1, val=1, pct=1)))
add('Pie values and shares', pie(FOUR, labels('outEnd', val=1, pct=1)))
add('Pie series names and shares', pie(FOUR, labels('outEnd', ser=1, pct=1)))
add('Pie names and shares with a semicolon', pie(FOUR, labels('outEnd', separator='; ', cat=1, pct=1)))
add('Pie label sizes and legend keys in boxes', pie(FOUR, labels('bestFit', shape=BOX, key=1, cat=1, val=1)))
g.build_presentation(HERE / 'label-fields.pptx')
print(len(g.SLIDES))
