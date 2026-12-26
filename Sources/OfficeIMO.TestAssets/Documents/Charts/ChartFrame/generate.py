"""Reproduce the automatic titles, lines, legend orders and logarithmic scales cohort using the existing chart package writer."""
import importlib.util
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('automatic_colors', HERE.parent / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)
g.SLIDES = []


def text(size=None, more='', inner=''):
    """The text properties of a chart."""
    return ('<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr%s%s>%s</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>'
            % ('' if size is None else ' sz="%d"' % size, more, inner))


def axis_titles(axes):
    title = '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>%s</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
    first, second = axes.split('<c:majorGridlines/>')
    marker = '<c:numFmt formatCode="General" sourceLinked="1"/>'
    return first.replace(marker, title % 'Region' + marker) + '<c:majorGridlines/>' + second.replace(marker, title % 'Amount' + marker)


def add(title, group, axes=None, legend=None, style=2, chart_text='', change=lambda xml: xml):
    xml = g.chart_xml(title, group, g.axes() if axes is None else axes, style=style, legend=legend is not None)
    if legend is not None:
        xml = xml.replace('<c:legendPos val="b"/>', '<c:legendPos val="%s"/>' % legend)
    g.SLIDES.append((title, change(xml.replace('</c:chartSpace>', chart_text + '</c:chartSpace>')), None, None))


# Titles
add('Automatic title', g.bar_group('col', 3), legend='r')
add('Chart text of 8 points', g.bar_group('col', 3), axis_titles(g.axes()), 'r', chart_text=text(800))
add('Chart text of 14 points', g.bar_group('col', 3), axis_titles(g.axes()), 'r', chart_text=text(1400))
add('Bold chart text', g.bar_group('col', 3), axis_titles(g.axes()), 'r', chart_text=text(None, ' b="1"'))
add('Regular chart text', g.bar_group('col', 3), axis_titles(g.axes()), 'r', chart_text=text(1000, ' b="0"'))
add('Coloured chart text', g.bar_group('col', 3), axis_titles(g.axes()), 'r',
    chart_text=text(1200, ' i="1"', '<a:solidFill><a:schemeClr val="accent2"/></a:solidFill><a:latin typeface="Courier New"/>'))
add('Axis titles', g.bar_group('col', 3), axis_titles(g.axes()), 'r')
add('Axis titles beside bars', g.bar_group('bar', 3), axis_titles(g.axes('l', 'b')), 'r')
add('Title run of 12 points', g.bar_group('col', 3), change=lambda xml: xml.replace('<a:rPr lang="en-US"/>', '<a:rPr lang="en-US" sz="1200"/>', 1))
add('Title with paragraph defaults only', g.bar_group('col', 3), change=lambda xml: xml.replace('<a:p><a:r>', '<a:p><a:pPr><a:defRPr/></a:pPr><a:r>', 1))
add('A title that is much longer than the chart is wide and therefore continues on a second line of its own', g.bar_group('col', 3), legend='b')


def untitled(xml):
    start, end = xml.index('<c:title>'), xml.index('</c:title>') + len('</c:title>')
    return xml[:start] + xml[end:]


add('Title from the only series', g.bar_group('col', 1), change=untitled)
add('Pie with an automatic title', g.pie_group(4), '', 'r')

# Lines, gridlines and surfaces of the classic styles
GRIDS = g.axes().replace('<c:majorGridlines/>', '<c:majorGridlines/><c:minorGridlines/>').replace(
    '<c:majorTickMark val="none"/>', '<c:majorTickMark val="out"/>')
for number in (1, 2, 3, 8, 10, 17, 18, 26, 32, 33, 34, 35, 40, 41, 42, 48):
    add('Lines of style %d' % number, g.bar_group('col', 2), GRIDS, 'r', style=number)
add('Category gridlines', g.line_group(2), g.axes().replace('<c:axPos val="b"/>', '<c:axPos val="b"/><c:majorGridlines/><c:minorGridlines/>'), 'r')
add('Radar lines', '<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>%s<c:axId val="5001"/><c:axId val="5002"/></c:radarChart>'
    % ''.join(g.series(i, g.VALUES[i], g.CATEGORIES) for i in range(2)),
    g.axes().replace('<c:axPos val="b"/>', '<c:axPos val="b"/><c:majorGridlines/>'), 'r')

# Legend order
for position in 'rlbt':
    add('Clustered bars, legend %s' % position, g.bar_group('bar', 3), g.axes('l', 'b'), position)
add('Clustered bars, reversed categories', g.bar_group('bar', 3), g.axes('l', 'b').replace('minMax', 'maxMin', 1), 'r')
add('Clustered bars, reversed values', g.bar_group('bar', 3), 'maxMin'.join(g.axes('l', 'b').rsplit('minMax', 1)), 'r')
for grouping in ('stacked', 'percentStacked'):
    add('Bars %s' % grouping, g.bar_group('bar', 3, grouping), g.axes('l', 'b'), 'r')
    add('Columns %s' % grouping, g.bar_group('col', 3, grouping), None, 'r')
add('Columns stacked, legend b', g.bar_group('col', 3, 'stacked'), None, 'b')
add('Columns stacked, legend l', g.bar_group('col', 3, 'stacked'), None, 'l')
add('Columns stacked, reversed values', g.bar_group('col', 3, 'stacked'), 'maxMin'.join(g.axes().rsplit('minMax', 1)), 'r')
add('Clustered columns, reversed values', g.bar_group('col', 3), 'maxMin'.join(g.axes().rsplit('minMax', 1)), 'r')
add('Lines', g.line_group(3), None, 'r')
add('Lines stacked', g.line_group(3).replace('<c:grouping val="standard"/>', '<c:grouping val="stacked"/>'), None, 'r')
add('Areas', g.area_group(3), None, 'r')
add('Areas stacked', g.area_group(3).replace('<c:grouping val="standard"/>', '<c:grouping val="stacked"/>'), None, 'r')
add('Scatter', g.scatter_group(3), g.axes(scatter=True), 'r')


def later(group, first):
    """The series of a second group count on from those of the first."""
    for index in reversed(range(4)):
        group = group.replace('<c:idx val="%d"/><c:order val="%d"/>' % (index, index), '<c:idx val="%d"/><c:order val="%d"/>' % (index + first, index + first))
        group = group.replace('<c:v>Series %d</c:v>' % (index + 1), '<c:v>Series %d</c:v>' % (index + first + 1))
    return group


add('Stacked columns and lines', g.bar_group('col', 3, 'stacked') + later(g.line_group(2), 3), None, 'r')
add('Clustered columns and lines', g.bar_group('col', 3) + later(g.line_group(2), 3), None, 'r')
add('Stacked areas and stacked columns', g.area_group(2).replace('"standard"', '"stacked"') + later(g.bar_group('col', 2, 'stacked'), 2), None, 'r')
TREND = '<c:trendline><c:trendlineType val="linear"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline><c:cat>'
add('Clustered bars with trendlines', g.bar_group('bar', 2).replace('<c:cat>', TREND), g.axes('l', 'b'), 'r')
add('Clustered columns with trendlines', g.bar_group('col', 2).replace('<c:cat>', TREND), None, 'r')

# Logarithmic scales
LOG_BASE = '<c:scaling><c:logBase val="%s"/><c:orientation val="minMax"/>%s</c:scaling>'


def logarithmic(axes, base='10', limits='', axis=2):
    parts = axes.split('<c:scaling><c:orientation val="minMax"/></c:scaling>')
    scales = [LOG_BASE % (base, limits) if axis & (1 << i) else '<c:scaling><c:orientation val="minMax"/></c:scaling>' for i in (0, 1)]
    return parts[0] + scales[0] + parts[1] + scales[1] + parts[2]


def numbers(kind, values):
    ser = g.series(0, values, ['A', 'B', 'C', 'D'][:len(values)])
    ids = '<c:axId val="5001"/><c:axId val="5002"/>'
    if kind == 'line':
        return '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>%s<c:marker val="1"/>%s</c:lineChart>' % (ser, ids)
    return '<c:barChart><c:barDir val="%s"/><c:grouping val="clustered"/><c:varyColors val="0"/>%s<c:gapWidth val="150"/>%s</c:barChart>' % (kind, ser, ids)


for values in ([2, 9, 3], [20, 900, 50], [150, 900, 400], [1200, 5000, 3000], [10, 100, 1000], [0.2, 50, 3], [0.02, 0.5, 0.1], [0.3, 0.7, 0.5],
               [0.0025, 0.0075, 0.005], [250000, 900000, 400000]):
    add('Logarithmic ' + ', '.join('%g' % v for v in values), numbers('col', values), logarithmic(g.axes()))
add('Logarithmic line', numbers('line', [150, 900, 400]), logarithmic(g.axes()))
add('Logarithmic bars', numbers('bar', [150, 900, 400]), logarithmic(g.axes('l', 'b')))
add('Logarithmic base 2', numbers('col', [20, 900, 50]), logarithmic(g.axes(), '2'))
add('Logarithmic base 5 below 1', numbers('col', [0.03, 0.6, 0.2]), logarithmic(g.axes(), '5'))
add('Logarithmic from 10', numbers('col', [150, 900, 400]), logarithmic(g.axes(), limits='<c:min val="10"/>'))
add('Logarithmic to 5000', numbers('col', [150, 900, 400]), logarithmic(g.axes(), limits='<c:max val="5000"/>'))
add('Logarithmic to 0.5', numbers('col', [0.02, 0.4, 0.1]), logarithmic(g.axes(), limits='<c:max val="0.5"/>'))
SCATTER = g.scatter_group(1).replace(g.num_cache(range(1, 5)), g.num_cache([20, 90, 400, 700])).replace(g.num_cache(g.VALUES[0]), g.num_cache([1500, 3000, 200, 9000]))
add('Logarithmic scatter', SCATTER, logarithmic(g.axes(scatter=True), axis=3))
SMALL = SCATTER.replace(g.num_cache([20, 90, 400, 700]), g.num_cache([0.02, 0.09, 0.4, 0.7])).replace(g.num_cache([1500, 3000, 200, 9000]), g.num_cache([0.15, 0.3, 0.02, 0.9]))
add('Logarithmic scatter below 1', SMALL, logarithmic(g.axes(scatter=True), axis=3))

# Titles whose paragraph has defaults, which then follow the text of the chart
def paragraph_defaults(xml, properties=''):
    return xml.replace('<a:p><a:r>', '<a:p><a:pPr><a:defRPr%s/></a:pPr><a:r>' % properties)


for size, more in ((800, ''), (1400, ''), (None, ' b="0"'), (1400, ' b="0"'), (None, ' i="1"')):
    add('Titles with defaults, chart text %s%s' % (size, more.replace('"', '')), g.bar_group('col', 2), axis_titles(g.axes()), 'r', chart_text=text(size, more),
        change=paragraph_defaults)
add('Titles with bold defaults of 16 points', g.bar_group('col', 2), axis_titles(g.axes()), 'r', change=lambda xml: paragraph_defaults(xml, ' sz="1600" b="1"'))
add('Series title, chart text 14', g.bar_group('col', 1), chart_text=text(1400), change=untitled)
add('Titles with defaults in style 42', g.bar_group('col', 2), axis_titles(GRIDS), 'r', style=42, change=paragraph_defaults)

# Values below the axis, with and without a stored choice for negative ones
BELOW = [-4, -2, -3]
add('Negative columns', numbers('col', BELOW))
add('Negative columns that are not inverted', numbers('col', BELOW).replace('<c:cat>', '<c:invertIfNegative val="0"/><c:cat>'))
add('Mixed columns', numbers('col', [-4, 5, 3]))
add('Negative bars', numbers('bar', BELOW), g.axes('l', 'b'))
add('Categories crossing at the maximum', numbers('col', [4, 2, 3]), g.axes().replace('<c:crosses val="autoZero"/>', '<c:crosses val="max"/>', 1))
add('Line without a smooth element', numbers('line', [4, 9, 2, 6]))
add('Scatter without a smooth element', g.scatter_group(1).replace('<c:smooth val="0"/>', ''), g.axes(scatter=True))
add('Columns stacked, legend t', g.bar_group('col', 3, 'stacked'), None, 't')
add('Logarithmic from 20', numbers('col', [150, 900, 400]), logarithmic(g.axes(), limits='<c:min val="20"/>'))
add('Logarithmic from 20 to 5000', numbers('col', [150, 900, 400]), logarithmic(g.axes(), limits='<c:max val="5000"/><c:min val="20"/>'))
add('Logarithmic crossing at the maximum', numbers('col', [150, 900, 400]), logarithmic(g.axes()).replace('<c:crosses val="autoZero"/>', '<c:crosses val="max"/>', 1))
add('Logarithmic reversed', numbers('col', [150, 900, 400]), logarithmic(g.axes()).replace('<c:logBase val="10"/><c:orientation val="minMax"/>', '<c:logBase val="10"/><c:orientation val="maxMin"/>'))
for xs in ([0.02, 0.09, 0.4, 0.3], [0.002, 0.009, 0.04, 0.07], [0.2, 5, 40, 70]):
    add('Logarithmic scatter from %g' % xs[0], SMALL.replace(g.num_cache([0.02, 0.09, 0.4, 0.7]), g.num_cache(xs)), logarithmic(g.axes(scatter=True), axis=3))

# Details of the text and lines above
def title_formula(xml):
    start, end = xml.index('<c:tx><c:rich>'), xml.index('</c:rich></c:tx>') + len('</c:rich></c:tx>')
    return xml[:start] + '<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>From a cell</c:v></c:pt></c:strCache></c:strRef></c:tx>' + xml[end:]


def labelled(group):
    return group.replace('<c:cat>', '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls><c:cat>')


COLOURED = '<c:spPr><a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr>'
add('Title with empty paragraph properties', g.bar_group('col', 2), change=lambda xml: xml.replace('<a:p><a:r>', '<a:p><a:pPr/><a:r>', 1))
add('Title with list defaults of 14 points', g.bar_group('col', 2), change=lambda xml: xml.replace('<a:lstStyle/>', '<a:lstStyle><a:lvl1pPr><a:defRPr sz="1400" i="1"/></a:lvl1pPr></a:lstStyle>', 1))
add('Title from a cell', g.bar_group('col', 2), change=title_formula)
add('Title from a cell, chart text 10', g.bar_group('col', 2), chart_text=text(1000), change=title_formula)
add('Title from a cell with its own text', g.bar_group('col', 2), chart_text=text(1400),
    change=lambda xml: title_formula(xml).replace('<c:overlay val="0"/></c:title>', '<c:overlay val="0"/>' + text(1200) + '</c:title>', 1))
for number in (2, 42):
    add('Data labels of style %d' % number, labelled(g.bar_group('col', 2)), None, 'r', style=number)
add('Lines with a colour only', g.bar_group('col', 2), g.axes().replace('<c:majorGridlines/>', '<c:majorGridlines>%s</c:majorGridlines>' % COLOURED)
    .replace('<c:crossAx', COLOURED + '<c:crossAx'), 'r')
add('Bars coloured by point', g.bar_group('bar', 1).replace('<c:varyColors val="0"/>', '<c:varyColors val="1"/>'), g.axes('l', 'b'), 'r')
add('Stacked areas, legend l', g.area_group(3).replace('<c:grouping val="standard"/>', '<c:grouping val="stacked"/>'), None, 'l')
add('Stacked columns, legend tr', g.bar_group('col', 3, 'stacked'), None, 'tr')
add('Lines, legend b', g.line_group(3), None, 'b')

g.build_presentation(HERE / 'chart-frame.pptx')
print(len(g.SLIDES))
