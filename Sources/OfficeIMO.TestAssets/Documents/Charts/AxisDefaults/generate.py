"""Reproduce charts that leave their categories, axis limits and appearance to Office, with the helpers of the SourceFormats fixtures."""
import re
from pathlib import Path

HERE = Path(__file__).resolve().parent
FORMATS = HERE.parent / 'SourceFormats' / 'generate.py'
# Only the helpers; the number format cohort itself is not built again.
helpers = {'__file__': str(FORMATS), '__name__': 'source_formats'}
exec(compile(FORMATS.read_text().split('# Ordinary category axes')[0], str(FORMATS), 'exec'), helpers)
g, day, numbers, reference, names, series, bars, lines, area, axes, labels, IDS = (helpers[name] for name in (
    'g', 'day', 'numbers', 'reference', 'names', 'series', 'bars', 'lines', 'area', 'axes', 'labels', 'IDS'))

A, B = [4, 7, 5, 9], [3, 6, 8, 2]
NAMES = names(['North', 'South', 'East', 'West'])
FILL = '<c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr>'
OUTLINE = '<c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill><a:ln w="25400"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln></c:spPr>'
TREND = '<c:trendline>%s<c:trendlineType val="linear"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>'
PLAIN = '<c:scaling><c:orientation val="minMax"/></c:scaling>'


def add(title, group, axes_xml=None, style=2, legend=False, change=lambda xml: xml):
    g.SLIDES.append((title, change(g.chart_xml(title, group, axes() if axes_xml is None else axes_xml, style=style, legend=legend)), None, None))


def source(values, column='B', **options):
    return reference(values, column=column, **options)


def scatter(x, y, extra='', style='lineMarker', tail=''):
    return ('<c:scatterChart><c:scatterStyle val="%s"/><c:varyColors val="0"/>%s%s</c:scatterChart>'
            % (style, series(0, source(y), x, extra, tail, 'xVal', 'yVal'), IDS))


def scaled(low=None, high=None, unit=None, base=None, positions=('b', 'l'), order='minMax', which=1, scatter_axes=False):
    """The axes with a stored scale on the value axis, or on the first axis."""
    text = '<c:scaling>%s<c:orientation val="%s"/>%s%s</c:scaling>' % (
        '' if base is None else '<c:logBase val="%s"/>' % base, order,
        '' if high is None else '<c:max val="%s"/>' % high, '' if low is None else '<c:min val="%s"/>' % low)
    parts = (g.axes(scatter=True) if scatter_axes else axes(positions=positions)).split(PLAIN)
    xml = parts[0] + (text if which == 0 else PLAIN) + parts[1] + (text if which == 1 else PLAIN) + parts[2]
    if unit is not None:
        head, end = xml.rsplit('</c:valAx>', 1)
        xml = head + '<c:majorUnit val="%s"/></c:valAx>' % unit + end
    return xml


# Charts without a category source, 1-18
add('Columns without categories', bars([A, B], ''))
add('Lines without categories', lines([A, B], ''))
add('Areas without categories', area([A, B], ''))
add('Bars without categories', bars([A, B], '', 'bar'), axes(positions=('l', 'b')))
PIE = '<c:pieChart><c:varyColors val="1"/>%s<c:firstSliceAng val="0"/></c:pieChart>'
add('Pie without categories', PIE % series(0, source(A), '', labels(value=0, category=1)), '', legend=True)
add('Doughnut without categories', ('<c:doughnutChart><c:varyColors val="1"/>%s<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>'
                                    % series(0, source(A), '')), '', legend=True)
add('Radar without categories', '<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>%s%s</c:radarChart>' % (series(0, source(A), ''), IDS))
add('Labels without categories', bars([A], '', extra=labels(value=0, category=1)))
add('Categories of the second series only', bars([A, B], ['', NAMES]))
add('Categories of the first series only', bars([A, B], [NAMES, '']))
add('Second series longer than the categories', bars([A, B + [5, 6]], [NAMES, '']))
add('Second series longer, no categories', bars([A, B + [5, 6]], ''))
add('Categories shorter than the values', bars([A], names(['North', 'South'])))
add('A category without a name', bars([A], NAMES.replace('<c:pt idx="1"><c:v>South</c:v></c:pt>', '')))
add('An empty category name', bars([A], names(['North', '', 'East', 'West'])))
add('Scatter without X values', scatter('', A), g.axes(scatter=True))
add('Scatter with text as X values', scatter(NAMES, A), g.axes(scatter=True))
add('Stacks without categories in a data table', bars([A, B], '', grouping='stacked'), axes() + (
    '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="0"/></c:dTable>'))

# Automatic limits, 19-66
CLOSE = [[91, 93, 95, 92], [84, 100, 90, 95], [83, 100, 90, 95], [80, 90, 100, 85], [1000, 1010, 1005, 1002], [99.5, 100, 99.8, 99.9],
         [-91, -93, -95, -92], [-84, -100, -90, -95], [-83, -100, -90, -95], [0.5, 0.51, 0.505, 0.502], [5, 5, 5, 5],
         [1000000, 1020000, 1015000, 1005000], [105, 112, 118, 109], [42, 43, 44, 47]]
for values in CLOSE:
    add('Columns ' + ' '.join(map(str, values)), bars([values], NAMES))
for values in CLOSE[:10]:
    add('Line ' + ' '.join(map(str, values)), lines([values], NAMES))
for values in CLOSE[:5]:
    add('Area ' + ' '.join(map(str, values)), area([values], NAMES))
for values in CLOSE[:5]:
    add('Bars ' + ' '.join(map(str, values)), bars([values], NAMES, 'bar'), axes(positions=('l', 'b')))
for values in CLOSE[:5]:
    add('Scatter ' + ' '.join(map(str, values)), scatter(source(values, 'A'), values), g.axes(scatter=True))
add('Stacked columns, close totals', bars([[90, 91, 92, 93], [3, 3, 3, 3]], NAMES, grouping='stacked'))
add('Stacked areas, close totals', '<c:areaChart><c:grouping val="stacked"/><c:varyColors val="0"/>%s%s</c:areaChart>' % (
    ''.join(series(i, source(v, 'BC'[i]), NAMES) for i, v in enumerate([[90, 91, 92, 93], [3, 3, 3, 3]])), IDS))
add('Columns of two series, close together', bars([[91, 93, 95, 92], [96, 97, 94, 98]], NAMES))
add('Columns and a line, close together', bars([[91, 93, 95, 92]], NAMES) + lines([[96, 97, 94, 98]], NAMES, first=1))
add('Columns with a stored unit, close together', bars([[91, 93, 95, 92]], NAMES), scaled(unit=2))
add('Columns with a stored maximum, close together', bars([[91, 93, 95, 92]], NAMES), scaled(high=100))
add('Columns with a stored minimum, close together', bars([[91, 93, 95, 92]], NAMES), scaled(low=90))
add('Columns in reverse, close together', bars([[91, 93, 95, 92]], NAMES), scaled(order='maxMin'))
add('Radar, close together', '<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>%s%s</c:radarChart>' % (series(0, source([91, 93, 95, 92]), NAMES), IDS))

# Large and small General numbers on the axis and in labels, 67-80
for top in (8e8, 9.4e8, 1.2e9, 5e9, 1.5e10, 2.4e11, 3e12, -5e9, 2e-3, 2e-5, 5e-6, 2e-10):
    add('Values up to %g' % top, bars([[top, top / 2, top / 4]], names(['One', 'Two', 'Three']), extra=labels()))
add('Large values, General not linked', bars([[5e9, 2e9]], names(['One', 'Two'])), axes(value='<c:numFmt formatCode="General" sourceLinked="0"/>'))
add('Large values on both axes', scatter(source([1e9, 2.5e9, 4e9], 'A'), [2e9, 7e9, 5e9]), g.axes(scatter=True))

# Stored limits with automatic steps, 81-93
SPREAD = [4, 17, 9, 12]
for low, high, unit in ((3, None, None), (None, 17, None), (3, 17, None), (0.5, None, None), (-3, None, None), (3, None, 5), (None, 17, 5), (3, 18, 5), (2.5, 20, None)):
    add('Minimum %s, maximum %s, unit %s' % (low, high, unit), bars([SPREAD], NAMES), scaled(low, high, unit))
add('Bars with a stored minimum', bars([SPREAD], NAMES, 'bar'), scaled(3, positions=('l', 'b')))
add('Scatter with a stored X minimum', scatter(source(SPREAD, 'A'), A), scaled(3, which=0, scatter_axes=True))
add('Minimum 3 in reverse', bars([SPREAD], NAMES), scaled(3, order='maxMin'))
add('Minimum 3 with a negative value', bars([[-4, 17, 9, 12]], NAMES), scaled(3))

# Stacks on a logarithmic axis, 94-103
STACK = [[1, 20, 300], [5, 40, 100]]
THREE = names(['One', 'Two', 'Three'])
LOG = scaled(base=10)


def stack(kind, sets, grouping):
    if kind == 'bar':
        return bars(sets, THREE, grouping=grouping)
    body = ''.join(series(i, source(v, 'BC'[i]), THREE, '', '<c:smooth val="0"/>' if kind == 'line' else '') for i, v in enumerate(sets))
    return '<c:%sChart><c:grouping val="%s"/><c:varyColors val="0"/>%s%s</c:%sChart>' % (kind, grouping, body, IDS, kind)


for kind in ('bar', 'line', 'area'):
    add('Logarithmic 100%% stack, %s' % kind, stack(kind, STACK, 'percentStacked'), LOG)
add('Logarithmic stack with negative values', stack('bar', [[1, 20, 300], [5, -4, -100]], 'stacked'), LOG)
add('Logarithmic stack with a negative total', stack('bar', [[1, 20, 300], [5, -40, 100]], 'stacked'), LOG)
add('Logarithmic stack, negative first', stack('bar', [[1, -20, 300], [5, 40, 100]], 'stacked'), LOG)
add('Logarithmic stack below 1', stack('bar', [[0.01, 0.2, 3], [0.05, 0.4, 1]], 'stacked'), LOG)
add('Logarithmic stack across 1', stack('bar', [[0.5, 0.2, 3], [5, 40, 1]], 'stacked'), LOG)
add('Logarithmic line stack below 1', stack('line', [[0.01, 0.2, 3], [0.05, 0.4, 1]], 'stacked'), LOG)
add('Logarithmic area stack below 1', stack('area', [[0.01, 0.2, 3], [0.05, 0.4, 1]], 'stacked'), LOG)

# Negative columns, 104-115
SIGNS = [4, -7, 5, -3]
for name, extra in (('no fill', ''), ('a fill', FILL), ('a fill and an outline', OUTLINE), ('invertIfNegative 1', FILL + '<c:invertIfNegative val="1"/>'),
                    ('invertIfNegative 0', FILL + '<c:invertIfNegative val="0"/>'), ('invertIfNegative without a value', FILL + '<c:invertIfNegative/>'),
                    ('an outline and invertIfNegative 1', OUTLINE + '<c:invertIfNegative val="1"/>'),
                    ('a point fill', FILL + '<c:dPt><c:idx val="1"/>%s</c:dPt>' % FILL.replace('4472C4', '70AD47')),
                    ('a point with invertIfNegative 0', FILL + '<c:dPt><c:idx val="1"/><c:invertIfNegative val="0"/></c:dPt>')):
    add('Negative columns, ' + name, bars([SIGNS], NAMES, extra=extra), legend=True)
add('Negative bars, no fill', bars([SIGNS], NAMES, 'bar'), axes(positions=('l', 'b')))
add('Negative stacks, no fill', bars([SIGNS, [2, -1, -3, 4]], NAMES, grouping='stacked'))
add('Negative columns, no fill, style 1', bars([SIGNS], NAMES), style=1)

# Smoothing and trendlines, 116-130
WAVE = [2, 9, 3, 8]


def curve(tail):
    return '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>%s<c:marker val="1"/>%s</c:lineChart>' % (series(0, source(WAVE), NAMES, '', tail), IDS)


for name, tail in (('no smooth', ''), ('smooth without a value', '<c:smooth/>'), ('smooth 0', '<c:smooth val="0"/>')):
    add('Line, ' + name, curve(tail))
for style in ('lineMarker', 'smoothMarker', 'smooth', 'marker', 'line'):
    add('Scatter, %s, no smooth' % style, scatter(source([1, 2, 3, 4], 'A'), WAVE, style=style), g.axes(scatter=True))
add('Scatter, smoothMarker, smooth 0', scatter(source([1, 2, 3, 4], 'A'), WAVE, style='smoothMarker', tail='<c:smooth val="0"/>'), g.axes(scatter=True))
for style in (2, 1, 34, 42):
    add('Trendline without a line, style %d' % style, bars([WAVE], NAMES, extra='<c:invertIfNegative val="0"/>' + TREND % ''), style=style, legend=True)
add('Trendline with a fill only', bars([WAVE], NAMES, extra=FILL + '<c:invertIfNegative val="0"/>' + TREND % '<c:spPr><a:ln/></c:spPr>'), legend=True)
add('Trendline with a width only', bars([WAVE], NAMES, extra=FILL + '<c:invertIfNegative val="0"/>' + TREND % '<c:spPr><a:ln w="38100"/></c:spPr>'), legend=True)

# Series outlines of the classic styles, 131-154
for style in (1, 3, 9, 10, 17, 18, 25, 26, 33, 34, 35, 41, 42, 43):
    add('Columns in style %d' % style, bars([A, B], NAMES, extra='<c:invertIfNegative val="0"/>'), style=style, legend=True)
for style in (10, 26, 34, 42):
    add('Pie in style %d' % style, PIE % series(0, source(A), NAMES), '', style=style, legend=True)
for style in (2, 10, 26, 34):
    add('Areas in style %d' % style, area([[9, 9, 8, 9], B], NAMES), style=style, legend=True)
for style in (10, 34):
    add('Lines in style %d' % style, lines([A, B], NAMES), style=style, legend=True)

# Dates below zero, 155-160
for serials in ([-3, 2, 3, 6], [-40, -3, 2, 10], [-10, -8, -5, -4], [-1, 0, 1, 2], [-400, -100, 50, 200]):
    add('Dates ' + ' '.join(map(str, serials)), bars([A], reference(serials, 'm/d/yyyy')))
add('Dates -3 2 3 6 on a line', lines([A], reference([-3, 2, 3, 6], 'm/d/yyyy')))

# Further combinations, 161-172
for style in (18, 26, 42):
    add('Lines in style %d' % style, lines([A, B], NAMES), style=style, legend=True)
add('Logarithmic stack of three with negative values', bars([[1, 20, 300], [5, -4, -100], [2, 30, 200]], THREE, grouping='stacked'), LOG)
add('Logarithmic stack of three, negative first', bars([[-1, -20, 300], [5, 40, 100], [2, 30, 200]], THREE, grouping='stacked'), LOG)
add('Minimum 3, maximum 17, unit 5', bars([SPREAD], NAMES), scaled(3, 17, 5))
add('Minimum 3 and maximum 17 in reverse, unit 5', bars([SPREAD], NAMES), scaled(3, 17, 5, order='maxMin'))
add('A point fill, series invertIfNegative 0', bars([SIGNS], NAMES, extra=FILL + '<c:invertIfNegative val="0"/><c:dPt><c:idx val="1"/>%s</c:dPt>' % FILL.replace('4472C4', '70AD47')))
add('A negative point with a fill and invertIfNegative 0', bars([SIGNS], NAMES, extra=FILL + '<c:dPt><c:idx val="1"/><c:invertIfNegative val="0"/>%s</c:dPt>' % FILL.replace('4472C4', '70AD47')))
add('Four columns in style 36', bars([[5, 6], [4, 5], [3, 4], [2, 3]], names(['One', 'Two']), extra='<c:invertIfNegative val="0"/>'), style=36, legend=True)
add('Lines without markers, style 2', lines([A, B], NAMES, '<c:marker><c:symbol val="none"/></c:marker>'), legend=True)
add('Lines without markers, style 10', lines([A, B], NAMES, '<c:marker><c:symbol val="none"/></c:marker>'), style=10, legend=True)

# Stacks of small and negative values on a logarithmic axis, 173-174
add('Logarithmic stack that crosses 1', bars([[0.4, 0.4, 0.4, 0.5], [-0.5, 0.3, -3, 0.5], [0.8, 0.2, 0.5, 0.7]], NAMES, grouping='stacked'), LOG)
add('Logarithmic stack that crosses 1, negative first', bars([[-0.4, 0.6, -0.1], [0.3, 0.6, 2], [0.2, -0.5, 0.5]], THREE, grouping='stacked'), LOG)

if __name__ == '__main__':
    g.build_presentation(HERE / 'axis-defaults.pptx')
    print(len(g.SLIDES))
