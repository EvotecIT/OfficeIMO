"""Reproduce the bubble chart label cohort using the chart package writer of the AutomaticColors fixtures."""
import importlib.util
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
CHARTS = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE.parent
spec = importlib.util.spec_from_file_location('automatic_colors', CHARTS / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)
g.SLIDES = []

IDS = '<c:axId val="5001"/><c:axId val="5002"/>'
LINKED = '<c:numFmt formatCode="General" sourceLinked="1"/>'
X, Y, SIZES = [2, 4, 6, 8], [30, 60, 40, 70], [1, 4, 9, 16]


def numbers(values, code='General', column='A'):
    points = ''.join('<c:pt idx="%d"><c:v>%r</c:v></c:pt>' % item for item in enumerate(values) if item[1] is not None)
    return ('<c:numRef><c:f>Sheet1!$%s$2:$%s$%d</c:f><c:numCache><c:formatCode>%s</c:formatCode><c:ptCount val="%d"/>%s</c:numCache></c:numRef>'
            % (column, column, len(values) + 1, code, len(values), points))


def code(text, linked=0):
    return '<c:numFmt formatCode="%s" sourceLinked="%d"/>' % (text, linked)


def flags(**shown):
    names = (('showLegendKey', 'key'), ('showVal', 'val'), ('showCatName', 'cat'), ('showSerName', 'ser'), ('showPercent', 'pct'), ('showBubbleSize', 'size'))
    return ''.join('<c:%s val="%d"/>' % (name, shown.get(short, 0)) for name, short in names)


def labels(number_format='', position='', text='', points='', separator='', shape='', **shown):
    return '<c:dLbls>%s%s%s%s%s%s%s</c:dLbls>' % (points, number_format, shape, text, '<c:dLblPos val="%s"/>' % position if position else '',
                                                 flags(**shown), '<c:separator>%s</c:separator>' % separator if separator else '')


def point(index, inside='', position='', **shown):
    return '<c:dLbl><c:idx val="%d"/>%s%s%s</c:dLbl>' % (index, inside, '<c:dLblPos val="%s"/>' % position if position else '', flags(**shown))


def run(size=None, bold=None, color=None):
    attributes = ('' if size is None else ' sz="%d"' % size) + ('' if bold is None else ' b="%d"' % bold)
    fill = '' if color is None else '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % color
    return '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr%s>%s</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>' % (attributes, fill)


def series(index, extra='', x=None, y=None, size=None, name=None):
    x, y, size = x or numbers(X), y or numbers(Y, column='B'), size or numbers(SIZES, column='C')
    return ('<c:ser><c:idx val="%d"/><c:order val="%d"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache>%s</c:strCache></c:strRef></c:tx>'
            '<c:spPr><a:solidFill><a:schemeClr val="accent%d"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/>%s'
            '<c:xVal>%s</c:xVal><c:yVal>%s</c:yVal><c:bubbleSize>%s</c:bubbleSize><c:bubble3D val="0"/></c:ser>'
            % (index, index, g.str_cache([name or 'Series %d' % (index + 1)]), index % 6 + 1, extra, x, y, size))


def bubbles(body, group='', scale=100, represents='', negative=0):
    return ('<c:bubbleChart><c:varyColors val="0"/>%s%s<c:bubbleScale val="%d"/><c:showNegBubbles val="%d"/>%s%s</c:bubbleChart>'
            % (body, group, scale, negative, '<c:sizeRepresents val="%s"/>' % represents if represents else '', IDS))


GRID = '<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>'


def automatic():
    return g.axes(scatter=True).replace('<c:majorGridlines/>', GRID)


def scatter(shown):
    return ('<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>%s%s</c:scatterChart>'
            % (re.sub('<c:(invertIfNegative|bubble3D) val="0"/>|<c:bubbleSize>.*</c:bubbleSize>', '', series(0, shown, FORMATS['x'], FORMATS['y'])), IDS))


def fixed():
    """Axes with stored limits, so that every bubble centre is known."""
    first, second = automatic().split('<c:valAx>')[1:]
    limit = '<c:scaling><c:orientation val="minMax"/><c:max val="%d"/><c:min val="0"/></c:scaling>'
    plain = '<c:scaling><c:orientation val="minMax"/></c:scaling>'
    return '<c:valAx>' + first.replace(plain, limit % 10) + '<c:valAx>' + second.replace(plain, limit % 100)


def add(title, group, axes=None, legend=False):
    g.SLIDES.append((title, g.chart_xml(title, group, axes or automatic(), legend=legend), None, None))


# What a label shows
add('No labels', bubbles(series(0)))
for title, shown in (('value', dict(val=1)), ('X value', dict(cat=1)), ('series name', dict(ser=1)), ('size', dict(size=1)), ('percentage', dict(pct=1)), ('legend key and value', dict(key=1, val=1)),
                     ('legend key only', dict(key=1)), ('X and Y', dict(cat=1, val=1)), ('Y and size', dict(val=1, size=1)), ('name, X, Y and size', dict(ser=1, cat=1, val=1, size=1)),
                     ('everything', dict(key=1, ser=1, cat=1, val=1, size=1, pct=1))):
    add('Labels with ' + title, bubbles(series(0, labels(LINKED, **shown))))
add('Labels with a separator', bubbles(series(0, labels(LINKED, separator=' | ', ser=1, cat=1, val=1, size=1))))
add('Labels with a line break', bubbles(series(0, labels(LINKED, separator='\n', cat=1, val=1, size=1))))
# Where it stands
for position in ('ctr', 'l', 'r', 't', 'b'):
    add('Position ' + position, bubbles(series(0, labels(LINKED, position, val=1))))
    add('Position %s, long text' % position, bubbles(series(0, labels(LINKED, position, ser=1, cat=1, val=1, size=1))))
    add('Position %s, scale 30' % position, bubbles(series(0, labels(LINKED, position, val=1)), scale=30))
add('Position r, 20 point text', bubbles(series(0, labels(LINKED, 'r', run(2000), val=1))))
add('Position t, 20 point text', bubbles(series(0, labels(LINKED, 't', run(2000), val=1))))
add('Scale 200', bubbles(series(0, labels(LINKED, val=1)), scale=200))
add('Size as width', bubbles(series(0, labels(LINKED, val=1)), represents='w'))
add('Fixed axes', bubbles(series(0, labels(LINKED, val=1))), fixed())
add('Fixed axes without labels', bubbles(series(0)), fixed())
add('Labels at the edges of the plot', bubbles(series(0, labels(LINKED, ser=1, val=1), numbers([0, 0, 10, 10]), numbers([0, 100, 0, 100], column='B'))))
# Which numbers they format
FORMATS = dict(x=numbers(X, '0.0'), y=numbers([0.3, 0.6, 0.4, 0.7], '0%', 'B'), size=numbers(SIZES, '&quot;$&quot;0.00', 'C'))
for title, number_format in (('linked', LINKED), ('no format', ''), ('0.000 not linked', code('0.000')), ('0.000 linked', code('0.000', 1)), ('General not linked', code('General'))):
    add('All parts, ' + title, bubbles(series(0, labels(number_format, cat=1, val=1, size=1), **FORMATS)))
add('Size only, linked', bubbles(series(0, labels(LINKED, size=1), **FORMATS)))
add('Size only, 0.000 not linked', bubbles(series(0, labels(code('0.000'), size=1), **FORMATS)))
add('X only, 0.000 not linked', bubbles(series(0, labels(code('0.000'), cat=1), **FORMATS)))
add('Long numbers', bubbles(series(0, labels(cat=1, val=1, size=1), numbers([1.23456789, 4, 6, 8]), numbers([33.3333333333, 60, 40, 70], column='B'), numbers([1.1111111111, 4, 9, 16], column='C'))))
# Points that are special
add('Missing size', bubbles(series(0, labels(LINKED, val=1, size=1), size=numbers([1, None, 9, 16], column='C'))))
add('Size zero', bubbles(series(0, labels(LINKED, val=1, size=1), size=numbers([1, 0, 9, 16], column='C'))))
add('Negative size', bubbles(series(0, labels(LINKED, val=1, size=1), size=numbers([1, -4, 9, 16], column='C'))))
add('Negative size shown', bubbles(series(0, labels(LINKED, val=1, size=1), size=numbers([1, -4, 9, 16], column='C')), negative=1))
add('Missing Y', bubbles(series(0, labels(LINKED, val=1, size=1), y=numbers([30, None, 40, 70], column='B'))))
add('Missing X', bubbles(series(0, labels(LINKED, cat=1, val=1), x=numbers([2, None, 6, 8]))))
add('X as text', bubbles(series(0, labels(LINKED, cat=1, val=1), x='<c:strRef><c:f>Sheet1!$A$2:$A$5</c:f><c:strCache>%s</c:strCache></c:strRef>' % g.str_cache(['One', 'Two', 'Three', 'Four']))))
add('No sizes', bubbles(series(0, labels(LINKED, val=1, size=1)).replace('<c:bubbleSize>%s</c:bubbleSize>' % numbers(SIZES, column='C'), '')))
# Single points, groups and several series
add('Label of one point', bubbles(series(0, '<c:dLbls>%s%s</c:dLbls>' % (point(1, val=1), flags()))))
add('One label deleted', bubbles(series(0, labels(LINKED, points='<c:dLbl><c:idx val="1"/><c:delete val="1"/></c:dLbl>', val=1))))
add('One label at another place', bubbles(series(0, labels(LINKED, points=point(1, position='t', val=1), val=1))))
add('One label with other content', bubbles(series(0, labels(LINKED, points=point(1, LINKED, size=1), val=1))))
add('One label with text', bubbles(series(0, labels(LINKED, points=point(1, '<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Own text</a:t></a:r></a:p></c:rich></c:tx>', val=1), val=1))))
add('One label moved', bubbles(series(0, labels(LINKED, points=point(1, '<c:layout><c:manualLayout><c:x val="0.1"/><c:y val="-0.1"/></c:manualLayout></c:layout>', val=1), val=1))))
TWO = series(0, '%s'), series(1, '%s', numbers([1, 3, 5, 7]), numbers([80, 20, 90, 50], column='D'), numbers([9, 2, 4, 25], column='E'))
add('Group labels', bubbles(TWO[0] % '' + TWO[1] % '', labels(LINKED, val=1)))
add('Group labels, one series with its own', bubbles(TWO[0] % labels(LINKED, size=1) + TWO[1] % '', labels(LINKED, val=1)))
add('Group labels, one series without', bubbles(TWO[0] % '<c:dLbls><c:delete val="1"/></c:dLbls>' + TWO[1] % '', labels(LINKED, val=1)))
add('Labels of one series', bubbles(TWO[0] % labels(LINKED, val=1) + TWO[1] % ''))
add('Two series with legend', bubbles(TWO[0] % labels(LINKED, val=1) + TWO[1] % labels(LINKED, 'ctr', size=1)), legend=True)
# How they look
add('Red bold labels', bubbles(series(0, labels(LINKED, 'ctr', run(1400, 1, 'C00000'), val=1))))
add('Labels with fill and outline', bubbles(series(0, labels(LINKED, val=1, shape='<c:spPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr>'))))
add('Labels on dark bubbles', bubbles(series(0, labels(LINKED, 'ctr', val=1)).replace('<a:schemeClr val="accent1"/>', '<a:srgbClr val="1F2A44"/>')))
add('Gridlines of both axes', bubbles(series(0, labels(LINKED, val=1))), automatic().replace('<c:axPos val="b"/>', '<c:axPos val="b"/>' + GRID))
add('Vary colours by point', bubbles(series(0, labels(LINKED, val=1))).replace('<c:varyColors val="0"/>', '<c:varyColors val="1"/>'))

# Long texts, and labels with an own format under other axes
def names(texts, extra=None, scale=30):
    """One series per text, each with a single bubble; the texts are the labels."""
    return bubbles(''.join(series(i, extra or labels(LINKED, ser=1), numbers([2 + i % 2 * 4]), numbers([92 - i * 84 / max(1, len(texts) - 1)], column='B'), numbers([4], column='C'), text)
                           for i, text in enumerate(texts)), scale=scale)


WORDS = 'one two three four five six seven eight nine ten eleven twelve thirteen fourteen'.split()
add('Longer and longer names', names([' '.join(WORDS[:n]) for n in (3, 4, 5, 6, 7, 9, 14)]))
add('Longer and longer names, 14 points', names([' '.join(WORDS[:n]) for n in (2, 3, 4, 5, 6, 8)], labels(LINKED, text=run(1400), ser=1)))
add('Names without spaces', names(['n' * n for n in (12, 16, 20, 24, 28, 40)]))
add('Long names above', names([' '.join(WORDS[:n]) for n in (4, 7, 9, 14)], labels(LINKED, 't', ser=1)))
add('Long names with a value and separator', names([' '.join(WORDS[:n]) for n in (4, 5, 6, 7)], labels(LINKED, separator=', ', ser=1, val=1, size=1)))
add('Display units on the value axis', bubbles(series(0, labels(LINKED, cat=1, val=1, size=1), y=numbers([3000, 6000, 4000, 7000], column='B'))),
    fixed().replace('<c:max val="100"/>', '<c:max val="10000"/>').replace('<c:crossBetween val="between"/>', '<c:crossBetween val="between"/><c:dispUnits><c:builtInUnit val="thousands"/></c:dispUnits>'))
add('Dates as X', bubbles(series(0, labels(LINKED, cat=1), numbers([45352, 45354, 45356, 45358], 'm/d/yyyy'))))
add('Scatter with X and Y, 0.000 not linked', scatter(labels(code('0.000'), cat=1, val=1)))
add('Scatter with X and Y, linked', scatter(labels(LINKED, cat=1, val=1)))
# Labels that turn all their parts off
OWN = '<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Own text</a:t></a:r>%s</a:p></c:rich></c:tx>'
FIELD = '<a:fld id="{F0E1D2C3-B4A5-4697-8899-AABBCCDDEEFF}" type="YVALUE"><a:rPr lang="en-US"/><a:t>[Y]</a:t></a:fld>'
add('Text without shown parts', bubbles(series(0, labels(LINKED, points=point(1, OWN % ''), val=1))))
add('Text and field without shown parts', bubbles(series(0, labels(LINKED, points=point(1, OWN % FIELD), val=1))))
add('Text with legend key only', bubbles(series(0, labels(LINKED, points=point(1, OWN % '', key=1), val=1))))
add('Text of the only label', bubbles(series(0, labels(points=point(1, OWN % '')))))

g.build_presentation(HERE / 'bubble-labels.pptx')
print(len(g.SLIDES))
