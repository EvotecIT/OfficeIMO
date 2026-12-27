"""Reproduce the charts with uneven data, date steps and spherical bubbles using the chart package writer of the AutomaticColors fixtures."""
import importlib.util
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('automatic_colors', HERE.parent / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)
g.SLIDES = []

IDS = '<c:axId val="5001"/><c:axId val="5002"/>'
NAMES = ['One', 'Two', 'Three', 'Four', 'Five']
A, B = [4, 7, 3, 6, 5], [2, 5, 6, 3, 4]
DAYS = [45292, 45296, 45301, 45320]


def add(name, group, axes=None):
    g.SLIDES.append((name, g.chart_xml(name, group, axes or g.axes()), None, None))


def group(sets, names, kind='bar'):
    body = ''.join(g.series(i, values, names[i]) for i, values in enumerate(sets))
    if kind == 'bar':
        return '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>%s<c:gapWidth val="150"/>%s</c:barChart>' % (body, IDS)
    return '<c:%sChart><c:grouping val="standard"/><c:varyColors val="0"/>%s%s</c:%sChart>' % (kind, body, IDS, kind)


def step(kind, value, unit):
    return '<c:%sUnit val="%s"/><c:%sTimeUnit val="%s"/>' % (kind, value, kind, unit)


def dates(steps=''):
    category, value = g.axes().split('<c:valAx>')
    category = (category.replace('catAx', 'dateAx').replace('<c:auto val="1"/><c:lblAlgn val="ctr"/>', '<c:auto val="0"/>')
                .replace('<c:noMultiLvlLbl val="0"/>', '<c:baseTimeUnit val="days"/>' + steps).replace('formatCode="General" sourceLinked="1"', 'formatCode="d" sourceLinked="0"'))
    category = re.sub('<c:majorTickMark val="[a-z]*"/><c:minorTickMark val="[a-z]*"/>', '<c:majorTickMark val="cross"/><c:minorTickMark val="out"/>', category)
    return category + '<c:valAx>' + value


# 1-6: lists of names and values with different lengths
add('3 names, 5 values', group([A, B], [NAMES[:3], NAMES[:3]]))
add('5 names, 3 values', group([A[:3], B[:3]], [NAMES, NAMES]))
add('Second series longer', group([A[:3], B], [NAMES[:3], NAMES]))
add('Second series shorter', group([A, B[:3]], [NAMES, NAMES[:3]]))
add('Lines, 3 names, 5 values', group([A, B], [NAMES[:3], NAMES[:3]], 'line'))
add('Areas, second series shorter', group([A, B[:3]], [NAMES, NAMES[:3]], 'area'))

# 7-14: major and minor steps of a date axis
LINE = re.sub('<c:cat>.*?</c:cat>', '<c:cat><c:numRef><c:f>Sheet1!$A$2:$A$5</c:f><c:numCache>%s</c:numCache></c:numRef></c:cat>' % g.num_cache(DAYS), group([A[:4]], [NAMES[:4]], 'line'))
WEEK = step('major', 7, 'days')
for name, steps in (('No steps', ''), ('Major 7 days', WEEK), ('Major 7 days, minor 0.5', WEEK + step('minor', 0.5, 'days')),
                    ('Major 7 days, minor 1', WEEK + step('minor', 1, 'days')), ('Major 7 days, minor 14', WEEK + step('minor', 14, 'days')),
                    ('Major 7 days, minor a month', WEEK + step('minor', 1, 'months')), ('Major a month', step('major', 1, 'months')),
                    ('Minor 2 days', step('minor', 2, 'days'))):
    add(name, LINE, dates(steps))


# 15-20: bubbles
def value_axis(own, position, other):
    return ('<c:valAx><c:axId val="%d"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="%s"/><c:numFmt formatCode="General" sourceLinked="0"/>'
            '<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="%d"/><c:crosses val="autoZero"/></c:valAx>' % (own, position, other))


def numbers(tag, column, values):
    return '<c:%s><c:numRef><c:f>Sheet1!$%s$2:$%s$%d</c:f><c:numCache>%s</c:numCache></c:numRef></c:%s>' % (tag, column, column, len(values) + 1, g.num_cache(values), tag)


def bubbles(sets, spherical=1, scale=100, fill=None, line='<a:noFill/>'):
    body = ''
    for index, (x, y, sizes) in enumerate(sets):
        color = '<a:srgbClr val="%s"/>' % fill if fill else '<a:schemeClr val="accent%d"/>' % (index + 1)
        body += ('<c:ser><c:idx val="%d"/><c:order val="%d"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache>%s</c:strCache></c:strRef></c:tx><c:spPr><a:solidFill>%s</a:solidFill>%s</c:spPr>'
                 '<c:invertIfNegative val="0"/>%s%s%s<c:bubble3D val="%d"/></c:ser>'
                 % (index, index, g.str_cache(['Series %d' % (index + 1)]), color, line if line.startswith('<a:ln') else '<a:ln>%s</a:ln>' % line,
                    numbers('xVal', 'A', x), numbers('yVal', 'B', y), numbers('bubbleSize', 'C', sizes), spherical))
    return '<c:bubbleChart><c:varyColors val="0"/>%s<c:bubbleScale val="%d"/><c:showNegBubbles val="0"/>%s</c:bubbleChart>' % (body, scale, IDS)


XY = value_axis(5001, 'b', 5002) + value_axis(5002, 'l', 5001)
MANY = [([2, 4, 6, 8], [30, 60, 40, 70], [1, 4, 9, 16]), ([2, 4, 6, 8], [60, 20, 70, 30], [1, 4, 9, 16])]
ONE = [([5], [50], [1])]
add('Flat bubbles', bubbles(MANY, spherical=0), XY)
add('Spheres', bubbles(MANY), XY)
add('One sphere', bubbles(ONE, scale=300), XY)
add('Red sphere', bubbles(ONE, scale=300, fill='FF0000'), XY)
add('Grey sphere', bubbles(ONE, scale=300, fill='808080'), XY)
add('Outlined sphere', bubbles(ONE, scale=300, line='<a:ln w="28575"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'), XY)

g.build_presentation(Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / 'data-shapes.pptx')
print(len(g.SLIDES))
