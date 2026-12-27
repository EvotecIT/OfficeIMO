"""Reproduce the 3-D chart cohort using the chart package writer of the AutomaticColors fixtures."""
import importlib.util
import re
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('automatic_colors', HERE.parent / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)
g.SLIDES = []

NAMES = ['One', 'Two', 'Three', 'Four']
A, B, C = [4, 7, 3, 6], [2, 5, 6, 3], [5, 3, 2, 4]
IDS = '<c:axId val="5001"/><c:axId val="5002"/>'
SERIES_AXIS = ('<c:serAx><c:axId val="5003"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="none"/>'
               '<c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="5001"/><c:crosses val="autoZero"/></c:serAx>')


def view(x=15, y=20, right=1, perspective=30, height=None, depth=None):
    return ('<c:view3D><c:rotX val="%d"/>%s<c:rotY val="%d"/>%s<c:rAngAx val="%d"/>%s</c:view3D>'
            % (x, '' if height is None else '<c:hPercent val="%d"/>' % height, y, '' if depth is None else '<c:depthPercent val="%d"/>' % depth,
               right, '' if perspective is None else '<c:perspective val="%d"/>' % perspective))


def turned(y=20, x=15, perspective=30, **more):
    return view(x, y, 0, perspective, **more)


def solid(color):
    return '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % color


def paint(color):
    return '<c:spPr>%s</c:spPr>' % solid(color)


def add(name, group, look=None, axes=None, deep=False, walls='', legend=False, plain=True):
    chart = g.chart_xml(name, group, (g.axes() if axes is None else axes) + (SERIES_AXIS if deep else ''), legend=legend)
    chart = chart.replace('<c:autoTitleDeleted val="0"/>', '<c:autoTitleDeleted val="0"/>' + (view() if look is None else look) + walls)
    g.SLIDES.append((name, chart, None, None))


def bars(sets, grouping='clustered', direction='col', gap=150, depth=None, shape='box', deep=False, extra='', tail=''):
    body = ''.join(g.series(i, v, NAMES[:len(v)], extra=extra + '<c:invertIfNegative val="0"/>') for i, v in enumerate(sets))
    return ('<c:bar3DChart><c:barDir val="%s"/><c:grouping val="%s"/><c:varyColors val="0"/>%s%s<c:gapWidth val="%d"/>%s<c:shape val="%s"/>%s<c:axId val="%d"/></c:bar3DChart>'
            % (direction, grouping, body, tail, gap, '' if depth is None else '<c:gapDepth val="%d"/>' % depth, shape, IDS, 5003 if deep else 0))


def lines(sets, depth=None):
    body = ''.join(g.series(i, v, NAMES) for i, v in enumerate(sets)).replace('</c:ser>', '<c:smooth val="0"/></c:ser>')
    return '<c:line3DChart><c:grouping val="standard"/><c:varyColors val="0"/>%s%s%s<c:axId val="5003"/></c:line3DChart>' % (body, '' if depth is None else '<c:gapDepth val="%d"/>' % depth, IDS)


def areas(sets, grouping='standard', deep=True, depth=None):
    body = ''.join(g.series(i, v, NAMES) for i, v in enumerate(sets))
    return '<c:area3DChart><c:grouping val="%s"/><c:varyColors val="0"/>%s%s%s<c:axId val="%d"/></c:area3DChart>' % (grouping, body, '' if depth is None else '<c:gapDepth val="%d"/>' % depth, IDS, 5003 if deep else 0)


def pie(values, extra='', tail=''):
    return '<c:pie3DChart><c:varyColors val="1"/>%s%s</c:pie3DChart>' % (g.series(0, values, ['Slice %d' % (i + 1) for i in range(len(values))], extra=extra), tail)


def surface(sets, names, wire=0, flat=False):
    body = ''.join(g.series(i, v, names) for i, v in enumerate(sets))
    kind = 'surfaceChart' if flat else 'surface3DChart'
    return '<c:%s><c:wireframe val="%d"/>%s<c:bandFmts/>%s<c:axId val="5003"/></c:%s>' % (kind, wire, body, IDS, kind)


BAR = g.axes('l', 'b')
LABELS = ('<c:dLbls>%s<c:showLegendKey val="0"/><c:showVal val="%d"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="%d"/><c:showBubbleSize val="0"/></c:dLbls>')

# 1-24: columns
add('Columns, right angles', bars([A, B]))
add('Columns, perspective 30', bars([A, B]), turned())
add('Columns, perspective 0', bars([A, B]), turned(perspective=0))
add('Columns, perspective 90', bars([A, B]), turned(perspective=90))
add('Columns, view without angles', bars([A, B]), '<c:view3D><c:perspective val="30"/></c:view3D>')
add('Columns, right angles 30 40', bars([A, B]), view(30, 40))
add('Columns, right angles 0 0', bars([A, B]), view(0, 0))
add('Columns, right angles turned left', bars([A, B]), view(15, 340))
add('Columns, right angles 90 45', bars([A, B]), view(90, 45))
add('Columns, turned 45 from 30', bars([A, B]), turned(45, 30))
add('Columns, turned 110', bars([A, B]), turned(110))
add('Columns, turned 200', bars([A, B]), turned(200))
add('Columns, turned 300', bars([A, B]), turned(300))
add('Columns, from below', bars([A, B]), turned(20, -15))
add('Columns, right angles, deep', bars([A, B]), view(depth=300))
add('Columns, right angles, low', bars([A, B]), view(height=50))
add('Columns, perspective, low and deep', bars([A, B]), turned(height=50, depth=200))
add('Columns, narrow gaps', bars([A, B], gap=0, depth=0))
add('Columns, wide gaps', bars([A, B], gap=300, depth=300))
add('One series', bars([A]))
add('Three series, two categories', bars([A[:2], B[:2], C[:2]]), turned())
add('Negative columns', bars([[4, -3, 2, -5], [2, 3, -1, 1]]))
add('Stacked columns', bars([A, B, C], 'stacked'))
add('Percent columns', bars([A, B, C], 'percentStacked'), turned())
# 25-31: columns along the depth
add('Columns behind each other, right angles', bars([A, B, C], 'standard', deep=True), deep=True)
add('Columns behind each other, perspective', bars([A, B, C], 'standard', deep=True), turned(), deep=True)
add('Columns behind each other, no series axis', bars([A, B, C], 'standard'), turned())
add('Columns behind each other, narrow', bars([A, B], 'standard', gap=50, depth=50, deep=True), turned(), deep=True)
add('Columns behind each other, deep', bars([A, B], 'standard', deep=True), turned(depth=200), deep=True)
add('Columns behind each other, turned 200', bars([A, B, C], 'standard', deep=True), turned(200), deep=True)
add('Columns behind each other, turned 110', bars([A, B, C], 'standard', deep=True), turned(110, 30), deep=True)
# 32-39: bars
add('Bars, right angles', bars([A, B], direction='bar'), axes=BAR)
add('Bars, perspective', bars([A, B], direction='bar'), turned(), axes=BAR)
add('Bars, stacked', bars([A, B, C], 'stacked', 'bar'), axes=BAR)
add('Bars, percent perspective', bars([A, B, C], 'percentStacked', 'bar'), turned(), axes=BAR)
add('Bars, right angles 30 40', bars([A, B], direction='bar'), view(30, 40), axes=BAR)
add('Bars, low', bars([A, B], direction='bar'), view(height=50), axes=BAR)
add('Bars, tall', bars([A, B], direction='bar'), view(height=139), axes=BAR)
add('Negative bars', bars([[4, -3, 2, -5]], direction='bar'), turned(), axes=BAR)
# 40-45: shapes
for shape in ('cylinder', 'cone', 'coneToMax', 'pyramid', 'pyramidToMax'):
    add('Shape ' + shape, bars([A, B], shape=shape), turned())
add('Stacked cones', bars([A, B, C], 'stacked', shape='cone'))
# 46-55: lines and areas
add('Lines, perspective', lines([A, B, C]), turned(), deep=True)
add('Lines, right angles', lines([A, B, C]), deep=True)
add('Lines, narrow', lines([A, B], 0), turned(30, 10), deep=True)
add('Areas, perspective', areas([A, B, C]), turned(), deep=True)
add('Areas, right angles', areas([A, B, C]), deep=True)
add('Areas, stacked', areas([A, B, C], 'stacked', False))
add('Areas, stacked perspective', areas([A, B, C], 'stacked', False), turned())
add('Areas, percent', areas([A, B, C], 'percentStacked', False), turned())
add('Areas, turned 200', areas([A, B, C]), turned(200), deep=True)
add('Areas, one series', areas([A], depth=50), turned(), deep=True)
# 56-66: pies
SLICES = [40, 25, 15, 12, 8]
add('Pie', pie(SLICES), turned(0, 30), '')
add('Pie, perspective 0', pie(SLICES), turned(0, 30, 0), '')
add('Pie, perspective 90', pie(SLICES), turned(0, 30, 90), '')
add('Pie from 15', pie(SLICES), turned(0, 15), '')
add('Pie from 60', pie(SLICES), turned(0, 60), '')
add('Pie from 90', pie(SLICES), turned(0, 90), '')
add('Pie, turned 100', pie(SLICES), turned(100, 30), '')
add('Pie, thin', pie(SLICES), turned(0, 30, height=50), '')
add('Pie, thick', pie(SLICES), turned(0, 30, height=200), '')
add('Pie, pulled apart', pie(SLICES, extra='<c:explosion val="25"/>'), turned(0, 30), '')
add('Pie, one slice out', pie(SLICES, extra='<c:dPt><c:idx val="1"/><c:bubble3D val="0"/><c:explosion val="30"/></c:dPt>'), turned(0, 30), '')
# 67-74: surfaces
GRID = [[1, 3, 5, 4], [2, 6, 9, 5], [3, 8, 7, 4], [1, 4, 5, 2]]
add('Surface', surface(GRID, NAMES), turned(), deep=True, legend=True)
add('Surface, wireframe', surface(GRID, NAMES, 1), turned(), deep=True, legend=True)
add('Surface, 45 45', surface(GRID, NAMES), turned(45, 45), deep=True)
add('Surface, right angles', surface(GRID, NAMES), deep=True)
add('Contour', surface(GRID, NAMES, flat=True), turned(0, 90, 0), deep=True, legend=True)
add('Contour, wireframe', surface(GRID, NAMES, 1, True), turned(0, 90, 0), deep=True, legend=True)
add('Surface, negative', surface([[-4, 2, 3], [5, -2, 1], [0, 4, -3]], NAMES[:3]), turned(), deep=True)
add('Surface, turned 200', surface(GRID, NAMES), turned(200, 30), deep=True)
# 75-84: walls, labels, room
WALLS = ('<c:floor><c:thickness val="0"/>%s</c:floor><c:sideWall><c:thickness val="0"/>%s</c:sideWall><c:backWall><c:thickness val="0"/>%s</c:backWall>'
         % (paint('C0C0C0'), paint('E8F0FF'), paint('FFF4D0')))
add('Coloured walls', bars([A, B]), walls=WALLS)
add('Coloured walls, perspective', bars([A, B]), turned(), walls=WALLS)
add('Thick walls', bars([A, B]), turned(), walls=WALLS.replace('thickness val="0"', 'thickness val="20"'))
add('Column values', bars([A, B], tail=LABELS % ('', 1, 0)))
add('Column values, perspective', bars([A, B], tail=LABELS % ('', 1, 0)), turned())
add('Bar values', bars([A, B], direction='bar', tail=LABELS % ('', 1, 0)), axes=BAR)
add('Pie labels', pie(SLICES, tail=LABELS % ('', 0, 1)), turned(0, 30), '')
add('Pie labels outside', pie(SLICES, tail=LABELS % ('<c:dLblPos val="outEnd"/>', 0, 1)), turned(0, 30), '')
add('Pie with a legend', pie(SLICES), turned(0, 30), '', legend=True)
add('Columns with a legend', bars([A, B]), turned(), legend=True)

# 85-90: views without angles, data tables
FLAT = '<c:view3D><c:perspective val="30"/></c:view3D>'
TABLE = '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>'
add('Pie, view without angles', pie(SLICES), FLAT, '')
add('Lines, view without angles', lines([A, B]), FLAT, deep=True)
add('Columns behind each other, view without angles', bars([A, B], 'standard', deep=True), FLAT, deep=True)
add('Columns with a table', bars([A, B]), axes=g.axes() + TABLE)
add('Columns with a table, perspective', bars([A, B]), turned(), axes=g.axes() + TABLE)
add('Columns with a table, view without angles', bars([A, B]), FLAT, axes=g.axes() + TABLE)

# 91-104: axes that cross elsewhere, stored ends of the axes, dates


def change(xml, axis, old, new):
    parts = xml.split('<c:valAx>')
    index = 1 if axis == 'value' else 0
    assert old in parts[index]
    parts[index] = parts[index].replace(old, new, 1)
    return '<c:valAx>'.join(parts)


def crossing(axes, at):
    return change(axes, 'value', '<c:crosses val="autoZero"/>', at)


def reversed_names(axes):
    return change(axes, 'category', 'orientation val="minMax"', 'orientation val="maxMin"')


def labelled(axes, position):
    return change(axes, 'value', 'tickLblPos val="nextTo"', 'tickLblPos val="%s"' % position)


def limited(axes, axis, low, high):
    return change(axes, axis, '<c:orientation val="minMax"/>', '<c:orientation val="minMax"/><c:max val="%s"/><c:min val="%s"/>' % (high, low))


def date_axes():
    category, value = g.axes().split('<c:valAx>')
    category = (category.replace('catAx', 'dateAx').replace('<c:auto val="1"/><c:lblAlgn val="ctr"/>', '<c:auto val="0"/>')
                .replace('<c:noMultiLvlLbl val="0"/>', '<c:baseTimeUnit val="days"/>').replace('formatCode="General" sourceLinked="1"', 'formatCode="d" sourceLinked="0"'))
    return category + '<c:valAx>' + value


def dated(group, days):
    return re.sub('<c:cat>.*?</c:cat>', '<c:cat><c:numRef><c:f>Sheet1!$A$2:$A$5</c:f><c:numCache>%s</c:numCache></c:numRef></c:cat>' % g.num_cache(days), group)


AT_FOUR = change(g.axes(), 'category', '<c:crosses val="autoZero"/>', '<c:crossesAt val="4"/>')
NO_FILL = '<c:bandFmts><c:bandFmt><c:idx val="1"/><c:spPr><a:noFill/></c:spPr></c:bandFmt></c:bandFmts>'
add('Bars, value axis at the maximum', bars([A, B], direction='bar'), axes=crossing(BAR, '<c:crosses val="max"/>'))
add('Bars, reversed names', bars([A, B], direction='bar'), axes=reversed_names(BAR))
add('Bars, value axis at the third name', bars([A, B], direction='bar'), axes=crossing(BAR, '<c:crossesAt val="3"/>'))
add('Bars, reversed names and high labels', bars([A, B], direction='bar'), axes=labelled(reversed_names(BAR), 'high'))
add('Columns, value axis at the third name', bars([A, B]), turned(), axes=crossing(g.axes(), '<c:crossesAt val="3"/>'))
add('Areas from 4', areas([A, B]), turned(), axes=AT_FOUR, deep=True)
add('Stacked areas from 4', areas([A, B], 'stacked', False), axes=AT_FOUR)
add('Stacked lines', lines([A, B, C]).replace('grouping val="standard"', 'grouping val="stacked"'), deep=True)
add('Surface, band without fill', surface(GRID, NAMES).replace('<c:bandFmts/>', NO_FILL), turned(), deep=True, legend=True)
add('Surface from 2 to 6', surface(GRID, NAMES), turned(), axes=limited(g.axes(), 'value', 2, 6), deep=True, legend=True)
add('Lines, first seven days', dated(lines([A, B]), [45292, 45293, 45296, 45301]), turned(), axes=limited(date_axes(), 'category', 45292, 45298), deep=True)
add('Surface, unsorted dates', dated(surface([A, B, C], NAMES), [45301, 45292, 45296, 45293]), turned(), axes=date_axes(), deep=True)
# The flat charts follow the same rules.
for name, group, axes in (('Flat area from 4', areas([A], deep=False).replace('area3DChart', 'areaChart'), AT_FOUR),
                          ('Flat columns, reversed names and low labels', bars([A, B]).replace('bar3DChart', 'barChart').replace('<c:shape val="box"/>', ''), labelled(reversed_names(g.axes()), 'low'))):
    g.SLIDES.append((name, g.chart_xml(name, group.replace('<c:axId val="0"/>', ''), axes, legend=False), None, None))

g.build_presentation(HERE / 'three-d.pptx')
print(len(g.SLIDES))
