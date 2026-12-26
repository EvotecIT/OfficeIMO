"""Reproduce the bubble chart axis cohorts with the chart and series helpers of the BubbleLabels fixtures."""
import re
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
LABELS = HERE.parent / 'BubbleLabels' / 'generate.py'
source = LABELS.read_text()
# Only the helpers and the number formats; the label cohort itself is not built again.
helpers = {'__file__': str(LABELS), '__name__': 'bubble_labels'}
exec(compile(source.split('# What a label shows')[0] + next(line for line in source.splitlines() if line.startswith('FORMATS =')), str(LABELS), 'exec'), helpers)
g, numbers, series, bubbles, automatic, add = (helpers[name] for name in ('g', 'numbers', 'series', 'bubbles', 'automatic', 'add'))
FORMATS, X, Y, SIZES = (helpers[name] for name in ('FORMATS', 'X', 'Y', 'SIZES'))

ORDER = '<c:orientation val="minMax"/>'
REVERSED = '<c:orientation val="maxMin"/>'
LOG = '<c:logBase val="10"/>' + ORDER
DELETED = {'<c:delete val="0"/>': '<c:delete val="1"/>'}
CROSSES = '<c:crosses val="autoZero"/>'
LABEL_PLACE = '<c:tickLblPos val="nextTo"/>'
TICKS = '<c:majorTickMark val="none"/>'
BOTTOM = '<c:axPos val="b"/>'
NAMES = '<c:strRef><c:f>Sheet1!$A$2:$A$5</c:f><c:strCache>%s</c:strCache></c:strRef>' % g.str_cache(['One', 'Two', 'Three', 'Four'])
THREE = [1, 4, 9]


def chart(**options):
    return bubbles(series(0), **options)


def points(x, y, sizes, **options):
    return bubbles(series(0, '', numbers(x), numbers(y, column='B'), numbers(sizes, column='C')), **options)


def axes(x='', y='', x_end='', y_end='', x_changes=None, y_changes=None):
    """The scaling, the elements after crossBetween and the replaced elements of both axes."""
    plain = '<c:scaling><c:orientation val="minMax"/></c:scaling>'

    def one(text, scaling, end, changes):
        text = text.replace(plain, '<c:scaling>%s</c:scaling>' % scaling if scaling else plain)
        if end:
            text = re.sub('(<c:crossBetween val="[a-zA-Z]*"/>)', r'\1' + end, text)
        for old, new in (changes or {}).items():
            text = text.replace(old, new)
        return '<c:valAx>' + text

    first, second = automatic().split('<c:valAx>')[1:]
    return one(first, x, x_end, x_changes) + one(second, y, y_end, y_changes)


def low(value, scale=ORDER):
    return scale + '<c:min val="%s"/>' % value


def high(value, scale=ORDER):
    return scale + '<c:max val="%s"/>' % value


def between(first, last):
    return high(last) + '<c:min val="%s"/>' % first


def units(label=''):
    return '<c:dispUnits><c:builtInUnit val="thousands"/>%s</c:dispUnits>' % label


def varied(text):
    return text.replace('<c:varyColors val="0"/>', '<c:varyColors val="1"/>')


def unfilled(text):
    return re.sub('<c:spPr><a:solidFill>.*?</c:spPr>', '', text)


def inverted(text):
    return text.replace('<c:invertIfNegative val="0"/>', '<c:invertIfNegative val="1"/>')


def change_last(change):
    title, text, *rest = g.SLIDES[-1]
    g.SLIDES[-1] = (title, change(text), *rest)


def save(name):
    g.build_presentation(HERE / name)
    print(name, len(g.SLIDES))
    g.SLIDES.clear()


FIXED = axes(between(0, 10), between(0, 100))

# Automatic scales
for scale in (0, 10, 30, 50, 100, 150, 200, 300):
    add('Scale %d' % scale, chart(scale=scale))
for title, x, y, sizes in (
        ('One size', X, Y, [4, 4, 4, 4]), ('One bubble', [5], [50], [4]), ('Two bubbles', [1, 9], [10, 90], [1, 1]),
        ('Office default', [.7, 1.8, 2.6], [2.7, 3.2, .8], [10, 4, 8]),
        ('Small at the edges', [1, 5, 9], [10, 50, 90], [1, 100, 1]), ('Large at the edges', [1, 5, 9], [10, 50, 90], [100, 1, 100]),
        ('X far from zero', [100, 104, 108], [30, 60, 40], THREE), ('Y far from zero', X, [1000, 1010, 1020, 1030], SIZES)):
    add(title, points(x, y, sizes))
add('Both far, small', points([100, 104, 108], [1000, 1010, 1020], THREE, scale=10))
for title, x, y, sizes in (
        ('Negative X', [-4, 2, 6], [30, 60, 40], THREE), ('Negative Y', [2, 4, 6], [-30, 60, 40], THREE), ('All negative', [-2, -4, -6], [-30, -60, -40], THREE),
        ('Large values', [1000, 5000, 9000], [1e6, 3e6, 2e6], THREE), ('Fractions', [.1, .15, .3], [.01, .03, .02], THREE), ('X at zero', [0, 5, 10], [0, 50, 100], [4, 4, 4])):
    add(title, points(x, y, sizes))
add('Size as width', chart(represents='w'))
add('Two series', bubbles(series(0) + series(1, '', numbers([1, 3, 5, 12]), numbers([80, 20, 130, 50], column='D'), numbers([9, 2, 4, 25], column='E'))))
# Stored limits and units
add('X minimum', chart(), axes(low(1)))
add('X maximum', chart(), axes(high(9)))
add('Y minimum', chart(), axes('', low(20)))
add('Y maximum', chart(), axes('', high(80)))
add('All limits', chart(), FIXED)
add('Limits that cut bubbles', chart(), axes(between(3, 8), between(35, 70)))
add('Limits, bubbles outside', chart(), axes(between(3, 7), between(35, 65)))
add('Negative X minimum', chart(), axes(low(-2), low(-10)))
add('X major unit', chart(), axes(x_end='<c:majorUnit val="3"/>'))
add('Y major unit', chart(), axes(y_end='<c:majorUnit val="25"/>'))
add('Limits scale 300', chart(scale=300), FIXED)
# Gridlines and tick marks
PLAIN = g.axes(scatter=True)
add('Automatic gridlines', chart(), PLAIN)
add('Automatic gridlines both', chart(), PLAIN.replace(BOTTOM, BOTTOM + '<c:majorGridlines/>'))
add('No gridlines', chart(), PLAIN.replace('<c:majorGridlines/>', ''))
MINOR = '<c:majorGridlines/><c:minorGridlines/>'
ACROSS, UP = PLAIN.split('<c:valAx>')[1:]
add('Minor gridlines both', chart(), '<c:valAx>' + ACROSS.replace(BOTTOM, BOTTOM + MINOR) + '<c:valAx>' + UP.replace('<c:majorGridlines/>', MINOR))
add('Tick marks out', chart(), axes(x_changes={TICKS: '<c:majorTickMark val="out"/>'}, y_changes={TICKS: '<c:majorTickMark val="out"/>'}))
# Crossing, order and labels
for name in ('max', 'min'):
    add('Cross at ' + name, chart(), axes(x_changes={CROSSES: '<c:crosses val="%s"/>' % name}, y_changes={CROSSES: '<c:crosses val="%s"/>' % name}))
add('Cross at values', chart(), axes(x_changes={CROSSES: '<c:crossesAt val="40"/>'}, y_changes={CROSSES: '<c:crossesAt val="4"/>'}))
add('X reversed', chart(), axes(REVERSED))
add('Y reversed', chart(), axes('', REVERSED))
add('Both reversed', chart(), axes(REVERSED, REVERSED))
for place in ('low', 'high', 'none'):
    changes = {LABEL_PLACE: '<c:tickLblPos val="%s"/>' % place}
    add('Labels ' + place, points([-4, 2, 6], [-30, 60, 40], THREE), axes(x_changes=changes, y_changes=changes))
add('X deleted', chart(), axes(x_changes=DELETED))
add('Y deleted', chart(), axes(y_changes=DELETED))
add('Both deleted', chart(), axes(x_changes=DELETED, y_changes=DELETED))
thousands = points([2000, 4000, 6000, 8000], [3000, 6000, 4000, 7000], SIZES)
add('Units of Y', thousands, axes(y_end=units()))
add('Units of X and Y', thousands, axes(x_end=units(), y_end=units()))
add('Unit labels', thousands, axes(x_end=units('<c:dispUnitsLbl/>'), y_end=units('<c:dispUnitsLbl/>')))
add('Log X', points([2, 20, 200], [30, 60, 40], THREE), axes(LOG))
add('Log Y', points([2, 4, 6], [3, 60, 400], THREE), axes('', LOG))
# Colours by point
add('Vary colours', varied(chart()))
add('Vary colours with legend', varied(chart()), legend=True)
add('Vary colours, two series', varied(bubbles(series(0) + series(1, '', numbers([1, 3, 5, 7]), numbers([80, 20, 90, 50]), numbers([9, 2, 4, 25])))), legend=True)
add('Vary colours, no stored fill', varied(unfilled(chart())), legend=True)
add('No stored fill', unfilled(chart()))
# Missing, zero, negative and text values
for title, sizes, shown in (
        ('Missing size', [1, None, 9, 16], 0), ('Zero size', [1, 0, 9, 16], 0), ('Negative size', [1, -4, 9, 16], 0), ('Negative size shown', [1, -4, 9, 16], 1),
        ('Negative largest shown', [1, -16, 9, 4], 1), ('Negative largest hidden', [1, -16, 9, 4], 0), ('All negative shown', [-1, -4, -9, -16], 1), ('All zero', [0, 0, 0, 0], 0)):
    add(title, points(X, Y, sizes, negative=shown))
add('Negative size shown, no fill', unfilled(points(X, Y, [1, -4, 9, 16], negative=1)))
add('Missing Y', points(X, [30, None, 40, 70], SIZES))
add('Missing X', points([2, None, 6, 8], Y, SIZES))
add('Missing Y as zero', points(X, [30, None, 40, 70], SIZES))
add('X as text', bubbles(series(0, x=NAMES)))
add('No X', chart().replace('<c:xVal>%s</c:xVal>' % numbers(X), ''))
add('No sizes', chart().replace('<c:bubbleSize>%s</c:bubbleSize>' % numbers(SIZES, column='C'), ''))
for title, size in (('Hidden', 0), ('Negative', -4), ('Missing', None)):
    add(title + ' far point', points([2, 4, 6, 20], [30, 60, 40, 200], [4, 4, 4, size]))
add('Shorter sizes', points(X, Y, [1, 4]))
add('Percent Y', bubbles(series(0, '', FORMATS['x'], FORMATS['y'], FORMATS['size'])))
save('bubble-axes.pptx')

# Logarithmic axes, inverted colours, legends and lists of different lengths
for values in ([2, 20, 200], [3, 60, 400], [2, 3, 5], [2, 3, 9], [2, 5, 30], [2, 5, 900], [2, 50, 5000], [2, 50, 500000], [.02, .5, 20], [200, 300, 900], [.002, .01, .05]):
    add('Log ' + ' '.join(map(str, values)), points(values, [30, 60, 40], THREE), axes(LOG))
for scale in (0, 10, 30, 200, 300):
    add('Log scale %d' % scale, points([2, 20, 200], [30, 60, 40], THREE, scale=scale), axes(LOG))
add('Log base 2', points([2, 20, 200], [30, 60, 40], THREE), axes('<c:logBase val="2"/>' + ORDER))
add('Log sizes zero', points([2, 20, 200], [30, 60, 40], [0, 0, 0]), axes(LOG))
add('Log both', points([2, 20, 200], [3, 60, 400], THREE), axes(LOG, LOG))
add('Log minimum', points([20, 200, 900], [30, 60, 40], THREE), axes(low(10, LOG)))
add('Log maximum', points([2, 20, 200], [30, 60, 40], THREE), axes(high(1000, LOG)))
add('Invert, negative Y', inverted(points([2, 4, 6], [-30, 60, 40], THREE)))
add('Invert, negative size', inverted(points([2, 4, 6], [30, 60, 40], [1, -4, 9], negative=1)))
add('Invert, all', inverted(points([-2, 4, 6], [-30, 60, 40], THREE, negative=1)))
add('Vary text X', varied(unfilled(bubbles(series(0, x=NAMES)))), legend=True)
add('Vary missing', varied(unfilled(points(X, Y, [1, None, 9, 16]))), legend=True)
for place in 'rlt':
    add('Legend ' + place, chart(), FIXED, True)
    change_last(lambda text: text.replace('<c:legendPos val="b"/>', '<c:legendPos val="%s"/>' % place))
add('Shorter Y', points(X, [30, 60], SIZES))
add('Shorter X', points([2, 4], Y, SIZES))
save('bubble-log-axes.pptx')

# Charts of other sizes, in points
frames = []


def framed(size, title, group, chart_axes=None, legend=False, change=None):
    add(title, group, chart_axes, legend)
    if change:
        change_last(change)
    frames.append(size)


def untitled(text):
    return re.sub('<c:title>.*?</c:title><c:autoTitleDeleted val="0"/>', '<c:autoTitleDeleted val="1"/>', text, count=1, flags=re.S)


def placed(target, x, y, width, height):
    layout = ('<c:plotArea><c:layout><c:manualLayout>%s<c:xMode val="edge"/><c:yMode val="edge"/><c:x val="%g"/><c:y val="%g"/><c:w val="%g"/><c:h val="%g"/></c:manualLayout></c:layout>'
              % (target, x, y, width, height))
    return lambda text: text.replace('<c:plotArea><c:layout/>', layout)


INNER = '<c:layoutTarget val="inner"/>'
TITLED = FIXED.replace('<c:numFmt', '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Axis</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:numFmt')
for frame in ((700, 200), (700, 300), (700, 400), (700, 500), (500, 500), (300, 500), (200, 500), (150, 150), (400, 250)):
    framed(frame, 'Size %gx%g' % frame, chart(), FIXED)
    framed(frame, 'No title', chart(), FIXED, change=untitled)
for frame in ((600, 300), (300, 500)):
    framed(frame, 'Legend', chart(), FIXED, legend=True)
    framed(frame, 'Scale 300', chart(scale=300), FIXED)
    framed(frame, 'Scale 30', chart(scale=30), FIXED)
    framed(frame, 'Automatic', chart())
    framed(frame, 'Automatic 200', chart(scale=200))
    framed(frame, 'Automatic 300', chart(scale=300))
    framed(frame, 'No axes', chart(), axes(x_changes=DELETED, y_changes=DELETED))
    framed(frame, 'Outer half', chart(), FIXED, change=placed('', .1, .2, .5, .5))
    framed(frame, 'Inner half', chart(), FIXED, change=placed(INNER, .1, .2, .5, .5))
    framed(frame, 'Inner tall', chart(), FIXED, change=placed(INNER, .2, .2, .3, .7))
    framed(frame, 'Inner half automatic', chart(), change=placed(INNER, .1, .2, .5, .5))
    framed(frame, 'Axis titles', chart(), TITLED)
save('bubble-sizes.pptx')

path = HERE / 'bubble-sizes.pptx'
with zipfile.ZipFile(path) as package:
    parts = [(name, package.read(name)) for name in package.namelist()]
with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as package:
    for name, data in parts:
        slide = re.match(r'ppt/slides/slide(\d+)\.xml$', name)
        if slide:
            width, height = frames[int(slide[1]) - 1]
            data = data.decode().replace('<a:off x="914400" y="800100"/><a:ext cx="7315200" cy="4114800"/>',
                                         '<a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/>' % (width * 12700, height * 12700)).encode()
        package.writestr(name, data)
