"""Writes the chart fill fixture with the package writer of the automatic colour fixtures."""
import importlib.util
import struct
import zlib
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('automatic_colors', HERE.parent / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)
g.SLIDES = []

IDS = '<c:axId val="5001"/><c:axId val="5002"/>'
FRONT, BACK = '156082', 'FFD966'
PATTERNS = ('pct5 pct10 pct20 pct25 pct30 pct40 pct50 pct60 pct70 pct75 pct80 pct90 horz vert ltHorz ltVert dkHorz dkVert '
            'narHorz narVert dashHorz dashVert cross dnDiag upDiag ltDnDiag ltUpDiag dkDnDiag dkUpDiag wdDnDiag wdUpDiag '
            'dashDnDiag dashUpDiag diagCross smCheck lgCheck smGrid lgGrid dotGrid smConfetti lgConfetti horzBrick diagBrick '
            'solidDmnd openDmnd dotDmnd plaid sphere weave divot shingle wave trellis zigZag').split()


def picture():
    """A 48 by 32 pixel picture at 96 dpi with a colour in each quarter and a white dot, so that its size and turn show."""
    colors = [(192, 0, 0), (0, 112, 192), (0, 128, 0), (255, 192, 0)]
    rows = b''
    for y in range(32):
        rows += b'\0' + b''.join(bytes((255, 255, 255) if (x - 8) ** 2 + (y - 8) ** 2 < 20 else colors[(y >= 16) * 2 + (x >= 24)])
                                 for x in range(48))

    def chunk(kind, data):
        return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))

    return (b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', 48, 32, 8, 2, 0, 0, 0)) +
            chunk(b'pHYs', struct.pack('>IIB', 3780, 3780, 1)) + chunk(b'IDAT', zlib.compress(rows, 9)) + chunk(b'IEND', b''))


def solid(color):
    return '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % color


LINE = '<a:ln w="9525">' + solid('404040') + '</a:ln>'


def pattern(name):
    return ('<a:pattFill prst="%s"><a:fgClr><a:srgbClr val="%s"/></a:fgClr><a:bgClr><a:srgbClr val="%s"/></a:bgClr></a:pattFill>'
            % (name, FRONT, BACK))


STOPS = ('<a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="50000"><a:srgbClr val="E97132"/></a:gs>'
         '<a:gs pos="100000"><a:srgbClr val="0E2841"/></a:gs></a:gsLst>')


def path_gradient(path, focus='', tile=''):
    return ('<a:gradFill flip="none" rotWithShape="1">%s<a:path path="%s"><a:fillToRect%s/></a:path><a:tileRect%s/></a:gradFill>'
            % (STOPS, path, focus, tile))


def linear(angle):
    return '<a:gradFill rotWithShape="1">%s<a:lin ang="%d" scaled="0"/></a:gradFill>' % (STOPS, angle * 60000)


CENTER = ' l="50000" t="50000" r="50000" b="50000"'
# The focus and the tile rectangle that Office stores for its five directions.
DIRECTIONS = [(' r="100000" b="100000"', ' l="-100000" t="-100000"'), (' l="100000" b="100000"', ' t="-100000" r="-100000"'), (CENTER, ''),
              (' t="100000" r="100000"', ' l="-100000" b="-100000"'), (' l="100000" t="100000"', ' r="-100000" b="-100000"')]
STRETCH = '<a:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'
TILE = '<a:blipFill><a:blip r:embed="rId9"/><a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/></a:blipFill>'


def paint(fill, line=LINE):
    return '<c:spPr>%s%s</c:spPr>' % (fill, line)


def options(kind, unit=None):
    return '<c:pictureOptions><c:pictureFormat val="%s"/>%s</c:pictureOptions>' % (
        kind, '<c:pictureStackUnit val="%s"/>' % unit if unit else '')


def point(index, fill, inverted=0, after=''):
    return '<c:dPt><c:idx val="%d"/><c:invertIfNegative val="%d"/><c:bubble3D val="0"/>%s%s</c:dPt>' % (index, inverted, paint(fill), after)


def bars(sets, names, extras, direction='col', gap=40, overlap=None):
    body = ''.join(g.series(i, v, names, extra=extras[i]) for i, v in enumerate(sets))
    return ('<c:barChart><c:barDir val="%s"/><c:grouping val="clustered"/><c:varyColors val="0"/>%s<c:gapWidth val="%d"/>%s%s</c:barChart>'
            % (direction, body, gap, '<c:overlap val="%d"/>' % overlap if overlap else '', IDS))


def add(title, group, axes=None, legend=False, plot='', frame=''):
    chart = g.chart_xml(title, group, (g.axes() if axes is None else axes) + (paint(plot) if plot else ''), legend=legend)
    if frame:
        chart = chart.replace('</c:chartSpace>', paint(frame) + '</c:chartSpace>')
    g.SLIDES.append((title, chart, None, None))


for start in range(0, len(PATTERNS), 9):
    names = PATTERNS[start:start + 9]
    add('Patterns %d' % (start // 9 + 1), bars([[4] * len(names)], names,
        ['<c:invertIfNegative val="0"/>' + ''.join(point(i, pattern(name)) for i, name in enumerate(names))]))

PLACES = ['Top left', 'Top right', 'Center', 'Bottom left', 'Bottom right']
for path in ('circle', 'rect', 'shape'):
    add('Path gradient ' + path, bars([[4, 2, 4, 2, 4]], PLACES, ['<c:invertIfNegative val="0"/>' + ''.join(
        point(i, path_gradient(path, *direction)) for i, direction in enumerate(DIRECTIONS))]))
add('Path gradient without tile rectangle', bars([[4, 2, 4, 2, 4]], PLACES, ['<c:invertIfNegative val="0"/>' + ''.join(
    point(i, path_gradient('circle' if i % 2 else 'rect', direction[0])) for i, direction in enumerate(DIRECTIONS))]))
SLICES = ['Circle', 'Rect', 'Shape', 'Pattern', 'Picture', 'Linear']
SLICE_FILLS = [path_gradient('circle', CENTER), path_gradient('rect', CENTER), path_gradient('shape', CENTER), pattern('lgCheck'), STRETCH, linear(90)]
SLICE_POINTS = ''.join(point(i, fill).replace('<c:invertIfNegative val="0"/>', '') for i, fill in enumerate(SLICE_FILLS))
add('Pie fills', '<c:pieChart><c:varyColors val="1"/>%s<c:firstSliceAng val="0"/></c:pieChart>'
    % g.series(0, [3, 3, 3, 3, 3, 3], SLICES, extra=SLICE_POINTS), '', legend=True)
add('Doughnut fills', '<c:doughnutChart><c:varyColors val="1"/>%s<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>'
    % g.series(0, [3, 3, 3, 3, 3, 3], SLICES, extra=SLICE_POINTS), '', legend=True)
AREAS = [('Circle area', path_gradient('circle', CENTER)), ('Shape area', path_gradient('shape', CENTER)), ('Pattern area', pattern('dkUpDiag')), ('Picture area', STRETCH)]
for name, fill in AREAS:
    add(name, '<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>%s%s</c:areaChart>'
        % (g.series(0, [2, 5, 3, 6], g.CATEGORIES, extra=paint(fill)), IDS), legend=True)


def markers(fills, symbols, size):
    body = ''
    for i, (fill, symbol) in enumerate(zip(fills, symbols)):
        mark = '<c:marker><c:symbol val="%s"/><c:size val="%d"/>%s</c:marker>' % (symbol, size, paint(fill))
        body += g.series(i, [i + 1.5, i + 1, i + 1.75], ['A', 'B', 'C'], extra='<c:spPr><a:ln w="12700">' + solid('808080') + '</a:ln></c:spPr>' + mark).replace(
            '</c:ser>', '<c:smooth val="0"/></c:ser>')
    return '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>%s<c:marker val="1"/>%s</c:lineChart>' % (body, IDS)


SYMBOLS = ['square', 'circle', 'diamond', 'triangle']
add('Gradient markers', markers([linear(90), path_gradient('circle', CENTER), path_gradient('rect', CENTER), path_gradient('shape', CENTER)], SYMBOLS, 32), legend=True)
add('Linear gradient markers', markers([linear(0), linear(45), linear(90), linear(45)], SYMBOLS, 32), legend=True)
add('Pattern and picture markers', markers([pattern('lgCheck'), pattern('dkHorz'), STRETCH, STRETCH], ['square', 'circle', 'diamond', 'picture'], 32), legend=True)
add('Small markers', markers([linear(90), path_gradient('circle', CENTER), pattern('dkVert'), STRETCH], ['square', 'circle', 'diamond', 'picture'], 9), legend=True)

add('Picture columns', bars([[3, 5], [4, 2.5], [2.25, 4.5], [5, 3]], ['A', 'B'], [
    paint(STRETCH) + '<c:invertIfNegative val="0"/>' + options('stretch'), paint(STRETCH) + '<c:invertIfNegative val="0"/>' + options('stack'),
    paint(STRETCH) + '<c:invertIfNegative val="0"/>' + options('stackScale', 1), paint(TILE) + '<c:invertIfNegative val="0"/>'], gap=60), legend=True)
add('Picture bars', bars([[3, 5], [4, 2.5], [2.25, 4.5], [5, 3]], ['A', 'B'], [
    paint(STRETCH) + '<c:invertIfNegative val="0"/>' + options('stretch'), paint(STRETCH) + '<c:invertIfNegative val="0"/>' + options('stack'),
    paint(STRETCH) + '<c:invertIfNegative val="0"/>' + options('stackScale', 1), paint(TILE) + '<c:invertIfNegative val="0"/>'], 'bar', gap=60), g.axes('l', 'b'), legend=True)

PICTURES = [paint(STRETCH) + '<c:invertIfNegative val="0"/>' + options('stack'), paint(STRETCH) + '<c:invertIfNegative val="0"/>' + options('stackScale', 1),
            paint(TILE) + '<c:invertIfNegative val="0"/>']
add('Negative picture columns', bars([[2.25, -2.25]] * 3, ['A', 'B'], PICTURES, gap=60))
add('Negative picture bars', bars([[2.25, -2.25]] * 3, ['A', 'B'], PICTURES, 'bar', gap=60), g.axes('l', 'b'))

NEGATIVE = [3, -4]
INVERTED = [pattern('lgCheck'), pattern('ltUpDiag'), linear(90), linear(0), path_gradient('circle', CENTER), STRETCH]
add('Inverted fills', bars([NEGATIVE] * 6, ['A', 'B'], [paint(fill) + '<c:invertIfNegative val="1"/>' for fill in INVERTED]), legend=True)
add('Fills that are not inverted', bars([NEGATIVE] * 6, ['A', 'B'], [paint(fill) + '<c:invertIfNegative val="0"/>' for fill in INVERTED]), legend=True)
add('Inverted bars', bars([NEGATIVE] * 6, ['A', 'B'], [paint(fill) + '<c:invertIfNegative val="1"/>' for fill in INVERTED], 'bar'), g.axes('l', 'b'), legend=True)

BUBBLES = ''.join(g.series(i, [i + 2, i + 1], None, scatter=True, extra=paint(fill) + '<c:invertIfNegative val="0"/>').replace(
    '</c:ser>', '<c:bubbleSize><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>4</c:v></c:pt>'
    '<c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:bubbleSize><c:bubble3D val="0"/></c:ser>')
    for i, fill in enumerate([path_gradient('circle', CENTER), pattern('wave'), STRETCH]))
add('Bubble fills', '<c:bubbleChart><c:varyColors val="0"/>%s<c:bubbleScale val="100"/><c:showNegBubbles val="0"/>%s</c:bubbleChart>' % (BUBBLES, IDS),
    g.axes(scatter=True), legend=True)

PLAIN = bars([[3, 5]], ['A', 'B'], [paint(solid(FRONT)) + '<c:invertIfNegative val="0"/>'], gap=200)
add('Pattern frame', PLAIN, plot=pattern('ltHorz'), frame=pattern('smGrid'))
add('Path gradient frame', PLAIN, plot=path_gradient('circle', CENTER), frame=path_gradient('rect', DIRECTIONS[0][0], DIRECTIONS[0][1]))
add('Picture frame', PLAIN, plot=STRETCH, frame=TILE)

add('Centered frame', PLAIN, plot=path_gradient('rect', CENTER), frame=path_gradient('circle', CENTER))
add('Corner frame', PLAIN, plot=path_gradient('circle', DIRECTIONS[4][0], DIRECTIONS[4][1]), frame=path_gradient('rect', DIRECTIONS[0][0]))
WEDGES = ''.join(point(i, path_gradient('shape', CENTER)).replace('<c:invertIfNegative val="0"/>', '') for i in range(4))
add('Shape gradient slices', '<c:pieChart><c:varyColors val="1"/>%s<c:firstSliceAng val="0"/></c:pieChart>'
    % g.series(0, [2, 9, 4, 21], ['Narrow', 'Quarter', 'Small', 'Wide'], extra=WEDGES), '')

IMAGE = picture()


def add_picture(package, folder, number, style, colors, overrides):
    if number == 1:
        info = g.zipfile.ZipInfo(folder.split('/')[0] + '/media/image1.png', g.STAMP)
        package.writestr(info, IMAGE)
    if 'r:embed="rId9"' in g.SLIDES[number - 1][1]:
        g.write(package, '%s/_rels/chart%d.xml.rels' % (folder, number), g.relationships([('rId9', g.REL + '/image', '../media/image1.png')]))


types = g.content_types
g.content_types = lambda overrides: types(overrides).replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default ', 1)
g.add_chart_style_parts = add_picture

if __name__ == '__main__':
    g.build_document(str(HERE / 'fills.docx'))
