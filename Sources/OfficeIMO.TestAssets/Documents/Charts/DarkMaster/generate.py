"""Reproduce the charts on a dark slide master using the chart package writer of the AutomaticColors fixtures."""
import importlib.util
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('automatic_colors', HERE.parent / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)
g.SLIDES = []

# Four colours that are easy to tell apart, and a master that swaps text and background as dark designs do.
for slot, color in (('dk1', '203864'), ('lt1', 'FFE699'), ('dk2', 'C00000'), ('lt2', '00B050')):
    g.THEME = re.sub('<a:%s>.*?</a:%s>' % (slot, slot), '<a:%s><a:srgbClr val="%s"/></a:%s>' % (slot, color, slot), g.THEME)
plain_write = g.write


def write(package, name, text):
    if name.endswith('slideMaster1.xml'):
        text = text.replace('bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"', 'bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2"')
    plain_write(package, name, text)


g.write = write
LIGHT_MAP = ('<c:clrMapOvr bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" '
             'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>')


def fill(name):
    return '<a:solidFill><a:schemeClr val="%s"/></a:solidFill>' % name


def line(points, name):
    return '<a:ln w="%d">%s</a:ln>' % (points * 12700, fill(name))


def shape(content):
    return '<c:spPr>%s</c:spPr>' % content


def point(index, content):
    return '<c:dPt><c:idx val="%d"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/>%s</c:dPt>' % (index, shape(content))


def series(group, content, more=''):
    return group.replace('</c:tx>', '</c:tx>' + shape(content), 1).replace('<c:cat>', more + '<c:cat>', 1)


def add(name, group, axes=None, own_map=False):
    chart = g.chart_xml(name, group, g.axes() if axes is None else axes, 2, False)
    if own_map:
        chart = chart.replace('<c:chart>', LIGHT_MAP + '<c:chart>', 1)
    g.SLIDES.append((name, chart, None, None))


ONE = g.bar_group('col', 1)
POINTS = ''.join(point(index, fill(name)) for index, name in enumerate(('tx1', 'bg1', 'tx2', 'bg2')))
LABELS = ('<c:dLbls><c:spPr>%s</c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="1">%s</a:defRPr></a:pPr>'
          '<a:endParaRPr lang="en-US"/></a:p></c:txPr><c:dLblPos val="ctr"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/>'
          '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>' % (fill('tx2'), fill('tx1')))
GRADIENT = ('<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="tx1"/></a:gs><a:gs pos="100000"><a:schemeClr val="tx2"/></a:gs></a:gsLst>'
            '<a:lin ang="5400000" scaled="0"/></a:gradFill>')
MARKER = '<c:marker><c:symbol val="square"/><c:size val="20"/>%s</c:marker>'

add('Points', series(ONE, fill('accent1'), POINTS))
add('Points of a chart with its own map', series(ONE, fill('accent1'), POINTS), own_map=True)
add('Series and outline', series(ONE, fill('tx1') + line(6, 'tx2')))
add('Gradient', series(ONE, GRADIENT))
add('Labels', series(ONE, fill('accent1'), LABELS))
add('Line and markers', g.line_group(1).replace('</c:tx>', '</c:tx>' + shape(line(6, 'tx1')) + MARKER % shape(fill('tx2')), 1))
add('Slices', series(g.pie_group(4), line(3, 'tx1'), ''.join(point(index, fill(name)).replace('<c:invertIfNegative val="0"/>', '')
                                                             for index, name in enumerate(('tx1', 'bg1', 'tx2', 'bg2')))), '')

if __name__ == '__main__':
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / 'dark-master.pptx'
    g.build_presentation(target)
    print(target.name, len(g.SLIDES))
