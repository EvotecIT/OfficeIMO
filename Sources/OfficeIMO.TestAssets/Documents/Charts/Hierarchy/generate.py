"""Reproduce the treemap and sunburst charts using the writer of the Waterfall fixtures."""
import importlib.util
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('waterfall', HERE.parent / 'Waterfall' / 'generate.py')
w = importlib.util.module_from_spec(spec)
spec.loader.exec_module(w)
g = w.g

# Names from the outermost to the innermost, then the value.
FLAT = [('Rent', 50), ('Food', 30), ('Travel', 12), ('Books', 6), ('Other', 2)]
TWO = [('North', 'Tea', 40), ('North', 'Milk', 25), ('North', 'Bread', 10), ('South', 'Tea', 30), ('South', 'Rice', 22),
       ('West', 'Milk', 14), ('West', 'Eggs', 9), ('East', 'Bread', 7)]
THREE = [('Food', 'Fresh', 'Apples', 22), ('Food', 'Fresh', 'Pears', 12), ('Food', 'Dry', 'Rice', 18), ('Food', 'Dry', 'Beans', 9),
         ('Tools', 'Hand', 'Saws', 26), ('Tools', 'Hand', 'Files', 8), ('Tools', 'Power', 'Drills', 31),
         ('Paper', 'Home', 'Cards', 11), ('Paper', 'Office', 'Forms', 16), ('Paper', 'Office', 'Labels', 5)]
UNEVEN = [('Food', 'Fresh', 'Apples', 22), ('Food', 'Fresh', 'Pears', 12), ('Food', 'Dry', None, 18), ('Tools', None, None, 26), ('Paper', 'Home', 'Cards', 11)]
BLANK = [('Food', 'Fresh', 'Apples', 22), (None, None, 'Pears', 12), (None, 'Dry', 'Rice', 18), ('Tools', 'Hand', 'Saws', 26), (None, None, 'Files', 8)]
SPLIT = [('North', 'Tea', 40), ('South', 'Tea', 30), ('North', 'Milk', 25), ('South', 'Rice', 22), ('North', 'Tea', 10)]
ODD = [('North', 'Tea', 40), ('North', 'Milk', 0), ('North', 'Bread', None), ('South', 'Tea', -30), ('South', 'Rice', 22), ('West', 'Eggs', -5)]
WIDE = [('Branch %d' % (i + 1), 'Leaf %d' % (j + 1), 30 - 3 * i - 4 * j) for i in range(8) for j in range(2)]
MANY = [('Region %d' % (i // 8 + 1), 'Item %d' % (i + 1), round(400 / (i % 8 + 1) ** 1.3 / (i // 8 + 1), 1)) for i in range(32)]
LONG = [('Quarterly result of the northern region', 'Household and garden equipment', 40), ('Quarterly result of the northern region', 'Refrigerated goods', 25),
        ('Services', 'Installation and maintenance of equipment', 14), ('Services', 'Advice', 9)]

SAME = [('North', 'Tea', 40), ('North', 'Tea', 10), ('South', 'Rice', 20), ('South', 'Rice', 5), ('West', 'Eggs', 15)]
TIES = [('Aa', 'Kk', 10), ('Aa', 'Ll', 10), ('Bb', 'Mm', 20), ('Cc', 'Nn', 10), ('Cc', 'Oo', 5), ('Cc', 'Pp', 5), ('Dd', 'Qq', 5)]


def data(index, rows, number_format='General'):
    depth = len(rows[0]) - 1
    last, letter = len(rows) + 1, 'ABCDEFG'[depth + index]
    levels = ''.join('<cx:lvl ptCount="%d">%s</cx:lvl>' % (len(rows), ''.join(
        '<cx:pt idx="%d">%s</cx:pt>' % (i, row[level]) for i, row in enumerate(rows) if row[level] is not None)) for level in reversed(range(depth)))
    values = ''.join('<cx:pt idx="%d">%s</cx:pt>' % (i, row[-1]) for i, row in enumerate(rows) if row[-1] is not None)
    return ('<cx:data id="%d"><cx:strDim type="cat"><cx:f>Sheet1!$A$2:$%s$%d</cx:f>%s</cx:strDim><cx:numDim type="size"><cx:f>Sheet1!$%s$2:$%s$%d</cx:f>'
            '<cx:lvl ptCount="%d" formatCode="%s">%s</cx:lvl></cx:numDim></cx:data>'
            % (index, 'ABCDEFG'[depth - 1], last, levels, letter, letter, last, len(rows), number_format, values))


def cells(chart):
    """The cells that the formulas of a chart refer to."""
    found = {}
    for last, levels in re.findall(r'<cx:f>Sheet1!\$A\$2:\$([A-G])\$\d+</cx:f>(.*?)</cx:strDim>', chart):
        for level, points in enumerate(re.findall('<cx:lvl[^>]*>(.*?)</cx:lvl>', levels)):
            for index, value in re.findall(r'<cx:pt idx="(\d+)">(.*?)</cx:pt>', points):
                found[(int(index) + 2, chr(ord(last) - level))] = ('str', value)
    for column, points in re.findall(r'<cx:numDim type="size"><cx:f>Sheet1!\$([A-G])\$2:.*?</cx:f><cx:lvl[^>]*>(.*?)</cx:lvl>', chart):
        for index, value in re.findall(r'<cx:pt idx="(\d+)">(.*?)</cx:pt>', points):
            found[(int(index) + 2, column)] = ('num', value)
    for column, name in re.findall(r'<cx:f>Sheet1!\$([A-G])\$1</cx:f><cx:v>(.*?)</cx:v>', chart):
        found[(1, column)] = ('str', name)
    return found


def labels(position=None, shown=(0, 1, 0), extra=''):
    return w.labels(position, extra, shown)


def add(kind, name, rows=THREE, before=None, parent='overlapping', legend=None, number_format='General', title='Chart title', style=None, second=None, frame=None, colors=None, plot_look='', area=''):
    before = labels('inEnd' if kind == 'treemap' else 'ctr') if before is None else before
    layout = '<cx:layoutPr><cx:parentLabelLayout val="%s"/></cx:layoutPr>' % parent if kind == 'treemap' and parent else ''
    depth = len(rows[0]) - 1
    plot = ''.join('<cx:series layoutId="%s" uniqueId="{00000000-0000-4000-8000-00000000000%d}"><cx:tx><cx:txData><cx:f>Sheet1!$%s$1</cx:f><cx:v>Series %d</cx:v></cx:txData></cx:tx>'
                   '%s<cx:dataId val="%d"/>%s</cx:series>' % (kind, i, 'ABCDEFG'[depth + i], i + 1, before, i, layout) for i in range(2 if second else 1))
    chart = g.XML_HEADER + (
        '<cx:chartSpace xmlns:a="%s" xmlns:r="%s" xmlns:cx="%s"><cx:chartData><cx:externalData r:id="rId3" cx:autoUpdate="0"/>%s%s</cx:chartData><cx:chart>%s'
        '<cx:plotArea><cx:plotAreaRegion>%s%s</cx:plotAreaRegion></cx:plotArea>%s</cx:chart>%s</cx:chartSpace>' % (
            g.NS_A, g.NS_R, w.CX, data(0, rows, number_format), data(1, second, number_format) if second else '',
            '<cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>%s</cx:v></cx:txData></cx:tx></cx:title>' % title if title else '',
            '<cx:plotSurface>%s</cx:plotSurface>' % plot_look if plot_look else '', plot, '<cx:legend pos="%s" align="ctr" overlay="0"/>' % legend if legend else '', area))
    g.SLIDES.append((kind.capitalize() + ': ' + name, chart, style or w.STYLE, colors or w.COLORS))
    if frame:
        FRAMES[len(g.SLIDES)] = '<a:off x="914400" y="800100"/><a:ext cx="%d" cy="%d"/>' % tuple(int(size * 12700) for size in frame)


FRAMES = {}


VARIED = w.COLORS.replace('<cs:variation/>', '<cs:variation/>' + ''.join('<cs:variation>%s</cs:variation>' % ''.join(
    '<a:%s val="%d"/>' % part for part in parts) for parts in (
        [('lumMod', 60000)], [('lumMod', 80000), ('lumOff', 20000)], [('lumMod', 80000)], [('lumMod', 60000), ('lumOff', 40000)],
        [('lumMod', 50000)], [('lumMod', 70000), ('lumOff', 30000)], [('lumMod', 70000)], [('lumMod', 50000), ('lumOff', 50000)])))


def styled(outline, text):
    """The chart style with another outline of data points and another colour of data labels."""
    def rule(match):
        content = re.sub('<cs:fontRef idx="minor">.*?</cs:fontRef>', '<cs:fontRef idx="minor">%s</cs:fontRef>' % text, match[0], flags=re.S)
        if match[1] == 'dataPoint':
            content = re.sub('<cs:spPr>.*?</cs:spPr>', '', content, flags=re.S).replace('</cs:dataPoint>',
                '<cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>%s</cs:spPr></cs:dataPoint>' % outline)
        return content
    return re.sub(r'<cs:(dataPoint|dataLabel)(?: [^>]*)?>.*?</cs:\1>', rule, w.STYLE, flags=re.S)


def points(*colors):
    return ''.join('<cx:dataPt idx="%d">%s</cx:dataPt>' % (i, w.fill(color)) for i, color in colors)


def charts():
    for kind in ('treemap', 'sunburst'):
        place = 'inEnd' if kind == 'treemap' else 'ctr'
        add(kind, 'one level', FLAT)
        add(kind, 'two levels', TWO)
        add(kind, 'three levels', THREE)
        if kind == 'treemap':
            add(kind, 'two levels, banner', TWO, parent='banner')
            add(kind, 'three levels, banner', THREE, parent='banner')
            add(kind, 'two levels, no parent labels', TWO, parent='none')
            add(kind, 'three levels, no parent labels', THREE, parent='none')
            add(kind, 'no layout', TWO, parent=None)
        add(kind, 'no labels, no title', THREE, before='', title=None)
        add(kind, 'values in labels', TWO, before=labels(place, (0, 1, 1)))
        add(kind, 'only values, with a format', TWO, before=labels(place, (0, 0, 1), '<cx:numFmt formatCode="$#,##0.0" sourceLinked="0"/>'))
        add(kind, 'series names, separator', TWO, before=labels(place, (1, 1, 1)).replace('</cx:dataLabels>', '<cx:separator>; </cx:separator></cx:dataLabels>'))
        add(kind, 'large red labels', TWO, before=labels(place, (0, 1, 0), w.text(16)))
        add(kind, 'legend at the top', TWO, legend='t')
        add(kind, 'legend at the right', THREE, legend='r')
        add(kind, 'fills of points 0 to 3', THREE, before=points((0, 'C00000'), (1, '00B050'), (2, 'FFC000'), (3, '7030A0')) + labels(place))
        add(kind, 'fills of points 4 to 7', THREE, before=points((4, 'C00000'), (5, '00B050'), (6, 'FFC000'), (7, '7030A0')) + labels(place))
        add(kind, 'fill of the series', TWO, before=w.fill('7030A0') + labels(place))
        add(kind, 'outline of the series', TWO, before=w.line('000000', 2) + labels(place))
        add(kind, 'hidden label', TWO, before=labels(place).replace('</cx:dataLabels>', '<cx:dataLabelHidden idx="1"/><cx:dataLabelHidden idx="5"/></cx:dataLabels>'))
        add(kind, 'uneven levels', UNEVEN)
        add(kind, 'blank cells', BLANK)
        add(kind, 'names that return', SPLIT)
        add(kind, 'zero, missing and negative values', ODD)
        add(kind, 'eight branches', WIDE, legend='r')
        add(kind, 'many leaves', MANY)
        add(kind, 'long names', LONG)
        add(kind, 'one value', [('Only', 5)])
        add(kind, 'equal values', [('Name %d' % (i + 1), 10) for i in range(7)])
        add(kind, 'rising values', [('Name %d' % (i + 1), 3 + 2 * i) for i in range(12)])
        add(kind, 'tall frame', TWO, frame=(240, 340))
        add(kind, 'wide and low frame', TWO, frame=(620, 160))
        add(kind, 'small frame', TWO, frame=(120, 90))
        add(kind, 'outline and light text from the style', THREE, style=styled('<a:ln w="19050"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln>', '<a:schemeClr val="lt1"/>'))
        add(kind, 'red text from the style', TWO, style=styled('', '<a:srgbClr val="FF0000"/>'))
        add(kind, 'fourteen names, varied colours', [('Name %d' % (i + 1), 40 - 2 * i) for i in range(14)], colors=VARIED, legend='r')
        add(kind, 'fills with zero and missing values', ODD, before=points(*enumerate(['C00000', '00B050', 'FFC000', '7030A0', '404040', '00FFFF', 'FF00FF', 'FFFF00', '808000'])) + labels(place))
        add(kind, 'equal rows', SAME, before=points((2, 'C00000'), (4, '00B050')) + labels(place, (0, 1, 1)))
        add(kind, 'ties', TIES)
        add(kind, 'labels without a place', TWO, before=labels(None))
        add(kind, 'labels at another place', TWO, before=labels('ctr' if kind == 'treemap' else 'inEnd'))
        add(kind, 'single labels', TWO, before=labels(place).replace('</cx:dataLabels>', ''.join(
            '<cx:dataLabel idx="%d" pos="%s">%s<cx:visibility seriesName="0" categoryName="1" value="1"/></cx:dataLabel>' % (i, place, w.text(14)) for i in (0, 2)) + '</cx:dataLabels>'))
        add(kind, 'labels with a box', TWO, before=labels(place, extra='<cx:spPr><a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln></cx:spPr>'))
        add(kind, 'plot and chart area', TWO, plot_look=w.fill('FFF2CC'), area=w.fill('E2EFDA'), legend='b')
        add(kind, 'nothing above zero', [('Aa', 0), ('Bb', -3), ('Cc', None)])
        if kind == 'treemap':
            add(kind, 'many leaves, banner', MANY, parent='banner')
            add(kind, 'long names, banner', LONG, parent='banner')
            add(kind, 'uneven levels, banner', UNEVEN, parent='banner')
            add(kind, 'one level, banner', FLAT, parent='banner')
            add(kind, 'large labels, banner', TWO, parent='banner', before=labels(place, extra=w.text(16)))
            add(kind, 'small frame, banner', TWO, parent='banner', frame=(120, 90))
            add(kind, 'eight branches, small frame', WIDE, frame=(240, 150))
            add(kind, 'eight branches, small frame, banner', WIDE, parent='banner', frame=(240, 150))
        add(kind, 'two series', TWO, second=[row[:-1] + (row[-1] / 2,) for row in reversed(TWO)])


if __name__ == '__main__':
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE
    w.STYLE = re.sub('sz="(1862|1197|1330)"', lambda size: 'sz="%d"' % (1400 if size[1] == '1862' else 900),
                     (HERE.parent / 'AutomaticColors' / 'chart-style-201.xml').read_text())
    waterfall_frame, numbers = w.frame, iter(range(1, 1000))
    w.frame = lambda: waterfall_frame(*[FRAMES[number]] if (number := next(numbers)) in FRAMES else [])
    w.cells = cells
    w.patch()
    g.SLIDES = []
    charts()
    g.build_presentation(folder / 'hierarchy-charts.pptx')
    for number, slide in enumerate(g.SLIDES, 1):
        print(number, slide[0])
