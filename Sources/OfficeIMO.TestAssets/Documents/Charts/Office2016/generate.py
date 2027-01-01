"""Reproduce the funnel, histogram, Pareto and box charts using the writer of the Waterfall fixtures."""
import importlib.util
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('waterfall', HERE.parent / 'Waterfall' / 'generate.py')
w = importlib.util.module_from_spec(spec)
spec.loader.exec_module(w)
g = w.g

CX2 = 'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex'
STAGES = [('Visitors', 500), ('Leads', 420), ('Offers', 230), ('Orders', 120), ('Repeat', 45)]
MARKS = [52, 55, 58, 61, 61, 63, 64, 66, 67, 67, 68, 70, 71, 71, 72, 73, 74, 75, 75, 76, 78, 79, 81, 83, 84, 86, 88, 91, 95, 99]
CAUSES = [('Late', 30), ('Broken', 62), ('Wrong', 18), ('Lost', 9), ('Other', 5), ('Dirty', 41)]
TIMES = {'North': [12, 15, 17, 18, 20, 21, 23, 26, 48], 'South': [8, 9, 14, 15, 15, 19, 22, 24], 'West': [30, 31, 35, 36, 40, 44, 47, 52, 2]}


def points(values):
    return [(None, value) for value in values]


def groups(shift=0):
    return [(name, value + shift) for name, values in TIMES.items() for value in values]


def data(index, items, names=True, number_format='General'):
    text = w.data(index, items, number_format)
    return text if names else re.sub('<cx:strDim.*?</cx:strDim>', '', text)


def series(kind, index, before='', after='', name=None, axis=''):
    text = w.series(index, '%s<cx:dataId val="%d"/>%s%s' % (before, index, after, axis)).replace('"waterfall"', '"%s"' % kind)
    return text.replace('Series %d' % (index + 1), name) if name else text


def axes(gap, extra='', scaling='<cx:valScaling/>', value='<cx:majorGridlines/><cx:tickLabels/>', category='<cx:tickLabels/>'):
    return w.axes(gap, category, scaling, value) + extra


def add(name, content, plot, axis, legend=None, title='Chart title', style=None):
    chart = g.XML_HEADER + (
        '<cx:chartSpace xmlns:a="%s" xmlns:r="%s" xmlns:cx="%s"><cx:chartData><cx:externalData r:id="rId3" cx:autoUpdate="0"/>%s</cx:chartData><cx:chart>%s'
        '<cx:plotArea><cx:plotAreaRegion>%s</cx:plotAreaRegion>%s</cx:plotArea>%s</cx:chart></cx:chartSpace>' % (
            g.NS_A, g.NS_R, w.CX, content,
            '<cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>%s</cx:v></cx:txData></cx:tx></cx:title>' % title if title else '',
            plot, axis, '<cx:legend pos="%s" align="ctr" overlay="0"/>' % legend if legend else ''))
    g.SLIDES.append((name, chart, style or w.STYLE, w.COLORS))


def funnel(name, items=STAGES, before=None, gap='0.06', number_format='General', category='<cx:tickLabels/>', extra=None, **other):
    before = w.labels(None) if before is None else before
    axis = '<cx:axis id="0"><cx:catScaling gapWidth="%s"/>%s</cx:axis>' % (gap, category)
    add('Funnel: ' + name, data(0, items, number_format=number_format) + (data(1, extra) if extra else ''),
        series('funnel', 0, before) + (series('funnel', 1, before) if extra else ''), axis, **other)


def histogram(name, values=MARKS, binning='', closed='r', before='', gap='0', number_format='General', limits='', **other):
    layout = '<cx:layoutPr><cx:binning intervalClosed="%s"%s>%s</cx:binning></cx:layoutPr>' % (closed, limits, binning)
    add('Histogram: ' + name, data(0, points(values), False, number_format), series('clusteredColumn', 0, before, layout), axes(gap), **other)


def pareto(name, items=CAUSES, before='', line='', layout='<cx:layoutPr><cx:aggregation/></cx:layoutPr>', names=True, gap='0', **other):
    third = '<cx:axis id="2"><cx:valScaling max="1" min="0"/><cx:units unit="percentage"/><cx:tickLabels/></cx:axis>'
    plot = series('clusteredColumn', 0, before, layout, axis='<cx:axisId val="1"/>') + (
        '<cx:series layoutId="paretoLine" ownerIdx="0" uniqueId="{00000000-0000-4000-8000-000000000009}">%s<cx:axisId val="2"/></cx:series>' % line)
    add('Pareto: ' + name, data(0, items, names), plot, axes(gap, third), **other)


def box(name, items=None, before='', method='exclusive', shown=(0, 1, 0, 1), gap='1', names=True, colors=(), **other):
    items = items or [groups()]
    layout = ('<cx:layoutPr><cx:visibility meanLine="%d" meanMarker="%d" nonoutliers="%d" outliers="%d"/>'
              '<cx:statistics quartileMethod="%s"/></cx:layoutPr>' % (shown + (method,)))
    plot = ''.join(series('boxWhisker', i, (w.fill(colors[i]) if i < len(colors) else '') + before, layout) for i in range(len(items)))
    add('Box: ' + name, ''.join(data(i, item, names) for i, item in enumerate(items)), plot, axes(gap), **other)


def columns(name, items, layout, names=True, gap='0', line=False):
    third = '<cx:axis id="2"><cx:valScaling max="1" min="0"/><cx:units unit="percentage"/><cx:tickLabels/></cx:axis>' if line else ''
    plot = ''
    for i in range(len(items)):
        own = layout if isinstance(layout, str) else layout[i]
        plot += series('clusteredColumn', i, w.labels('outEnd', '<cx:numFmt formatCode="0" sourceLinked="0"/>'), own, axis='<cx:axisId val="1"/>' if line else '')
        if line:
            plot += ('<cx:series layoutId="paretoLine" ownerIdx="%d" uniqueId="{00000000-0000-4000-8000-00000000009%d}"><cx:axisId val="2"/></cx:series>' % (2 * i, i))
    add(name, ''.join(data(i, item, names) for i, item in enumerate(items)), plot, axes(gap, third), legend='t')


def charts():
    funnel('values')
    funnel('no labels, no title', before='', title=None)
    funnel('no gap, legend', gap='0', legend='t')
    funnel('wide gap, names in labels', gap='1', before=w.labels(None, shown=(1, 1, 1)))
    funnel('point colours', before=''.join('<cx:dataPt idx="%d">%s</cx:dataPt>' % (i, w.fill(c)) for i, c in ((1, '00B050'), (3, 'C00000'))) + w.labels(None))
    funnel('zero, missing and negative values', [('A', 40), ('B', 0), ('C', None), ('D', -30), ('E', 20)])
    funnel('rising values', [('A', 5), ('B', 40), ('C', 1), ('D', 90)], number_format='$#,##0.00')
    funnel('long names', [('Quarterly result of region %d' % i, 100 - 8 * i) for i in range(11)])
    funnel('labels at the end', before=w.labels('outEnd'))
    funnel('no names', category='')

    histogram('automatic')
    histogram('bin width 10', binning='<cx:binSize val="10"/>')
    histogram('four bins, labels', binning='<cx:binCount val="4"/>', before=w.labels('outEnd'))
    histogram('underflow and overflow', binning='<cx:binSize val="5"/>', limits=' underflow="60" overflow="85"')
    histogram('left closed', binning='<cx:binSize val="10"/>', closed='l')
    histogram('bin width on the values', [10, 20, 20, 30, 30, 30, 40], '<cx:binSize val="10"/>', before=w.labels('outEnd'))
    histogram('left closed on the values', [10, 20, 20, 30, 30, 30, 40], '<cx:binSize val="10"/>', 'l', before=w.labels('outEnd'))
    histogram('below zero', [-9.5, -4.25, -1, 0, 0.5, 2, 2.75, 3, 7.125, 12])
    histogram('small values', [0.012, 0.015, 0.018, 0.022, 0.03, 0.031, 0.045])
    histogram('large values', [120000, 135500, 150250, 98000, 110400, 143000, 128500, 260000])
    histogram('equal values', [5, 5, 5])
    histogram('one value', [42])
    histogram('number format', [1.5, 2.25, 3.75, 4, 6.5, 8], number_format='0.00')
    histogram('gap, legend', gap='0.5', legend='b')
    histogram('empty bins', [1, 2, 3, 50, 51], '<cx:binSize val="5"/>')

    pareto('categories')
    pareto('labels, legend', before=w.labels('outEnd'), legend='t')
    pareto('repeated names', [('A', 5), ('B', 20), ('A', 9), ('C', 12), ('B', 3)])
    pareto('line colour', before=w.fill('00B050'), line=w.line('C00000', 3))
    pareto('bins', points(MARKS), layout='<cx:layoutPr><cx:binning intervalClosed="r"/></cx:layoutPr>', names=False)
    pareto('equal and negative values', [('A', 5), ('B', 5), ('C', -4), ('D', 9), ('E', 0)])

    box('three groups')
    box('inclusive', method='inclusive')
    box('mean line', shown=(1, 1, 0, 1))
    box('all points', shown=(0, 1, 1, 1))
    box('no mean, no outliers', shown=(0, 0, 0, 0))
    box('two series, legend', [groups(), groups(6)], legend='t')
    box('three series, colours', [groups(), groups(6), groups(-8)], colors=('00B050', 'FFC000', 'C00000'), legend='b')
    box('labels', before=w.labels(None))
    box('no names', [points(MARKS)], names=False)
    box('few values', [[('A', 5), ('B', 5), ('B', 9), ('C', 1), ('C', 4), ('C', 10), ('D', 1), ('D', 2), ('D', 3), ('D', 9)]])
    box('narrow gap', gap='0.2')
    box('below zero', [[(name, value - 25) for name, value in groups()]])

    # Settings that the charts above leave open.
    for name, values in (('width 0.35', [1, 1.1, 1.25, 1.3, 1.42, 1.5, 1.71]), ('width 0.6', [1, 1.2, 1.45, 1.6, 1.84, 2, 2.42]),
                         ('width 270', [100, 180, 250, 310, 395, 430, 610]), ('hundred values', [round(50 + 30 * ((i * 37 % 101) / 100) ** 2, 1) for i in range(100)])):
        histogram('automatic, ' + name, values)
    histogram('limits, left closed', binning='<cx:binSize val="5"/>', closed='l', limits=' underflow="60" overflow="85"')
    histogram('automatic width with an overflow', limits=' overflow="80"')
    histogram('seven bins of decimals', [0.1, 0.25, 0.3, 0.42, 0.55, 0.61, 0.9, 1.0], '<cx:binCount val="7"/>')
    histogram('missing values', [4, None, 6, 9, None, 14], '<cx:binSize val="4"/>', number_format='#,##0')
    add('Histogram: names', data(0, CAUSES + [('Late', 7)]), series('clusteredColumn', 0, w.labels('outEnd'), '<cx:layoutPr><cx:aggregation/></cx:layoutPr>'), axes('0'))
    pareto('label format', before=w.labels('outEnd', '<cx:numFmt formatCode="0" sourceLinked="0"/>'))
    outline = '<cx:spPr><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></cx:spPr>'
    hollow = outline.replace('<a:solidFill><a:srgbClr val="FFC000"/></a:solidFill>', '<a:noFill/>')
    box('fill and line', before=outline)
    box('all points, no fill, mean line', before=hollow, shown=(1, 1, 1, 1))
    box('two series, mean lines, all points', [groups(), groups(6)], before=hollow, shown=(1, 1, 1, 1))
    box('narrow range', [[('A', value) for value in (90, 91, 93, 95, 96, 99)]])
    box('missing names and values', [[('A', 1), ('B', 5), (None, 7), ('A', 3), ('B', None), ('B', 9), ('A', 4)]])
    box('series with other groups', [[('A', 1), ('A', 3), ('B', 4), ('B', 8)], [('B', 2), ('B', 5), ('C', 6), ('C', 9)]], before=hollow)
    look = ('<cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></cs:spPr>')
    ruled = w.STYLE.replace('</cs:dataPoint>', look + '</cs:dataPoint>', 1)
    assert ruled != w.STYLE
    box('style with a line for points', style=ruled)
    histogram('style with a line for points', style=ruled)
    funnel('style with a line for points', style=ruled)
    add('Waterfall: style with a line for points', data(0, [('A', 10), ('B', -4), ('C', 6)]), series('waterfall', 0), axes('0.5'), style=ruled)
    box('style with a thin line series', style=re.sub('(<cs:dataPointLine>.*?<a:ln w=")28575', r'\g<1>6350', w.STYLE, flags=re.S))
    histogram('fill and line', before=outline)
    funnel('fill and line', before=outline + w.labels(None))
    for name, scale in (('0.0045', 0.01), ('0.0009', 0.002), ('0.13', 0.3), ('0.066', 0.15)):
        histogram('automatic, width ' + name, [round(value * scale, 6) for value in (1, 1.1, 1.25, 1.3, 1.42, 1.5, 1.71)])
    point = ''.join('<cx:dataPt idx="%d">%s</cx:dataPt>' % (i, w.fill(c)) for i, c in ((0, 'C00000'), (1, '00B050')))
    hidden = w.labels('outEnd', '<cx:numFmt formatCode="0" sourceLinked="0"/>').replace('</cx:dataLabels>', '<cx:dataLabelHidden idx="0"/></cx:dataLabels>')
    histogram('point colours', before=point + hidden)
    pareto('point colours', before=point + hidden)
    box('point colours', before=point)
    pareto('inside labels', before=w.labels('inEnd', '<cx:numFmt formatCode="0" sourceLinked="0"/>'))
    funnel('two series', extra=[(name, value / 2) for name, value in STAGES])
    histogram('overflow at the smallest value', [1, 2, 3], before=w.labels('outEnd'), limits=' overflow="1"')
    histogram('left closed, overflow at the smallest value', [1, 2, 3], closed='l', before=w.labels('outEnd'), limits=' overflow="1"')
    histogram('left closed, underflow at the largest value', [1, 2, 3], closed='l', before=w.labels('outEnd'), limits=' underflow="3"')
    box('mean beyond the whiskers', [[('A', value) for value in (0, 0, 0, 0, 0, 0, 1000)]], shown=(0, 1, 0, 0))

    box('two series, labels at the left', [groups(), groups(6)], before=w.labels('l', shown=(0, 1, 1)))
    bins = '<cx:layoutPr><cx:binning intervalClosed="r"><cx:binSize val="10"/></cx:binning></cx:layoutPr>'
    sums = '<cx:layoutPr><cx:aggregation/></cx:layoutPr>'
    lower = [value - 30 for value in MARKS[:18]]
    columns('Histogram: two series', [points(MARKS), points(lower)], bins, names=False)
    columns('Histogram: more bins in the second series', [points(lower), points(MARKS)], bins, names=False)
    columns('Histogram: names of three series, gap', [CAUSES, [(name, 70 - value) for name, value in CAUSES], CAUSES], sums, gap='0.5')
    columns('Pareto: two series', [CAUSES, [(name, 70 - value) for name, value in CAUSES]], sums, line=True)

    # Every label shows its own number, and two are hidden.
    shown = '<cx:visibility seriesName="0" categoryName="0" value="1"/>'
    numbered = ''.join('<cx:dataLabel idx="%d" pos="r"><cx:numFmt formatCode="&quot;%d: &quot;0.0" sourceLinked="0"/>%s</cx:dataLabel>' % (i, i, shown)
                       for i in range(26) if i not in (10, 21)) + '<cx:dataLabelHidden idx="10"/><cx:dataLabelHidden idx="21"/>'
    marks = [('A', value) for value in (12, 48, 15, 17, 18, 20, 21, 23, 26)] + [('B', value) for value in (30, 31, 35, 36, 40, 44, 47, 52, 2)]
    box('numbers of the labels', [marks], before=w.labels('r').replace('</cx:dataLabels>', numbered + '</cx:dataLabels>'))
    four = bins.replace('<cx:binSize val="10"/>', '<cx:binCount val="4"/>')
    columns('Histogram: bin width 10 and four bins', [points(MARKS), points(lower)], [bins, four], names=False)
    columns('Pareto: names and bins', [CAUSES, CAUSES], [sums, bins], line=True)


def frame(position='<a:off x="914400" y="800100"/><a:ext cx="7315200" cy="4114800"/>', numbers=iter(range(1000))):
    """A funnel needs the namespace of a later release than the other charts."""
    text = waterfall_frame(position)
    return text.replace('cx1', 'cx2').replace(w.CX1, CX2) if 'layoutId="funnel"' in g.SLIDES[next(numbers)][1] else text


if __name__ == '__main__':
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE
    w.STYLE = re.sub('sz="(1862|1197|1330)"', lambda size: 'sz="%d"' % (1400 if size[1] == '1862' else 900),
                     (HERE.parent / 'AutomaticColors' / 'chart-style-201.xml').read_text())
    waterfall_frame = w.frame
    w.frame = frame
    w.patch()
    g.SLIDES = []
    charts()
    g.build_presentation(folder / 'office-2016-charts.pptx')
    for number, slide in enumerate(g.SLIDES, 1):
        print(number, slide[0])
