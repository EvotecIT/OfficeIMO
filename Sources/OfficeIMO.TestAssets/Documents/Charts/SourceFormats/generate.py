"""Reproduce the automatic date axis and source-linked number format cohort using the existing chart package writer."""
import datetime
import importlib.util
import io
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('automatic_colors', HERE.parent / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)
g.SLIDES = []

IDS = '<c:axId val="5001"/><c:axId val="5002"/>'
A, B = [2, 9, 3, 8, 1, 6], [5, 4, 6, 1, 7, 3]
LINKED = '<c:numFmt formatCode="General" sourceLinked="1"/>'


def day(year, month, number):
    return (datetime.date(year, month, number) - datetime.date(1899, 12, 30)).days


def numbers(values, code='General', codes=None, tag='numCache'):
    """A number cache; codes holds formats of single points, None leaves the point or the format out."""
    points = ''.join('<c:pt idx="%d"%s><c:v>%s</c:v></c:pt>' % (i, ' formatCode="%s"' % codes[i] if codes and codes[i] else '', repr(v))
                     for i, v in enumerate(values) if v is not None)
    return '<c:%s>%s<c:ptCount val="%d"/>%s</c:%s>' % (tag, '' if code is None else '<c:formatCode>%s</c:formatCode>' % code, len(values), points, tag)


def reference(values, *args, column='A', **options):
    return '<c:numRef><c:f>Sheet1!$%s$2:$%s$%d</c:f>%s</c:numRef>' % (column, column, len(values) + 1, numbers(values, *args, **options))


def names(texts):
    return '<c:strRef><c:f>Sheet1!$A$2:$A$%d</c:f><c:strCache>%s</c:strCache></c:strRef>' % (len(texts) + 1, g.str_cache(texts))


def series(index, values, categories, extra='', tail='', x='cat', y='val'):
    """values and categories are finished data sources; an empty category source is left out."""
    return ('<c:ser><c:idx val="%d"/><c:order val="%d"/><c:tx><c:strRef><c:f>Sheet1!$%s$1</c:f><c:strCache>%s</c:strCache></c:strRef></c:tx>%s%s<c:%s>%s</c:%s>%s</c:ser>'
            % (index, index, 'BCDE'[index], g.str_cache(['Series %d' % (index + 1)]), extra, '<c:%s>%s</c:%s>' % (x, categories, x) if categories else '', y, values, y, tail))


def bars(sets, categories, direction='col', grouping='clustered', extra='', first=0, ids=IDS):
    sources = categories if isinstance(categories, list) else [categories] * len(sets)
    body = ''.join(series(first + i, v if isinstance(v, str) else reference(v, column='BCDE'[first + i]), sources[i], extra) for i, v in enumerate(sets))
    return ('<c:barChart><c:barDir val="%s"/><c:grouping val="%s"/><c:varyColors val="0"/>%s<c:gapWidth val="150"/>%s%s</c:barChart>'
            % (direction, grouping, body, '' if grouping == 'clustered' else '<c:overlap val="100"/>', ids))


def lines(sets, categories, extra='', first=0, ids=IDS):
    body = ''.join(series(first + i, v if isinstance(v, str) else reference(v, column='BCDE'[first + i]), categories, extra, '<c:smooth val="0"/>') for i, v in enumerate(sets))
    return '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>%s<c:marker val="1"/>%s</c:lineChart>' % (body, ids)


def area(sets, categories):
    return '<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>%s%s</c:areaChart>' % (
        ''.join(series(i, reference(v, column='BCDE'[i]), categories) for i, v in enumerate(sets)), IDS)


def axes(category=LINKED, value=LINKED, positions=('b', 'l'), auto='<c:auto val="1"/>', tail='', ticks='out', date=False):
    first, second = g.axes(*positions).split('<c:valAx>')
    first = first.replace(LINKED, category).replace('<c:auto val="1"/>', auto).replace('<c:majorTickMark val="none"/>', '<c:majorTickMark val="%s"/>' % ticks)
    first = first.replace('<c:noMultiLvlLbl val="0"/>', tail + '<c:noMultiLvlLbl val="0"/>')
    if date:
        first = first.replace('catAx>', 'dateAx>').replace('<c:lblAlgn val="ctr"/>', '').replace('<c:noMultiLvlLbl val="0"/>', '')
    return first + '<c:valAx>' + second.replace(LINKED, value)


def code(text, linked=0):
    return '<c:numFmt formatCode="%s" sourceLinked="%d"/>' % (text, linked)


def labels(number_format='', value=1, category=0, percent=0, text='', points='', name=0):
    return ('<c:dLbls>%s%s%s<c:showLegendKey val="0"/><c:showVal val="%d"/><c:showCatName val="%d"/><c:showSerName val="%d"/><c:showPercent val="%d"/><c:showBubbleSize val="0"/></c:dLbls>'
            % (points, number_format, text, value, category, name, percent))


def add(title, group, axes_xml=None, change=lambda xml: xml):
    g.SLIDES.append((title, change(g.chart_xml(title, group, axes() if axes_xml is None else axes_xml, legend=False)), None, None))


# Ordinary category axes whose numbers may be dates
DAYS = [day(2024, 3, n) for n in (1, 2, 3, 6, 10, 15)]
DATES = reference(DAYS, 'm/d/yyyy')
add('Dates, columns', bars([A, B], DATES))
add('Dates, line', lines([A, B], DATES))
add('Dates, area', area([A], DATES))
add('Dates, bars', bars([A], DATES, 'bar'), axes(positions=('l', 'b')))
add('Dates, auto 0', bars([A], DATES), axes(auto='<c:auto val="0"/>'))
add('Dates, no auto element', bars([A], DATES), axes(auto=''))
add('Dates, axis format not linked', bars([A], DATES), axes(code('d mmm')))
add('Dates, axis number format not linked', bars([A], DATES), axes(code('0')))
add('Dates, axis General not linked', bars([A], DATES), axes(code('General')))
add('Dates, no axis format', bars([A], DATES), axes(''))
add('General numbers, axis date format not linked', bars([A], reference(DAYS)), axes(code('m/d/yyyy')))
add('General numbers, axis date format linked', bars([A], reference(DAYS)), axes(code('m/d/yyyy', 1)))
for text in ('0', '#,##0', 'yyyy', 'mmm yy', 'mmmm', 'd', 'dddd', 'h:mm', '[h]:mm', 'mm:ss', 'm/d/yyyy h:mm', '[$-409]d mmm yyyy', '&quot;Day&quot; 0', '0 &quot;days&quot;', '\\d0', 'e',
             '[Red]0', '0.00E+00', 'yyyy;@', '0;m/d/yyyy', '@', '[Blue]d mmm', '_-* #,##0_-', 'General &quot;m&quot;', 's', 'AM/PM'):
    add('Category format ' + text.replace('&quot;', "'"), bars([A], reference(DAYS, text)))
add('Point format of all points is a date', bars([A], reference(DAYS, codes=['m/d/yyyy'] * 6)))
add('Point format of one point is a date', bars([A], reference(DAYS, codes=[None, 'm/d/yyyy'] + [None] * 4)))
add('Point format of the first point is a date', bars([A], reference(DAYS, codes=['m/d/yyyy'] + [None] * 5)))
add('Point format of one point is a number', bars([A], reference(DAYS, 'm/d/yyyy', [None, '0'] + [None] * 4)))
add('Point format of the first point is a number', bars([A], reference(DAYS, 'm/d/yyyy', ['0'] + [None] * 5)))
add('Dates of the second series only', bars([A, B], [reference(DAYS), DATES]))
add('Dates of the first series only', bars([A, B], [DATES, reference(DAYS)]))
add('Second series with other dates', bars([A, B], [DATES, reference([n + 2 for n in DAYS], 'm/d/yyyy')]))
add('Unsorted and repeated dates', lines([A], reference([DAYS[i] for i in (3, 0, 2, 2, 5, 1)], 'm/d/yyyy')))
add('Dates with a missing one', bars([A], reference(DAYS[:2] + [None] + DAYS[3:], 'm/d/yyyy')))
add('Dates with the last one missing', bars([A], reference(DAYS[:5] + [None], 'm/d/yyyy')))
add('Monthly dates', bars([A], reference([day(2024, n, 1) for n in (1, 2, 3, 6, 7, 12)], 'mmm yy')))
add('Yearly dates', bars([A], reference([day(n, 12, 31) for n in (2010, 2011, 2012, 2015, 2020, 2024)], 'yyyy')))
add('Dates with times', bars([A], reference([DAYS[0] + n / 4 for n in range(6)], 'm/d/yyyy h:mm')))
add('Times of one day', bars([A], reference([n / 8 for n in range(6)], 'h:mm')))
add('Small numbers as dates', bars([A], reference([1, 2, 3, 6, 10, 15], 'm/d/yyyy')))
add('Negative numbers as dates', bars([A], reference([-3, 2, 3, 6, 10, 15], 'm/d/yyyy')))
add('A single date', bars([[5]], reference(DAYS[:1], 'm/d/yyyy')))
add('Dates in a literal', bars([A], numbers(DAYS, 'm/d/yyyy', tag='numLit')))
add('Dates as text', bars([A], names(['3/%d/2024' % n for n in (1, 2, 3, 6, 10, 15)])))
add('Dates with a stored label step', bars([A], DATES), axes(tail='<c:tickLblSkip val="2"/><c:tickMarkSkip val="2"/>'))
add('Dates in reverse', bars([A], DATES), axes().replace('minMax', 'maxMin', 1))
add('Dates with a data table', bars([A, B], DATES), axes() + '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>')
add('Dates from 1904', bars([A], reference([n - 1462 for n in DAYS], 'm/d/yyyy')), change=lambda xml: xml.replace('<c:date1904 val="0"/>', '<c:date1904 val="1"/>'))
add('Dates under a radar', '<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>%s%s</c:radarChart>' % (series(0, reference(A, column='B'), DATES), IDS))
add('Many dates', lines([[2 + n % 7 for n in range(90)]], reference([DAYS[0] + n for n in range(90)], 'm/d/yyyy')))
add('Dates with a trendline', lines([A], DATES, '<c:trendline><c:trendlineType val="linear"/><c:dispRSqr val="0"/><c:dispEq val="1"/></c:trendline>'))
# Date axes that may turn back into ordinary ones
for auto in ('<c:auto val="1"/>', '<c:auto val="0"/>', ''):
    name = {'': 'no auto element'}.get(auto, 'auto ' + auto[13:14])
    add('Date axis, General numbers, ' + name, bars([A], reference(DAYS)), axes(auto=auto, date=True))
    add('Date axis, dates, ' + name, bars([A], DATES), axes(auto=auto, date=True))
    add('Date axis, text, ' + name, bars([A], names(['One', 'Two', 'Three', 'Four', 'Five', 'Six'])), axes(auto=auto, date=True))
add('Date axis, General numbers and own format', bars([A], reference(DAYS)), axes(code('m/d/yyyy'), date=True))
add('Date axis with units, General numbers', bars([A], reference(DAYS)), axes(date=True).replace('<c:lblOffset val="100"/>', '<c:lblOffset val="100"/><c:baseTimeUnit val="days"/>'))
SPLIT = axes() + axes().replace('5001', '6001').replace('5002', '6002').replace('<c:delete val="0"/>', '<c:delete val="1"/>', 1).replace('<c:axPos val="l"/><c:majorGridlines/>', '<c:axPos val="r"/>').replace(
    '<c:crosses val="autoZero"/><c:crossBetween', '<c:crosses val="max"/><c:crossBetween')
SECOND = IDS.replace('5001', '6001').replace('5002', '6002')
add('Dates on both category axes', bars([A], DATES) + lines([B], DATES, first=1, ids=SECOND), SPLIT)

# Value axes and data labels that follow the cells
CATEGORIES = names(['North', 'South', 'East'])
SMALL, LARGE = [0.25, 0.5, 0.375], [1250, 3400, 2100.5]
WITH_LABELS = labels(LINKED)


def one(values, *args, extra=WITH_LABELS, **options):
    return bars([reference(values, *args, column='B', **options)], CATEGORIES, extra=extra)


add('Percent cells', one(SMALL, '0%'))
add('Percent cells, axis code 0.00 linked', one(SMALL, '0%'), axes(value=code('0.00', 1)))
add('Percent cells, axis code 0.00 not linked', one(SMALL, '0%'), axes(value=code('0.00')))
add('Percent cells, no axis format', one(SMALL, '0%'), axes(value=''))
add('Percent cells, no label format', one(SMALL, '0%', extra=labels()))
add('Percent cells, label code 0.00 linked', one(SMALL, '0%', extra=labels(code('0.00', 1))))
add('Percent cells, label code 0.00 not linked', one(SMALL, '0%', extra=labels(code('0.00'))))
add('Percent cells, label General not linked', one(SMALL, '0%', extra=labels(code('General'))))
add('Currency cells', one(LARGE, '&quot;$&quot;#,##0.00'))
add('Accounting cells', one(LARGE, '_-* #,##0.00_-;\\-* #,##0.00_-;_-* &quot;-&quot;??_-;_-@_-'))
add('Thousands in the format', one([1250000, 3400000, 2100500], '#,##0,&quot;K&quot;'))
add('Negative section', one([-1250, 3400, -2100.5], '#,##0;[Red](#,##0)'))
add('Conditional section', one([5, 150, 90], '[&gt;=100]&quot;high &quot;0;0.0'))
add('Dates as values', one([day(2024, 3, 1), day(2024, 3, 20), day(2024, 4, 10)], 'm/d/yyyy'))
add('Times as values', one([0.25, 0.5, 0.375], 'h:mm'))
add('Durations as values', one([1.25, 2.5, 1.75], '[h]:mm'))
add('Scientific cells', one([12500, 34000, 21000], '0.00E+00'))
add('Fractions', one(SMALL, '# ?/?'))
add('No cached format', one(LARGE, None))
add('Point formats', one(SMALL, 'General', ['0%', '0.00', None]))
add('Point formats, first without one', one(SMALL, 'General', [None, '0%', '0%']))
add('Same point format everywhere', one(SMALL, 'General', ['0%'] * 3))
add('Percent cells with a point format', one(SMALL, '0%', [None, '0.000', None]))
TWO = [reference(SMALL, '0%', column='B'), reference([0.4, 0.1, 0.3], '0.000', column='C')]
add('Two series with different formats', bars(TWO, CATEGORIES, extra=WITH_LABELS))
add('Two series, General first', bars([reference(SMALL, column='B'), TWO[1]], CATEGORIES, extra=WITH_LABELS))
add('Two series, General second', bars([TWO[0], reference(SMALL, column='C')], CATEGORIES, extra=WITH_LABELS))
add('Two series in reverse order of c:order', bars(TWO, CATEGORIES, extra=WITH_LABELS).replace('<c:order val="0"/>', '<c:order val="9"/>'))
add('Group labels of two formats', bars(TWO, CATEGORIES).replace('<c:gapWidth', WITH_LABELS + '<c:gapWidth'))
add('Stacked', bars(TWO, CATEGORIES, grouping='stacked', extra=WITH_LABELS))
add('Percent stacked', bars(TWO, CATEGORIES, grouping='percentStacked', extra=WITH_LABELS))
add('Percent stacked General', bars([SMALL, SMALL], CATEGORIES, grouping='percentStacked', extra=WITH_LABELS))
add('Percent stacked, axis 0.00 not linked', bars(TWO, CATEGORIES, grouping='percentStacked', extra=WITH_LABELS), axes(value=code('0.00')))
add('Horizontal bars', bars(TWO[:1], CATEGORIES, 'bar', extra=WITH_LABELS), axes(positions=('l', 'b')))
add('Columns and lines on one axis', bars(TWO[:1], CATEGORIES) + lines(TWO[1:], CATEGORIES, first=1))
add('Lines before columns on one axis', lines(TWO[1:], CATEGORIES, first=1) + bars(TWO[:1], CATEGORIES))
add('Columns and lines on two axes', bars(TWO[:1], CATEGORIES) + lines([reference(LARGE, '#,##0.0', column='C')], CATEGORIES, first=1, ids=SECOND), SPLIT)


def scatter(x, y, extra=''):
    return ('<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>%s%s</c:scatterChart>'
            % (series(0, y, x, extra, '<c:smooth val="0"/>', 'xVal', 'yVal'), IDS))


SCATTER_X, SCATTER_Y = reference([1500, 2500, 4000], '#,##0'), reference(SMALL, '0%', column='B')
add('Scatter', scatter(SCATTER_X, SCATTER_Y, WITH_LABELS), g.axes(scatter=True))
add('Scatter with X labels', scatter(SCATTER_X, SCATTER_Y, labels(LINKED, category=1)), g.axes(scatter=True))
add('Scatter with X labels only', scatter(SCATTER_X, SCATTER_Y, labels(LINKED, value=0, category=1)), g.axes(scatter=True))
add('Scatter with dates', scatter(reference(DAYS[:3], 'm/d/yyyy'), SCATTER_Y), g.axes(scatter=True))
add('Bubbles', '<c:bubbleChart><c:varyColors val="0"/>%s<c:bubbleScale val="50"/>%s</c:bubbleChart>' % (
    series(0, SCATTER_Y, SCATTER_X, WITH_LABELS, '<c:bubbleSize>%s</c:bubbleSize>' % reference([2, 5, 3], '0.0', column='C'), 'xVal', 'yVal'), IDS), g.axes(scatter=True))
add('Labels with dates as categories', bars([reference([4, 9, 2], '0.0', column='B')], reference(DAYS[:3], 'm/d/yyyy'), extra=labels(LINKED, category=1)))
add('Labels with dates only', bars([reference([4, 9, 2], '0.0', column='B')], reference(DAYS[:3], 'm/d/yyyy'), extra=labels(LINKED, value=0, category=1)))
add('Labels with dates, own format', bars([reference([4, 9, 2], '0.0', column='B')], reference(DAYS[:3], 'm/d/yyyy'), extra=labels(code('0.00'), category=1)))
for text, shown in (('value', labels(LINKED)), ('percent', labels(LINKED, value=0, percent=1)), ('both', labels(LINKED, percent=1)), ('percent, no format', labels(value=0, percent=1)),
                    ('percent, own format 0.0%', labels(code('0.0%'), value=0, percent=1)), ('both, own format 0.0%', labels(code('0.0%'), percent=1))):
    add('Pie labels, ' + text, '<c:pieChart><c:varyColors val="1"/>%s<c:firstSliceAng val="0"/></c:pieChart>' % series(0, reference(LARGE, '#,##0.00', column='B'), CATEGORIES, shown), '')
add('Radar', '<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>%s%s</c:radarChart>' % (series(0, SCATTER_Y, CATEGORIES, WITH_LABELS), IDS),
    axes().replace('<c:axPos val="b"/>', '<c:axPos val="b"/><c:majorGridlines/>'))
add('Logarithmic', one([15, 340, 2100], '#,##0.0'), axes().replace('<c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>',
    '<c:scaling><c:logBase val="10"/><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>'))
add('Display units', one([1250000, 3400000, 2100500], '#,##0'), axes().replace('<c:crossBetween val="between"/>', '<c:crossBetween val="between"/><c:dispUnits><c:builtInUnit val="thousands"/></c:dispUnits>'))
add('Trendline label', bars([reference([2.5, 3.5, 7.25], '0.000', column='B')], CATEGORIES, extra='<c:trendline><c:trendlineType val="linear"/><c:dispRSqr val="1"/><c:dispEq val="1"/><c:trendlineLbl><c:layout/>%s</c:trendlineLbl></c:trendline>' % LINKED))
add('Dates from 1904 as values', one([day(2024, 3, 1) - 1462, day(2024, 3, 20) - 1462, day(2024, 4, 10) - 1462], 'm/d/yyyy'), change=lambda xml: xml.replace('<c:date1904 val="0"/>', '<c:date1904 val="1"/>'))
add('Label format of a single point', one(SMALL, '0%', extra=labels(LINKED, points='<c:dLbl><c:idx val="1"/><c:numFmt formatCode="0.000" sourceLinked="0"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl>')))

# Formats that a percent axis, a stored label step or another chart type may treat differently
THOUSANDTHS = [reference(SMALL, '0.000', column='B'), reference([0.4, 0.1, 0.3], '0.000', column='C')]
add('Percent stacked of thousandths', bars(THOUSANDTHS, CATEGORIES, grouping='percentStacked'))
add('Percent stacked, no axis format', bars(THOUSANDTHS, CATEGORIES, grouping='percentStacked'), axes(value=''))
add('Percent stacked, axis General not linked', bars(THOUSANDTHS, CATEGORIES, grouping='percentStacked'), axes(value=code('General')))
add('Dates with label step 3 and mark step 1', bars([A], DATES), axes(tail='<c:tickLblSkip val="3"/><c:tickMarkSkip val="1"/>'))
add('Dates with mark step 3 only', bars([A], DATES), axes(tail='<c:tickMarkSkip val="3"/>'))
add('Months with a stored label step', bars([A], reference([day(2024, n, 1) for n in (1, 2, 3, 6, 7, 12)], 'mmm yy')), axes(tail='<c:tickLblSkip val="3"/>'))
add('Labels with dates, axis format d mmm', bars([reference([4, 9, 2], '0.0', column='B')], reference(DAYS[:3], 'm/d/yyyy'), extra=labels(LINKED, category=1)), axes(code('d mmm')))
add('Labels with percent categories', bars([reference([4, 9, 2], '0.0', column='B')], reference([0.1, 0.2, 0.4], '0%'), extra=labels(LINKED, category=1)), axes(code('0.00')))
add('Pie of dates', '<c:pieChart><c:varyColors val="1"/>%s<c:firstSliceAng val="0"/></c:pieChart>' % series(0, reference(LARGE, '#,##0.00', column='B'), reference(DAYS[:3], 'm/d/yyyy'), labels(LINKED, value=0, category=1)), '')
add('Dates of the second series, first without categories', bars([A, B], ['', DATES]))
add('Data table of point formats', bars([reference(SMALL, 'General', ['0%', '0.00', None], column='B')], CATEGORIES), axes() + '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>')
add('Stock chart of dates', '<c:stockChart>%s<c:hiLowLines/>%s</c:stockChart>' % (''.join(series(i, reference(v, '0.00', column='BCD'[i]), DATES,
    '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="dash"/><c:size val="5"/></c:marker>', '<c:smooth val="0"/>')
    for i, v in enumerate(([44, 25, 38, 47, 40, 36], [24, 18, 21, 31, 22, 20], [38, 22, 33, 41, 30, 28]))), IDS))
add('Stacked columns and a line over dates', bars([A, B], DATES, grouping='stacked') + lines([[8, 12, 7, 10, 9, 8]], DATES, first=2))

# Workbooks whose cells have another format than the chart has stored
WORKBOOKS = {}


def workbook(cell_format):
    """A workbook with the values of SMALL in a number format; its cells keep the chart text of other apps out."""
    main, part = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
    rows = '<row r="1"><c r="B1" t="inlineStr"><is><t>Series 1</t></is></c></row>' + ''.join(
        '<row r="%d"><c r="A%d" t="inlineStr"><is><t>%s</t></is></c><c r="B%d" s="1"><v>%r</v></c></row>' % (i, i, name, i, value)
        for i, (name, value) in enumerate(zip(['North', 'South', 'East'], SMALL), 2))
    stream = io.BytesIO()
    with zipfile.ZipFile(stream, 'w') as package:
        g.write(package, '[Content_Types].xml', g.content_types([('/xl/workbook.xml', part + 'sheet.main+xml'), ('/xl/worksheets/sheet1.xml', part + 'worksheet+xml'), ('/xl/styles.xml', part + 'styles+xml')]))
        g.write(package, '_rels/.rels', g.relationships([('rId1', g.REL + '/officeDocument', 'xl/workbook.xml')]))
        g.write(package, 'xl/workbook.xml', g.XML_HEADER + '<workbook xmlns="%s" xmlns:r="%s"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>' % (main, g.NS_R))
        g.write(package, 'xl/_rels/workbook.xml.rels', g.relationships([('rId1', g.REL + '/worksheet', 'worksheets/sheet1.xml'), ('rId2', g.REL + '/styles', 'styles.xml')]))
        g.write(package, 'xl/worksheets/sheet1.xml', g.XML_HEADER + '<worksheet xmlns="%s"><sheetData>%s</sheetData></worksheet>' % (main, rows))
        g.write(package, 'xl/styles.xml', g.XML_HEADER + (
            '<styleSheet xmlns="%s"><numFmts count="1"><numFmt numFmtId="164" formatCode="%s"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
            '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>'
            '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>') % (main, cell_format))
    return stream.getvalue()


def add_chart_parts(package, folder, number, style, colors, overrides):
    data = WORKBOOKS.get(number)
    if data is None:
        return
    package.writestr(zipfile.ZipInfo('ppt/embeddings/workbook%d.xlsx' % number, g.STAMP), data)
    overrides.append(('/ppt/embeddings/workbook%d.xlsx' % number, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'))
    g.write(package, '%s/_rels/chart%d.xml.rels' % (folder, number), g.relationships([('rId1', g.REL + '/package', '../embeddings/workbook%d.xlsx' % number)]))


g.add_chart_style_parts = add_chart_parts
for cached, stored in (('0%', 'General'), ('General', '0%'), ('0%', '0.000'), (None, '0%')):
    add('Chart format %s, cell format %s' % (cached, stored), one(SMALL, cached), change=lambda xml: xml.replace(
        '</c:chartSpace>', '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>'))
    WORKBOOKS[len(g.SLIDES)] = workbook(stored)

g.build_presentation(HERE / 'source-formats.pptx')
