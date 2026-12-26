"""Reproduce the date-axis, multi-level category and data-table cohort using the existing chart package writer."""
import datetime
import importlib.util
import re
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('automatic_colors', HERE.parent / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)
g.SLIDES = []

IDS = '<c:axId val="5001"/><c:axId val="5002"/>'
A, B = [2, 9, 3, 8, 1, 6], [5, 4, 6, 1, 7, 3]
QUARTERS = ["Q1", "Q2", "Q3", "Q4", "Q5", "Q6"]


def day(year, month, number):
    return (datetime.date(year, month, number) - datetime.date(1899, 12, 30)).days


def strings(names):
    return ('<c:strRef><c:f>Sheet1!$A$2:$A$%d</c:f><c:strCache>%s</c:strCache></c:strRef>'
            % (len(names) + 1, g.str_cache(names)), 1)


def dates(days, code='m/d/yyyy'):
    cache = g.num_cache(days).replace('General', code).replace('.0<', '<')
    return '<c:numRef><c:f>Sheet1!$A$2:$A$%d</c:f><c:numCache>%s</c:numCache></c:numRef>' % (len(days) + 1, cache), 1


def levels(*outer_to_inner):
    """Each level is a list with None where a name continues, outermost first."""
    count = len(outer_to_inner[-1])
    body = ''.join('<c:lvl>%s</c:lvl>' % ''.join('<c:pt idx="%d"><c:v>%s</c:v></c:pt>' % (i, v) for i, v in enumerate(level) if v)
                   for level in reversed(outer_to_inner))
    last = chr(ord('A') + len(outer_to_inner) - 1)
    return ('<c:multiLvlStrRef><c:f>Sheet1!$A$2:$%s$%d</c:f><c:multiLvlStrCache><c:ptCount val="%d"/>%s</c:multiLvlStrCache></c:multiLvlStrRef>'
            % (last, count + 1, count, body), len(outer_to_inner))


def series(index, values, categories, extra='', name=None, code='General', tail=''):
    source, first = categories
    column = chr(ord('A') + first + index)
    points = ''.join('<c:pt idx="%d"><c:v>%s</c:v></c:pt>' % (i, repr(float(v))) for i, v in enumerate(values) if v is not None)
    return ('<c:ser><c:idx val="%d"/><c:order val="%d"/><c:tx><c:strRef><c:f>Sheet1!$%s$1</c:f><c:strCache>%s</c:strCache></c:strRef></c:tx>'
            '%s<c:cat>%s</c:cat><c:val><c:numRef><c:f>Sheet1!$%s$2:$%s$%d</c:f><c:numCache><c:formatCode>%s</c:formatCode>'
            '<c:ptCount val="%d"/>%s</c:numCache></c:numRef></c:val>%s</c:ser>'
            % (index, index, column, g.str_cache([name or 'Series %d' % (index + 1)]), extra, source, column, column,
               len(values) + 1, code, len(values), points, tail))


def bars(sets, categories, direction='col', grouping='clustered', **options):
    body = ''.join(series(i, v, categories, extra='<c:invertIfNegative val="0"/>', **options) for i, v in enumerate(sets))
    overlap = '' if grouping == 'clustered' else '<c:overlap val="100"/>'
    return ('<c:barChart><c:barDir val="%s"/><c:grouping val="%s"/><c:varyColors val="0"/>%s<c:gapWidth val="150"/>%s%s</c:barChart>'
            % (direction, grouping, body, overlap, IDS))


def lines(sets, categories, tail='', **options):
    body = ''.join(series(i, v, categories, tail='<c:smooth val="0"/>', **options) for i, v in enumerate(sets))
    return '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>%s%s<c:marker val="1"/>%s</c:lineChart>' % (body, tail, IDS)


def area(sets, categories):
    return ('<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>%s%s</c:areaChart>'
            % (''.join(series(i, v, categories) for i, v in enumerate(sets)), IDS))


def date_axes(category='b', value='l', units='', code='m/d/yyyy', ticks='none'):
    """A date axis has no label alignment or multi-level switch, and its units follow the label offset."""
    text = g.axes(category, value).replace('<c:catAx>', '<c:dateAx>').replace('</c:catAx>', '</c:dateAx>')
    text = text.replace('<c:lblAlgn val="ctr"/>', '').replace('<c:noMultiLvlLbl val="0"/>', units)
    return text.replace('formatCode="General" sourceLinked="1"', 'formatCode="%s" sourceLinked="%d"' % (code, code == 'm/d/yyyy'), 1).replace(
        '<c:majorTickMark val="none"/>', '<c:majorTickMark val="%s"/>' % ticks, 1)


def level_axes(category='b', value='l', plain=0, ticks='none'):
    return g.axes(category, value).replace('<c:noMultiLvlLbl val="0"/>', '<c:noMultiLvlLbl val="%d"/>' % plain).replace(
        '<c:majorTickMark val="none"/>', '<c:majorTickMark val="%s"/>' % ticks, 1)


def table(horizontal=1, vertical=1, outline=1, keys=1, paint=''):
    return ('<c:dTable><c:showHorzBorder val="%d"/><c:showVertBorder val="%d"/><c:showOutline val="%d"/><c:showKeys val="%d"/>%s</c:dTable>'
            % (horizontal, vertical, outline, keys, paint))


def add(title, group, axes=None, legend=False, style=2):
    g.SLIDES.append((title, g.chart_xml(title, group, g.axes() if axes is None else axes, style=style, legend=legend), None, None))


# Date axes
UNEVEN = dates([day(2024, 3, n) for n in (1, 2, 3, 6, 10, 15)])
add('Line with uneven days', lines([A, B], UNEVEN), date_axes())
add('Columns with uneven days', bars([A, B], UNEVEN), date_axes(ticks='out'))
add('Area with uneven days', area([A], UNEVEN), date_axes())
add('Bars with uneven days', bars([A], UNEVEN, direction='bar'), date_axes('l', 'b'))
MONTHS = dates([day(2024, 1, 1), day(2024, 2, 1), day(2024, 3, 1), day(2024, 6, 1), day(2024, 7, 1), day(2024, 12, 1)], 'mmm yyyy')
add('Line with missing months', lines([A], MONTHS), date_axes(code='mmm yyyy', ticks='out'))
add('Columns with missing months', bars([A], MONTHS), date_axes(code='mmm yyyy', ticks='out'))
YEARS = dates([day(y, 12, 31) for y in (2010, 2011, 2012, 2015, 2020, 2024)], 'yyyy')
add('Columns with missing years', bars([A], YEARS), date_axes(code='yyyy', ticks='out'))
add('Line with unsorted days', lines([A], dates([day(2024, 3, n) for n in (6, 1, 15, 3, 10, 2)])), date_axes())
add('Line with repeated days', lines([A], dates([day(2024, 3, n) for n in (1, 1, 4, 4, 9, 9)])), date_axes())
add('Weekly labels', lines([A], UNEVEN), date_axes(units='<c:majorUnit val="7"/><c:majorTimeUnit val="days"/>', ticks='out'))
LONG = dates([day(2023, 1, 5), day(2023, 2, 20), day(2023, 6, 1), day(2023, 11, 15), day(2024, 3, 3), day(2024, 12, 28)])
add('Line over two years', lines([A], LONG), date_axes(ticks='out'))
add('Days grouped by month', bars([A], LONG), date_axes(units='<c:baseTimeUnit val="months"/>', code='mmm yy', ticks='out'))
add('Days in a month base with quarters', lines([A], LONG),
    date_axes(units='<c:baseTimeUnit val="months"/><c:majorUnit val="3"/><c:majorTimeUnit val="months"/>', code='mmm yy', ticks='out'))
add('Date axis with text categories', bars([A], strings(QUARTERS)), date_axes(ticks='out'))

# Multi-level categories
HALVES = levels(['2023', None, None, None, '2024', None, None, None], ['Q1', 'Q2', 'Q3', 'Q4', 'Q1', 'Q2', 'Q3', 'Q4'])
EIGHT, OTHER = [2, 9, 3, 8, 1, 6, 4, 7], [5, 4, 6, 1, 7, 3, 2, 8]
add('Two levels', bars([EIGHT, OTHER], HALVES), level_axes())
add('Two levels with outside ticks', bars([EIGHT], HALVES), level_axes(ticks='out'))
REGIONS = levels(['Europe', None, None, None, None, None, 'Asia', None], ['North', None, None, 'South', None, None, 'East', None],
                 ['Oslo', 'Riga', 'Turku', 'Rome', 'Nice', 'Faro', 'Kobe', 'Seoul'])
add('Three levels', bars([EIGHT], REGIONS), level_axes())
add('Two levels in bars', bars([EIGHT], HALVES, direction='bar'), level_axes('l', 'b'))
add('Three levels in bars', bars([EIGHT], REGIONS, direction='bar'), level_axes('l', 'b'))
add('Two levels in a line', lines([EIGHT, OTHER], HALVES), level_axes(), legend=True)
add('Two levels drawn as one', bars([EIGHT], HALVES), level_axes(plain=1))
WIDE = levels(['Consumer products and services', None, None, 'Industrial', None, None],
              ['Household appliances', 'Garden furniture', 'Consumer electronics', 'Machine tools', 'Heavy equipment', 'Measuring devices'])
add('Two levels with long names', bars([A], WIDE), level_axes())

# Data tables
SIX = strings(QUARTERS)
add('Table with keys', bars([A, B], SIX), g.axes() + table())
add('Table without keys', bars([A, B], SIX), g.axes() + table(keys=0))
add('Table without outline', bars([A, B], SIX), g.axes() + table(outline=0))
add('Table with horizontal borders', bars([A, B], SIX), g.axes() + table(vertical=0))
add('Table with vertical borders', bars([A, B], SIX), g.axes() + table(horizontal=0))
add('Table without borders', bars([A, B], SIX), g.axes() + table(0, 0, 0, 0))
add('Table under lines', lines([A, B], SIX), g.axes() + table())
add('Table under stacked columns', bars([[1234.5, 2100, 980.25, 1500, 1750.75, 2050], [820, 760.5, 910, 1005, 640, 700]], SIX,
                                        grouping='stacked', code='#,##0.0'), g.axes() + table(), legend=True)
add('Table beside bars', bars([A, B], SIX, direction='bar'), g.axes('l', 'b') + table())
add('Table with long names', bars([A], strings(['Household appliances', 'Garden furniture', 'Consumer electronics', 'Machine tools', 'Heavy equipment', 'Measuring devices']),
                                  name='Revenue in the current year'), g.axes() + table())
STYLED = ('<c:spPr><a:noFill/><a:ln w="19050"><a:solidFill><a:srgbClr val="156082"/></a:solidFill></a:ln></c:spPr>'
          '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200" b="1"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>')
add('Table with stored formatting', bars([A, B], SIX), g.axes() + table(paint=STYLED))
add('Table under an area with a gap', area([[2, 9, None, 8, 1, 6]], SIX), g.axes() + table())
add('Table under two levels', bars([EIGHT, OTHER], HALVES), level_axes() + table())
add('Table under dates', bars([A], UNEVEN), date_axes() + table())

# Automatic up and down bars and line widths of the chart styles
UP_DOWN = '<c:upDownBars><c:gapWidth val="150"/><c:upBars/><c:downBars/></c:upDownBars>'
for number in (1, 3, 4, 8, 9, 10, 11, 17, 18, 19, 25, 26, 27, 33, 34, 35, 41, 42, 43, 48):
    add('Up and down bars in style %d' % number, lines([A, B], SIX, tail=UP_DOWN), style=number, legend=number in (1, 3))

# Automatic label intervals and base units of date axes
def every(count, step, start=(2024, 1, 1), code='m/d/yyyy'):
    first = day(*start)
    return dates([first + index * step for index in range(count)], code)


def wave(count):
    return [2 + index * 7 % 9 for index in range(count)]


add('Sixty days', lines([wave(60)], every(60, 1)), date_axes(ticks='out'))
add('Two hundred days', lines([wave(200)], every(200, 1)), date_axes(ticks='out'))
FIVE_YEARS = dates([day(2020 + index // 12, index % 12 + 1, 1) for index in range(60)], 'mmm yyyy')
add('Sixty months', lines([wave(60)], FIVE_YEARS), date_axes(code='mmm yyyy', ticks='out'))
FORTY_YEARS = dates([day(1985 + index, 1, 1) for index in range(40)], 'yyyy')
add('Forty years', bars([wave(40)], FORTY_YEARS), date_axes(code='yyyy', ticks='out'))
for step in (27, 28, 30, 360, 365):
    add('Every %d days' % step, bars([A], every(6, step)), date_axes(ticks='out'))
add('Every week', bars([wave(12)], every(12, 7)), date_axes(ticks='out'))
MID = date_axes().replace('<c:crossBetween val="between"/>', '<c:crossBetween val="midCat"/>')
add('Columns on the tick marks', bars([A], UNEVEN), MID)
add('Area on the tick marks', area([A], UNEVEN), MID)
add('Reversed dates', lines([A, B], UNEVEN), date_axes().replace('"minMax"', '"maxMin"', 1))
add('One date', bars([[4]], dates([day(2024, 3, 1)])), date_axes())
add('Columns with repeated days', bars([A, B], dates([day(2024, 3, n) for n in (1, 1, 4, 4, 9, 9)])), date_axes())
add('Uneven days with a gap', lines([[2, 9, None, 8, 1, 6]], UNEVEN), date_axes())
add('Months from the middle', lines([A], LONG), date_axes(units='<c:baseTimeUnit val="days"/><c:majorUnit val="3"/><c:majorTimeUnit val="months"/>', ticks='out'))

# How automatic labels thin out with the length of the axis
for count in (24, 32, 40, 48, 70, 90, 110, 130, 150, 170, 240, 300, 400, 730, 1500, 3000):
    add('%d days' % count, lines([[1, 5]], dates([day(2024, 1, 1), day(2024, 1, 1) + count - 1])), date_axes(units='<c:baseTimeUnit val="days"/>', ticks='out'))
for count in (30, 40, 50, 70, 84, 100, 120, 180, 240, 360, 600):
    add('%d months' % count, lines([[1, 5]], dates([day(1960, 1, 1), day(1960 + (count - 1) // 12, (count - 1) % 12 + 1, 1)], 'mmm yyyy')), date_axes(units='<c:baseTimeUnit val="months"/>', code='mmm yyyy', ticks='out'))
for count in (24, 30, 60, 80, 120):
    add('%d years' % count, lines([[1, 5]], dates([day(1901, 1, 1), day(1900 + count, 1, 1)], 'yyyy')), date_axes(units='<c:baseTimeUnit val="years"/>', code='yyyy', ticks='out'))

# More levels and tables
MANY = levels([str(2015 + index // 4) if index % 4 == 0 else None for index in range(40)], ['Q%d' % (index % 4 + 1) for index in range(40)])
add('Forty categories in two levels', bars([wave(40)], MANY), level_axes())
add('Two levels reversed', bars([EIGHT], HALVES), level_axes().replace('"minMax"', '"maxMin"', 1))
add('Two levels on the tick marks', lines([EIGHT], HALVES), level_axes().replace('<c:crossBetween val="between"/>', '<c:crossBetween val="midCat"/>'))
combined = bars([A, B], SIX) + lines([A], SIX).replace('<c:idx val="0"/><c:order val="0"/>', '<c:idx val="2"/><c:order val="2"/>').replace('Series 1', 'Trend').replace('$B$', '$D$')
add('Table under columns and a line', combined, g.axes() + table())
add('Table under percentages', bars([A, B], SIX, grouping='percentStacked'), g.axes() + table())
add('Table beside stacked bars', bars([A, B], SIX, direction='bar', grouping='stacked'), g.axes('l', 'b') + table())
add('Table under negative values', bars([[4, -3, 6, -5, 2, -1]], SIX), g.axes() + table())
add('Table without category labels', bars([A, B], SIX), g.axes().replace('<c:delete val="0"/>', '<c:delete val="1"/>', 1) + table())
add('Table on the tick marks', lines([A], SIX), g.axes().replace('<c:crossBetween val="between"/>', '<c:crossBetween val="midCat"/>') + table())
add('Table with thirty categories', bars([wave(30)], strings(['C%d' % (index + 1) for index in range(30)])), g.axes() + table())
TITLED = g.axes().replace('<c:numFmt', '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Quarter</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:numFmt', 1)
add('Table above an axis title', bars([A, B], SIX), TITLED + table(), legend=True)


def with_levels(cells):
    """Adds the cells of multi-level categories, whose innermost level is the last column."""
    def read(chart):
        result = cells(chart)
        for part in chart.split('<c:multiLvlStrRef>')[1:]:
            groups = part.split('</c:multiLvlStrRef>')[0].split('<c:lvl>')[1:]
            for index, group in enumerate(groups):
                for point, value in g.POINT.findall(group):
                    result[(int(point) + 2, chr(ord('A') + len(groups) - 1 - index))] = ('str', value)
        return result
    return read


def with_dates(sheet_xml):
    """Gives cells of cached dates the short date format, which Excel reads from the cells rather than from the chart."""
    def write(cells, strings):
        dated = {cell for cell, (kind, value) in cells.items() if kind == 'date'}
        xml = sheet_xml(cells, strings)
        for row, column in dated:
            xml = xml.replace('<c r="%s%d">' % (column, row), '<c r="%s%d" s="1">' % (column, row))
        return xml
    return write


def mark_dates(cells):
    def read(chart):
        result = cells(chart)
        for match in g.CELL_REFERENCE.finditer(chart):
            if re.search('<c:formatCode>[^<]*y', match.group(6)):
                for (row, column), (kind, value) in list(result.items()):
                    if column == match.group(1) and int(match.group(2)) <= row <= int(match.group(4) or match.group(2)):
                        result[(row, column)] = ('date', value)
        return result
    return read


def with_date_style(write):
    def styled(package, name, text):
        plain = '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
        write(package, name, text if name != 'xl/styles.xml' else text.replace(plain, plain.replace('count="1"', 'count="2"').replace(
            '</cellXfs>', '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>')))
    return styled


g.worksheet_cells = with_levels(mark_dates(g.worksheet_cells))
g.sheet_xml = with_dates(g.sheet_xml)
g.write = with_date_style(g.write)
g.build_presentation(HERE / 'category-axes.pptx')
g.build_document(HERE / 'category-axes.docx')
g.build_workbook(HERE / 'category-axes.xlsx')

# Limits of date and value axes, trendlines by date, and bars and lines that depend on their own chart group
g.SLIDES = []


def limited(axes, low=None, high=None, axis=1):
    """Stores limits on the date axis (1) or the value axis (2). The schema puts the maximum first."""
    parts = axes.split('<c:orientation val="minMax"/>')
    stored = ('<c:max val="%s"/>' % high if high is not None else '') + ('<c:min val="%s"/>' % low if low is not None else '')
    parts[axis] = stored + parts[axis]
    return '<c:orientation val="minMax"/>'.join(parts)


def march(number):
    return day(2024, 3, number)


EVEN = dates([march(n) for n in (1, 2, 3, 4, 5, 6)])
MONTH_LIMITS = day(2024, 2, 1), day(2024, 7, 1)
TREND = '<c:trendline><c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln></c:spPr>%s<c:dispRSqr val="0"/><c:dispEq val="1"/></c:trendline>'


def trend(kind, categories, group=lines):
    return group([A], categories).replace('<c:cat>', TREND % kind + '<c:cat>', 1)


add('Line from the second day', lines([A], EVEN), limited(date_axes(ticks='out'), march(2)))
add('Line up to the fifth day', lines([A], EVEN), limited(date_axes(ticks='out'), None, march(5)))
add('Uneven line between two days', lines([A, B], UNEVEN), limited(date_axes(ticks='out'), march(3), march(8)))
add('Uneven columns between two days', bars([A, B], UNEVEN), limited(date_axes(ticks='out'), march(2), march(8)))
add('Uneven area between two days', area([A], UNEVEN), limited(date_axes(ticks='out'), march(4), march(12)))
add('Uneven bars between two days', bars([A], UNEVEN, direction='bar'), limited(date_axes('l', 'b', ticks='out'), march(2), march(8)))
add('Columns with room on both sides', bars([A], UNEVEN), limited(date_axes(ticks='out'), day(2024, 2, 26), march(20)))
add('Months between two months', bars([A], MONTHS), limited(date_axes(code='mmm yyyy', ticks='out'), MONTH_LIMITS[0], MONTH_LIMITS[1]))
add('Line between two days on the tick marks', lines([A], UNEVEN), limited(MID, march(3), march(8)))
add('Table between two days', bars([A], UNEVEN), limited(date_axes(ticks='out'), march(2), march(8)) + table())
add('Smoothed line between two days', lines([A], UNEVEN).replace('<c:smooth val="0"/>', '<c:smooth val="1"/>'), limited(date_axes(ticks='out'), march(3), march(8)))
add('Reversed dates between two days', lines([A], UNEVEN), limited(date_axes(ticks='out'), march(3), march(8)).replace('"minMax"', '"maxMin"', 1))
add('Limits without dates between them', lines([A], UNEVEN), limited(date_axes(ticks='out'), march(7), march(9)))
for name, kind in (('Linear', '<c:trendlineType val="linear"/>'), ('Square', '<c:trendlineType val="poly"/><c:order val="2"/>'),
                   ('Exponential', '<c:trendlineType val="exp"/>'), ('Logarithmic', '<c:trendlineType val="log"/>'),
                   ('Average', '<c:trendlineType val="movingAvg"/><c:period val="2"/>'),
                   ('Forecast', '<c:trendlineType val="linear"/><c:forward val="2"/><c:backward val="1"/>')):
    add(name + ' trend by date', trend(kind, UNEVEN), date_axes(ticks='out'))
add('Linear trend over months', trend('<c:trendlineType val="linear"/>', MONTHS), date_axes(code='mmm yyyy', ticks='out'))
add('Forecast over months', trend('<c:trendlineType val="linear"/><c:forward val="2"/><c:backward val="1"/>', MONTHS), date_axes(code='mmm yyyy', ticks='out'))
add('Forecast beyond stored limits', trend('<c:trendlineType val="linear"/><c:forward val="2"/><c:backward val="1"/>', UNEVEN), limited(date_axes(ticks='out'), None, march(16)))
add('Linear trend on columns', trend('<c:trendlineType val="linear"/>', UNEVEN, bars), date_axes(ticks='out'))
add('Linear trend between two days', trend('<c:trendlineType val="linear"/>', UNEVEN), limited(date_axes(ticks='out'), march(3), march(8)))

NEGATIVE = [4, -3, 6, -5, 2, -1]


def inverted(properties):
    return bars([NEGATIVE], SIX).replace('<c:invertIfNegative val="0"/>', properties + '<c:invertIfNegative val="1"/>')


add('Inverted bars without a fill', inverted('<c:spPr><a:noFill/></c:spPr>'))
add('Inverted bars with an outline only', inverted('<c:spPr><a:noFill/><a:ln w="19050"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln></c:spPr>'))

add('Inverted bars without a fill and a stored colour', inverted('<c:spPr><a:noFill/></c:spPr>').replace('</c:ser>',
    '<c:extLst><c:ext uri="{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:invertSolidFillFmt>'
    '<c14:spPr><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></c14:spPr></c14:invertSolidFillFmt></c:ext></c:extLst></c:ser>'))


def regroup(first, second):
    """Numbers the series of the second group after those of the first."""
    count = first.count('<c:ser>')
    for index in reversed(range(second.count('<c:ser>'))):
        second = second.replace('<c:idx val="%d"/><c:order val="%d"/>' % (index, index), '<c:idx val="%d"/><c:order val="%d"/>' % (index + count, index + count))
    return first + second


C, D = [10, 12, 9, 11, 10, 12], [3, 7, 5, 2, 4, 6]
add('Bars of the second line group', regroup(lines([C], SIX), lines([A, D], SIX, tail=UP_DOWN)))
add('Bars of both line groups', regroup(lines([C, A], SIX, tail=UP_DOWN), lines([D, B], SIX, tail=UP_DOWN.replace('"150"', '"400"'))))
add('High-low lines of the first group', regroup(lines([A, D], SIX, tail='<c:hiLowLines/>'), lines([C, [1] * 6], SIX)))
add('High-low and drop lines of the second group', regroup(lines([C], SIX), lines([A, D], SIX, tail='<c:dropLines/><c:hiLowLines/>')))

STACKED = bars([[4, 6, 3, 9, 8, 2], [3, 5, 4, 6, 7, 3]], SIX, grouping='stacked').replace('<c:axId', '<c:serLines/><c:axId', 1)
add('Series lines beyond the maximum', STACKED, limited(g.axes(), None, 10, axis=2))
add('Series lines below the minimum', STACKED, limited(g.axes(), 5, None, axis=2))
# Names, gridlines, trendlines and tables in arrangements that the first deck leaves out
def mid_category(axes):
    return axes.replace('<c:crossBetween val="between"/>', '<c:crossBetween val="midCat"/>')


def minor_lines(axes):
    lines_of = '<c:%sGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln></c:spPr></c:%sGridlines>'
    return axes.replace('<c:numFmt', lines_of % ('major', 'C00000', 'major') + lines_of % ('minor', '156082', 'minor') + '<c:numFmt', 1)


def step(major, major_unit, minor, minor_unit, base='days'):
    return ('<c:baseTimeUnit val="%s"/><c:majorUnit val="%d"/><c:majorTimeUnit val="%s"/><c:minorUnit val="%d"/><c:minorTimeUnit val="%s"/>'
            % (base, major, major_unit, minor, minor_unit))


def table_text(body='<a:bodyPr/>', style='<a:lstStyle/>'):
    return table(paint='<c:txPr>%s%s<a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>' % (body, style))


add('Two levels drawn as one in bars', bars([EIGHT], HALVES, direction='bar'), level_axes('l', 'b', plain=1))
add('Three levels drawn as one in bars', bars([EIGHT], REGIONS, direction='bar'), level_axes('l', 'b', plain=1))
add('Two levels in bars on the tick marks', bars([EIGHT], HALVES, direction='bar'), mid_category(level_axes('l', 'b')))
add('Minor gridlines of days', lines([A], UNEVEN), minor_lines(date_axes(ticks='out')))
add('Minor gridlines every second day', lines([A], UNEVEN), minor_lines(date_axes(units=step(7, 'days', 2, 'days'), ticks='out')))
add('Minor gridlines of months', bars([A], MONTHS), minor_lines(date_axes(code='mmm yyyy', ticks='out')))
add('Minor gridlines between quarters', lines([A], MONTHS), minor_lines(date_axes(units=step(3, 'months', 1, 'months', 'months'), code='mmm yyyy', ticks='out')))
add('Minor gridlines of a year in days', lines([wave(200)], every(200, 1)), minor_lines(date_axes(ticks='out')))
HALF_MONTHS = dates([day(2024, 1, 15), day(2024, 3, 15), day(2024, 6, 20)], 'mmm yyyy')
add('Linear trend between the middles of months', lines([[2, 4, 7]], HALF_MONTHS).replace('<c:cat>', TREND % '<c:trendlineType val="linear"/>' + '<c:cat>', 1), date_axes(code='mmm yyyy', ticks='out'))
add('Linear trend between the ends of years', trend('<c:trendlineType val="linear"/>', YEARS), date_axes(code='yyyy', ticks='out'))
OUTLINED = area([A], UNEVEN).replace('<c:cat>', '<c:spPr><a:solidFill><a:srgbClr val="F2AA84"/></a:solidFill><a:ln w="28575"><a:solidFill><a:srgbClr val="156082"/></a:solidFill></a:ln></c:spPr><c:cat>', 1)
add('Outlined area', OUTLINED, date_axes(ticks='out'))
add('Outlined area between two days', OUTLINED, limited(date_axes(ticks='out'), march(4), march(12)))
LOGARITHMIC = g.axes().replace('<c:orientation val="minMax"/>', '<c:logBase val="10"/><c:orientation val="minMax"/>').replace('<c:logBase val="10"/>', '', 1)
add('Table under a logarithmic axis', bars([[20, 0, 300, -5, 40, 1000]], SIX), LOGARITHMIC + table())
add('Table with turned text', bars([A, B], SIX), g.axes() + table_text('<a:bodyPr rot="-5400000" vert="horz"/>'))
add('Table with a list style', bars([A, B], SIX), g.axes() + table_text(style='<a:lstStyle><a:lvl1pPr><a:defRPr sz="1400" b="1"/></a:lvl1pPr></a:lstStyle>'))


# Charts that count their dates from 1904
def add_1904(title, group, axes):
    add(title, group, axes)
    name, chart, *rest = g.SLIDES[-1]
    g.SLIDES[-1] = (name, chart.replace('<c:date1904 val="0"/>', '<c:date1904 val="1"/>'), *rest)


def since_1904(*days, code='m/d/yyyy'):
    return dates([number - 1462 for number in days], code)


MARCH_1904 = since_1904(*(march(n) for n in (1, 2, 3, 6, 10, 15)))
add_1904('Both ends of March from 1904', bars([[3, 5, 4]], since_1904(march(1), march(31), day(2024, 5, 1))), date_axes(units='<c:baseTimeUnit val="months"/>', code='mmm yyyy', ticks='out'))
add_1904('Trend between two days from 1904', trend('<c:trendlineType val="linear"/>', MARCH_1904), limited(date_axes(ticks='out'), march(3) - 1462, march(8) - 1462))
add_1904('Table under dates from 1904', bars([A], MARCH_1904), date_axes() + table())
add_1904('Names from 1904', bars([A], MARCH_1904), g.axes().replace('formatCode="General" sourceLinked="1"', 'formatCode="m/d/yyyy" sourceLinked="0"', 1))
CROSSED = date_axes(ticks='out').rsplit('<c:crosses val="autoZero"/>', 1)
add_1904('Value axis crossing at a day from 1904', lines([A], MARCH_1904), ('<c:crossesAt val="%d"/>' % (march(6) - 1462)).join(CROSSED))
# Nested names drawn as one beside bars, when the first name of a group is left out or empty
THIRDS = levels([str(2015 + index // 7) if index % 7 == 0 else None for index in range(28)], ['Q%d' % (index + 1) for index in range(28)])
add('28 categories drawn as one in bars', bars([wave(28)], THIRDS, direction='bar'), level_axes('l', 'b', plain=1))
UNNAMED = levels(['2023', None, None, '2024', None, None], ['Q1', 'Q2', 'Q3', None, 'Q2', 'Q3'])
add('Group without a first name in bars', bars([A], UNNAMED, direction='bar'), level_axes('l', 'b', plain=1))

# Dates from 1904 as values, nested names on the far side of the plot, and a smoothed line that turns back before its first date
VALUE_LABELS = ('<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/>'
                '<c:showBubbleSize val="0"/></c:dLbls>')
DAYS_1904 = [number - 1462 for number in (day(2024, 3, 1), day(2024, 3, 20), day(2024, 4, 10))]
add_1904('Dates from 1904 as values', bars([DAYS_1904], strings(['A', 'B', 'C']), code='m/d/yyyy').replace('<c:cat>', VALUE_LABELS + '<c:cat>'),
         limited(g.axes(), DAYS_1904[0] - 10, DAYS_1904[2] + 10, axis=2) + table())


def far(axes):
    return axes.replace('<c:tickLblPos val="nextTo"/>', '<c:tickLblPos val="high"/>', 1)


add('Three levels in bars on the far side', bars([EIGHT], REGIONS, direction='bar'), far(level_axes('l', 'b')))
add('Three levels on the far side', bars([EIGHT], REGIONS), far(level_axes()))
add('Two levels drawn as one on the far side', bars([EIGHT], HALVES), far(level_axes(plain=1)))
add('Smoothed line with uneven dates', lines([[2, 9, 4]], dates([day(2024, 1, 1), day(2024, 1, 2), day(2024, 4, 10)])).replace('<c:smooth val="0"/>', '<c:smooth val="1"/>'),
    date_axes(ticks='out'))

g.build_presentation(HERE / 'axis-limits.pptx')
