"""Reproduce the waterfall charts using the package writer of the AutomaticColors fixtures."""
import importlib.util
import io
import re
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('automatic_colors', HERE.parent / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)

CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex'
MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
CX1 = 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex'
STEPS = [('Start', 100), ('Sales', 20), ('Services', 50), ('Returns', -40), ('Other', 130), ('Costs', -60), ('End', 200)]
CROSSING = [('Start', 50), ('Costs', -80), ('More', -30), ('Sales', 90), ('Costs', -60), ('End', -30)]


def fill(color):
    return '<cx:spPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill></cx:spPr>' % color


def line(color, points=1.5):
    return '<cx:spPr><a:ln w="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln></cx:spPr>' % (points * 12700, color)


def text(size, color='C00000'):
    return ('<cx:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:defRPr></a:pPr>'
            '<a:endParaRPr lang="en-US" sz="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:endParaRPr></a:p></cx:txPr>'
            % (size * 100, color, size * 100, color))


def labels(position='outEnd', extra='', shown=(0, 0, 1)):
    return ('<cx:dataLabels%s>%s<cx:visibility seriesName="%d" categoryName="%d" value="%d"/></cx:dataLabels>'
            % ((' pos="%s"' % position if position else '', extra) + shown))


def layout(subtotals=None, connectors=None):
    visibility = '' if connectors is None else '<cx:visibility connectorLines="%d"/>' % connectors
    totals = '' if subtotals is None else '<cx:subtotals>%s</cx:subtotals>' % ''.join('<cx:idx val="%d"/>' % i for i in subtotals)
    return '<cx:layoutPr>%s%s</cx:layoutPr>' % (visibility, totals)


def data(index, points, number_format='General'):
    names = ''.join('<cx:pt idx="%d">%s</cx:pt>' % (i, name) for i, (name, _) in enumerate(points) if name is not None)
    values = ''.join('<cx:pt idx="%d">%s</cx:pt>' % (i, value) for i, (_, value) in enumerate(points) if value is not None)
    last, letter = len(points) + 1, 'BCD'[index]
    return ('<cx:data id="%d"><cx:strDim type="cat"><cx:f>Sheet1!$A$2:$A$%d</cx:f><cx:lvl ptCount="%d">%s</cx:lvl></cx:strDim>'
            '<cx:numDim type="val"><cx:f>Sheet1!$%s$2:$%s$%d</cx:f><cx:lvl ptCount="%d" formatCode="%s">%s</cx:lvl></cx:numDim></cx:data>'
            % (index, last, len(points), names, letter, letter, last, len(points), number_format, values))


def series(index, content):
    return ('<cx:series layoutId="waterfall" uniqueId="{00000000-0000-4000-8000-00000000000%d}"><cx:tx><cx:txData><cx:f>Sheet1!$%s$1</cx:f>'
            '<cx:v>Series %d</cx:v></cx:txData></cx:tx>%s</cx:series>' % (index, 'BCD'[index], index + 1, content))


def axes(gap='0.5', category='<cx:tickLabels/>', scaling='<cx:valScaling/>', value='<cx:majorGridlines/><cx:tickLabels/>', hidden=''):
    return ('<cx:axis id="0"><cx:catScaling gapWidth="%s"/>%s</cx:axis><cx:axis id="1"%s>%s%s</cx:axis>' % (gap, category, hidden, scaling, value))


def add(name, points=STEPS, before=None, after=None, axis=None, legend='t', title='Chart title', number_format='General',
        second=None, plot='', area='', style=None):
    before = labels() if before is None else before
    after = layout([0, len(points) - 1]) if after is None else after
    content = '%s<cx:dataId val="%d"/>%s'
    chart = g.XML_HEADER + (
        '<cx:chartSpace xmlns:a="%s" xmlns:r="%s" xmlns:cx="%s"><cx:chartData><cx:externalData r:id="rId3" cx:autoUpdate="0"/>%s%s</cx:chartData><cx:chart>%s<cx:plotArea><cx:plotAreaRegion>%s%s%s'
        '</cx:plotAreaRegion>%s</cx:plotArea>%s</cx:chart>%s</cx:chartSpace>' % (
            g.NS_A, g.NS_R, CX, data(0, points, number_format), data(1, second) if second else '',
            '<cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>%s</cx:v></cx:txData></cx:tx></cx:title>' % title if title else '',
            '<cx:plotSurface>%s</cx:plotSurface>' % plot if plot else '',
            series(0, content % (before, 0, after)), series(1, content % (before, 1, after)) if second else '',
            axes() if axis is None else axis,
            '<cx:legend pos="%s" align="ctr" overlay="0"/>' % legend if legend else '', area))
    g.SLIDES.append((name, chart, style or STYLE, COLORS))


COLORS = g.XML_HEADER + (
    '<cs:colorStyle xmlns:cs="%s" xmlns:a="%s" meth="cycle" id="10">%s<cs:variation/></cs:colorStyle>'
    % (g.NS_CS, g.NS_A, ''.join('<a:schemeClr val="accent%d"/>' % i for i in range(1, 7))))


def charts():
    add('Totals, labels and legend')
    add('No totals', after=layout([]))
    add('No layout', before='', after='', legend=None, title=None)
    add('Below zero', CROSSING)
    add('Connector lines off', after=layout([0, 6], 0), legend='b')
    add('Connector lines on, no gap', after=layout([0, 6], 1), axis=axes('0'), legend='r')
    add('Total differs from the sum', [('Start', 100), ('Up', 30), ('Total', 90), ('Down', -20), ('End', 150)], after=layout([2, 4]), legend='l')
    add('Series and point colours', before=fill('7030A0') + '<cx:dataPt idx="1">%s</cx:dataPt><cx:dataPt idx="3">%s</cx:dataPt>' % (
        fill('00B050'), fill('FFC000')) + labels())
    add('Points coloured by kind', before=''.join('<cx:dataPt idx="%d">%s</cx:dataPt>' % (i, fill(c)) for i, c in enumerate(
        ['404040', '00B050', '00B050', 'C00000', '00B050', 'C00000', '404040'])) + labels())
    add('Series line', before=line('C00000') + labels())
    for position in ('inEnd', 'ctr', 'inBase', None):
        add('Labels %s' % position, before=labels(position))
    add('Label text, number format and one hidden', before=labels('outEnd', '<cx:numFmt formatCode="$#,##0.0" sourceLinked="0"/>' + text(12)
        ).replace('</cx:dataLabels>', '<cx:dataLabelHidden idx="2"/></cx:dataLabels>'))
    add('Names in labels', before=labels(shown=(1, 1, 1)))
    add('Names in labels, separator', before=labels(shown=(0, 1, 1)).replace('</cx:dataLabels>', '<cx:separator>; </cx:separator></cx:dataLabels>'))
    add('Source number format', number_format='#,##0.00')
    add('Axis limits and format', axis=axes(scaling='<cx:valScaling max="320" min="40" majorUnit="70"/>',
        value='<cx:majorGridlines/><cx:majorTickMarks type="out"/><cx:tickLabels/><cx:numFmt formatCode="0.0" sourceLinked="0"/>'))
    add('Axis titles, lines and text', axis=axes(
        category='<cx:title><cx:tx><cx:txData><cx:v>Steps</cx:v></cx:txData></cx:tx></cx:title><cx:majorTickMarks type="out"/><cx:tickLabels/>'
                 + line('0070C0', 2) + text(12, '0070C0'),
        value='<cx:title><cx:tx><cx:txData><cx:v>Amount</cx:v></cx:txData></cx:tx></cx:title><cx:majorGridlines>%s</cx:majorGridlines>'
              '<cx:minorGridlines/><cx:tickLabels/>%s%s' % (line('00B050'), line('0070C0', 2), text(12, '0070C0'))))
    add('Hidden value axis', axis=axes(hidden=' hidden="1"'))
    add('Large start, small steps', [('Start', 1000), ('Up', 5), ('Down', -3), ('Up', 4), ('End', 1006)])
    add('Fractions', [('A', 0.12), ('B', 0.05), ('C', -0.31), ('D', 0.02)], after=layout([]))
    add('Falling only', [('A', -5), ('B', -7), ('C', -4)], after=layout([]))
    add('Missing value and name', [('A', 10), ('B', None), (None, 5), ('D', -4), ('E', 0), ('F', 6)], after=layout([]))
    add('Many long names', [('Quarterly result %d' % i, 12 if i % 3 else -9) for i in range(16)], after=layout([]))
    add('Two series', second=[('Start', 60), ('Sales', -20), ('Services', 30), ('Returns', 10), ('Other', 40), ('Costs', -30), ('End', 90)])
    add('Plot and chart area', plot=fill('FFF2CC'), area=fill('E2EFDA'))
    add('Red style text', style=re.sub('<cs:fontRef idx="minor">.*?</cs:fontRef>', '<cs:fontRef idx="minor"><a:srgbClr val="FF0000"/></cs:fontRef>', STYLE, flags=re.S))


def cells(chart):
    """The cells that the formulas of a chart refer to."""
    cells = {}
    for column, kind, points in re.findall(r'<cx:f>Sheet1!\$([A-D])\$2:.*?</cx:f><cx:lvl ptCount="\d+"( formatCode="[^"]*")?>(.*?)</cx:lvl>', chart):
        for index, value in re.findall(r'<cx:pt idx="(\d+)">(.*?)</cx:pt>', points):
            cells[(int(index) + 2, column)] = ('num' if kind else 'str', value)
    for column, name in re.findall(r'<cx:f>Sheet1!\$([A-D])\$1</cx:f><cx:v>(.*?)</cx:v>', chart):
        cells[(1, column)] = ('str', name)
    return cells


def workbook(chart):
    """The embedded workbook of a chart."""
    strings = []
    sheet = re.sub('<drawing [^>]*/>', '', g.sheet_xml(cells(chart), strings))
    main = 'application/vnd.openxmlformats-officedocument.spreadsheetml.%s+xml'
    space = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="%s"' % g.NS_R
    data = io.BytesIO()
    with zipfile.ZipFile(data, 'w') as package:
        g.write(package, '[Content_Types].xml', g.content_types([('/xl/workbook.xml', main % 'sheet.main'),
            ('/xl/worksheets/sheet1.xml', main % 'worksheet'), ('/xl/sharedStrings.xml', main % 'sharedStrings')]))
        g.write(package, '_rels/.rels', g.relationships([('rId1', g.REL + '/officeDocument', 'xl/workbook.xml')]))
        g.write(package, 'xl/workbook.xml', g.XML_HEADER + '<workbook %s><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>' % space)
        g.write(package, 'xl/_rels/workbook.xml.rels', g.relationships([('rId1', g.REL + '/worksheet', 'worksheets/sheet1.xml'),
                                                                      ('rId2', g.REL + '/sharedStrings', 'sharedStrings.xml')]))
        g.write(package, 'xl/worksheets/sheet1.xml', sheet)
        g.write(package, 'xl/sharedStrings.xml', g.XML_HEADER + '<sst %s>%s</sst>' % (
            space, ''.join('<si><t>%s</t></si>' % value for value in strings)))
    return data.getvalue()


def add_parts(package, folder, number, style, colors, overrides):
    """Adds the workbook, style and colours of a chart. PowerPoint does not open an Office 2016 chart without them."""
    names = ['style%d.xml' % number, 'colors%d.xml' % number]
    for name, content, kind in zip(names, (style, colors), (g.CT_CHART_STYLE, g.CT_CHART_COLORS)):
        g.write(package, '%s/%s' % (folder, name), content)
        overrides.append(('/%s/%s' % (folder, name), kind))
    book = 'ppt/embeddings/workbook%d.xlsx' % number
    overrides.append(('/' + book, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'))
    package.writestr(zipfile.ZipInfo(book, g.STAMP), workbook(g.SLIDES[number - 1][1]))
    g.write(package, '%s/_rels/chart%d.xml.rels' % (folder, number), g.relationships([
        ('rId1', g.REL_CHART_STYLE, names[0]), ('rId2', g.REL_CHART_COLORS, names[1]),
        ('rId3', g.REL + '/package', '../embeddings/workbook%d.xlsx' % number)]))


def frame(position='<a:off x="914400" y="800100"/><a:ext cx="7315200" cy="4114800"/>'):
    return ('<mc:AlternateContent xmlns:mc="%s"><mc:Choice xmlns:cx1="%s" Requires="cx1"><p:graphicFrame><p:nvGraphicFramePr>'
            '<p:cNvPr id="3" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>%s</p:xfrm>'
            '<a:graphic><a:graphicData uri="%s"><cx:chart xmlns:cx="%s" r:id="rId2"/></a:graphicData></a:graphic></p:graphicFrame></mc:Choice>'
            '<mc:Fallback/></mc:AlternateContent>' % (MC, CX1, position, CX, CX))


def patch():
    """Turns the classic chart parts of the shared writer into Office 2016 chart parts."""
    g.CT_CHART = 'application/vnd.ms-office.chartex+xml'
    g.chart_frame = frame
    g.add_chart_style_parts = add_parts
    plain = g.relationships
    g.relationships = lambda items: plain([(i, 'http://schemas.microsoft.com/office/2014/relationships/chartEx'
                                            if kind == g.REL + '/chart' else kind, target) for i, kind, target in items])


if __name__ == '__main__':
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE
    # New Office 2016 charts have smaller text than classic ones.
    STYLE = re.sub('sz="(1862|1197|1330)"', lambda size: 'sz="%d"' % (1400 if size[1] == '1862' else 900),
                   (HERE.parent / 'AutomaticColors' / 'chart-style-201.xml').read_text())
    patch()
    g.SLIDES = []
    charts()
    g.build_presentation(folder / 'waterfall.pptx')
    print(len(g.SLIDES))
