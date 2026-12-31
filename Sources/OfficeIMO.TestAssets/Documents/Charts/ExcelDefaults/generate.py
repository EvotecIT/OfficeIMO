"""Write workbooks whose charts leave sizes, limits, legends and layout to Excel, with the chart helpers of the other fixtures."""
import importlib.util
import re
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
CHARTS = HERE.parent


def load(name):
    spec = importlib.util.spec_from_file_location(name.lower(), CHARTS / name / 'generate.py')
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def helpers(name, end, more=''):
    """The functions of a generator that builds its files when it is imported, without its charts."""
    path = CHARTS / name / 'generate.py'
    found = {'__file__': str(path), '__name__': name.lower()}
    argv, sys.argv = sys.argv, sys.argv[:1]
    exec(compile(path.read_text().split(end)[0] + more, str(path), 'exec'), found)
    sys.argv = argv
    return found


fills = load('Fills')
g = fills.g
bubble = helpers('BubbleAxes', '# Automatic scales')
label = helpers('BubbleLabels', '# What a label shows')
axis = helpers('AxisDefaults', '# Charts without a category source')
modern = load('Office2016')
w = modern.w
w.STYLE = re.sub('sz="(1862|1197|1330)"', lambda size: 'sz="%d"' % (1400 if size[1] == '1862' else 900),
                 (CHARTS / 'AutomaticColors' / 'chart-style-201.xml').read_text())

IDS = '<c:axId val="5001"/><c:axId val="5002"/>'
STANDARD = (360, 216)
CX2 = modern.CX2
MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
CT = 'application/vnd.openxmlformats-officedocument.%s+xml'


class Chart:
    def __init__(self, title, xml, size=STANDARD, sheet='Data', hidden=(), modern=False):
        self.title, self.xml, self.size, self.sheet, self.hidden, self.modern = title, xml, size, sheet, hidden, modern


PAGES = []


def page(name, columns=2):
    PAGES.append((name, columns, []))


def add(title, group, axes_xml=None, legend=False, size=STANDARD, change=lambda xml: xml):
    PAGES[-1][2].append(Chart(title, change(g.chart_xml(title, group, g.axes() if axes_xml is None else axes_xml, legend=legend)), size))


def untitled(xml):
    return re.sub('<c:title>.*?</c:title><c:autoTitleDeleted val="0"/>', '<c:autoTitleDeleted val="1"/>', xml, count=1, flags=re.S)


# Workbook cells

FORMULA = re.compile(r"Sheet1!\$([A-Z])\$(\d+)(?::\$([A-Z])\$(\d+))?")
POINT = re.compile(r'<cx:pt idx="(\d+)">(.*?)</cx:pt>')


def modern_cells(xml):
    """The cells behind the formulas of an Office 2016 chart; nested names lie in several columns with the innermost at the right."""
    found = {}
    for kind, last, body in re.findall(r'<cx:(str|num)Dim [^>]*><cx:f>Sheet1!\$[A-Z]\$\d+:\$([A-Z])\$\d+</cx:f>(.*?)</cx:(?:str|num)Dim>', xml, re.S):
        for level, points in enumerate(re.findall('<cx:lvl[^>]*>(.*?)</cx:lvl>', body, re.S)):
            for index, value in POINT.findall(points):
                found[(int(index) + 2, chr(ord(last) - level))] = (kind, value)
    for column, name in re.findall(r'<cx:f>Sheet1!\$([A-Z])\$1</cx:f><cx:v>(.*?)</cx:v>', xml):
        found[(1, column)] = ('str', name)
    return found


def moved(xml, sheet, rows):
    def cell(match):
        first, row, last, end = match.groups()
        return "%s!$%s$%d" % (sheet, first, int(row) + rows) + (':$%s$%d' % (last, int(end) + rows) if last else '')
    return FORMULA.sub(cell, xml)


def frame(number, chart, left, top):
    """An anchor in columns of 54 pixels, which Calibri 11 gives, and rows of 15 points with the exact size of the chart."""
    width, height = (round(value * 12700) for value in chart.size)
    uri = w.CX if chart.modern else g.NS_C
    reference = ('<cx:chart xmlns:cx="%s" r:id="rId%d"/>' if chart.modern else '<c:chart xmlns:c="%s" r:id="rId%d"/>') % (uri, number)
    body = ('<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="%d" name="%s"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
            '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="%s">%s</a:graphicData></a:graphic></xdr:graphicFrame>'
            % (number + 1, chart.title, uri, reference))
    if chart.modern:
        prefix, namespace = ('cx2', CX2) if 'layoutId="funnel"' in chart.xml else ('cx1', w.CX1)
        body = ('<mc:AlternateContent xmlns:mc="%s"><mc:Choice xmlns:%s="%s" Requires="%s">%s</mc:Choice><mc:Fallback><xdr:sp macro="" textlink="">'
                '<xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p>'
                '<a:r><a:rPr lang="en-US"/><a:t>This chart needs Excel 2016 or later.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent>'
                % (w.MC, prefix, namespace, prefix, body, width, height))
    return ('<xdr:oneCellAnchor><xdr:from><xdr:col>%d</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>%d</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
            '<xdr:ext cx="%d" cy="%d"/>%s<xdr:clientData/></xdr:oneCellAnchor>' % (left, top, width, height, body))


def sheet_xml(cells, strings, hidden=(), filters=None, hidden_column=False):
    xml = re.sub('<pageSetup .*/>', '<pageSetup paperSize="9" orientation="landscape"/>', g.sheet_xml(cells, strings))
    for row in hidden:
        xml = xml.replace('<row r="%d">' % row, '<row r="%d" hidden="1">' % row)
    if hidden_column:
        xml = xml.replace('<sheetData>', '<cols><col min="1" max="1" width="9" hidden="1" customWidth="1"/></cols><sheetData>')
    if filters:
        reference, values = filters
        xml = xml.replace('</sheetData>', '</sheetData><autoFilter ref="%s"><filterColumn colId="0"><filters>%s</filters></filterColumn></autoFilter>'
                          % (reference, ''.join('<filter val="%s"/>' % value for value in values)))
    return xml


def chart_sheet():
    return g.XML_HEADER + (
        '<worksheet xmlns="%s" xmlns:r="%s"><sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
        '<cols><col min="1" max="40" width="7.7109375" customWidth="1"/></cols><sheetData/><pageMargins left="0.4" right="0.4" top="0.4" bottom="0.4" header="0.2" footer="0.2"/>'
        '<pageSetup paperSize="9" orientation="landscape"/><drawing r:id="rId1"/></worksheet>' % (MAIN, g.NS_R))


def build(path, filters=None):
    data, starts, hidden = {}, {}, {}
    overrides = [('/xl/workbook.xml', CT % 'spreadsheetml.sheet.main'), ('/xl/styles.xml', CT % 'spreadsheetml.styles'),
                 ('/xl/sharedStrings.xml', CT % 'spreadsheetml.sharedStrings'), ('/xl/theme/theme1.xml', CT % 'theme')]
    workbook_rels = [('rId1', g.REL + '/styles', 'styles.xml'), ('rId2', g.REL + '/theme', 'theme/theme1.xml'), ('rId3', g.REL + '/sharedStrings', 'sharedStrings.xml')]
    strings, sheets, number = [], [], 0
    with zipfile.ZipFile(path, 'w') as package:
        def sheet(name, xml):
            index = len(sheets) + 1
            sheets.append(name)
            overrides.append(('/xl/worksheets/sheet%d.xml' % index, CT % 'spreadsheetml.worksheet'))
            workbook_rels.append(('rId%d' % (index + 3), g.REL + '/worksheet', 'worksheets/sheet%d.xml' % index))
            g.write(package, 'xl/worksheets/sheet%d.xml' % index, xml)
            return index

        for name, columns, charts in PAGES:
            index = sheet(name, chart_sheet())
            anchors, relations, left, top, low = '', [], 0, 0, 0
            for place, chart in enumerate(charts, 1):
                number += 1
                shared = chart.sheet == 'Filtered'
                start = 0 if shared else starts.get(chart.sheet, 0)
                cells = modern_cells(chart.xml) if chart.modern else g.worksheet_cells(chart.xml)
                target = data.setdefault(chart.sheet, {})
                target.update({(row + start, column): value for (row, column), value in cells.items()})
                hidden.setdefault(chart.sheet, set()).update(row + start for row in chart.hidden)
                if cells:
                    starts[chart.sheet] = start + max(row for row, _ in cells) + 1
                folder, kind = 'xl/charts', ('chartEx' if chart.modern else 'chart')
                part = '%s/%s%d.xml' % (folder, kind, number)
                overrides.append(('/' + part, 'application/vnd.ms-office.chartex+xml' if chart.modern else g.CT_CHART))
                relations.append(('rId%d' % place, 'http://schemas.microsoft.com/office/2014/relationships/chartEx' if chart.modern else g.REL + '/chart',
                                  '../charts/%s%d.xml' % (kind, number)))
                g.write(package, part, moved(chart.xml, chart.sheet, start))
                own = []
                if chart.modern:
                    for id, text, stem, content, relation in (('rId1', w.STYLE, 'style', g.CT_CHART_STYLE, g.REL_CHART_STYLE), ('rId2', w.COLORS, 'colors', g.CT_CHART_COLORS, g.REL_CHART_COLORS)):
                        g.write(package, '%s/%s%d.xml' % (folder, stem, number), text)
                        overrides.append(('/%s/%s%d.xml' % (folder, stem, number), content))
                        own.append((id, relation, '%s%d.xml' % (stem, number)))
                if 'r:embed="rId9"' in chart.xml:
                    own.append(('rId9', g.REL + '/image', '../media/image1.png'))
                if own:
                    g.write(package, '%s/_rels/%s%d.xml.rels' % (folder, kind, number), g.relationships(own))
                anchors += frame(place, chart, left, top)
                low = max(low, top + int(chart.size[1] // 15) + 1)
                left += int(chart.size[0] // 40.5) + 1
                if place % columns == 0:
                    left, top = 0, low
            g.write(package, 'xl/worksheets/_rels/sheet%d.xml.rels' % index, g.relationships([('rId1', g.REL + '/drawing', '../drawings/drawing%d.xml' % index)]))
            overrides.append(('/xl/drawings/drawing%d.xml' % index, CT % 'drawing'))
            g.write(package, 'xl/drawings/drawing%d.xml' % index, g.XML_HEADER + (
                '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="%s" xmlns:r="%s">%s</xdr:wsDr>' % (g.NS_A, g.NS_R, anchors)))
            g.write(package, 'xl/drawings/_rels/drawing%d.xml.rels' % index, g.relationships(relations))
        defined = ''
        for name, cells in data.items():
            own = filters if name == 'Filtered' else None
            index = sheet(name, sheet_xml(cells, strings, hidden[name], own, name == 'NoNames').replace('<drawing r:id="rId1"/>', ''))
            if own:
                defined = ('<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="%d" hidden="1">%s!%s</definedName></definedNames>'
                           % (index - 1, name, re.sub('([A-Z])([0-9]+)', r'$\1$\2', own[0])))
        if any('r:embed="rId9"' in chart.xml for _, _, charts in PAGES for chart in charts):
            package.writestr(zipfile.ZipInfo('xl/media/image1.png', g.STAMP), fills.IMAGE)
        g.write(package, '[Content_Types].xml', g.content_types(overrides))
        g.write(package, '_rels/.rels', g.relationships([('rId1', g.REL + '/officeDocument', 'xl/workbook.xml')]))
        g.write(package, 'xl/workbook.xml', g.XML_HEADER + '<workbook xmlns="%s" xmlns:r="%s"><sheets>%s</sheets>%s</workbook>' % (MAIN, g.NS_R, ''.join(
            '<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (name, i, i + 3) for i, name in enumerate(sheets, 1)), defined))
        g.write(package, 'xl/_rels/workbook.xml.rels', g.relationships(workbook_rels))
        g.write(package, 'xl/styles.xml', STYLES)
        g.write(package, 'xl/sharedStrings.xml', g.XML_HEADER + '<sst xmlns="%s">%s</sst>' % (MAIN, ''.join('<si><t>%s</t></si>' % value for value in strings)))
        g.write(package, 'xl/theme/theme1.xml', g.THEME)
    print(Path(path).name, 'charts', number)
    for index, (name, _, charts) in enumerate(PAGES, 1):
        print(index, name, '|', '; '.join(chart.title for chart in charts))
    PAGES.clear()


STYLES = g.XML_HEADER + (
    '<styleSheet xmlns="%s"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>'
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>' % MAIN)


def bubbles():
    numbers, series, group, chart, points, plain = (bubble[name] for name in ('numbers', 'series', 'bubbles', 'chart', 'points', 'automatic'))
    axes, between, low, log, fixed = (bubble[name] for name in ('axes', 'between', 'low', 'LOG', 'FIXED'))
    labels, linked = label['labels'], label['LINKED']
    three = [1, 4, 9]
    page('Bubble scale')
    for scale in (30, 100, 200, 300):
        add('Scale %d' % scale, chart(scale=scale), fixed)
    page('Bubble frame')
    add('No title', chart(), fixed, change=untitled)
    add('Legend below', chart(), fixed, True)
    add('Two series, size as width', group(series(0) + series(1, '', numbers([1, 3, 5, 7], column='D'), numbers([80, 20, 90, 50], column='E'), numbers([9, 2, 4, 25], column='F')).replace('$B$1', '$E$1'), represents='w'), fixed)
    add('Stored plot area', chart(), fixed, change=lambda xml: untitled(xml).replace('<c:plotArea><c:layout/>',
        '<c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.1"/><c:y val="0.1"/><c:w val="0.5"/><c:h val="0.5"/></c:manualLayout></c:layout>'))
    page('Bubble frame size')
    add('Square', chart(), fixed, size=(216, 216))
    add('Wide', chart(), fixed, size=(486, 144))
    add('Tall', chart(), fixed, size=(216, 288))
    add('Large', chart(), fixed, size=(486, 288))
    page('Bubble axis limits')
    add('Automatic', chart(), plain())
    add('Far from zero', points([100, 104, 108], [1000, 1010, 1020], three), plain())
    add('Logarithmic X', points([2, 20, 200], [30, 60, 40], three), axes(log))
    add('Negative size shown', points([2, 4, 6, 8], [30, 60, 40, 70], [1, -4, 9, 16], negative=1), plain())
    page('Bubble labels')
    add('Value', group(series(0, labels(linked, val=1))), fixed)
    add('Name, X, Y and size', group(series(0, labels(linked, ser=1, cat=1, val=1, size=1))), fixed)
    add('Size in the middle, legend key', group(series(0, labels(linked, 'ctr', size=1, key=1))), fixed)
    add('Above, 14 points', group(series(0, labels(linked, 't', label['run'](1400), ser=1, val=1))), fixed)
    page('Bubble label texts')
    words = 'one two three four five six seven eight nine ten eleven twelve thirteen fourteen'.split()

    def names(texts):
        return group(''.join(series(i, labels(linked, ser=1), numbers([2 + i % 2 * 4]), numbers([92 - i * 84 / (len(texts) - 1)], column='B'), numbers([4], column='C'), text)
                             .replace('$B$1', '$D$%d' % (i + 2)).replace('$2:', '$%d:' % (i + 2)).replace('$2</c:f>', '$%d</c:f>' % (i + 2)) for i, text in enumerate(texts)), scale=30)
    for title, texts, size in (('Longer and longer names', [' '.join(words[:n]) for n in (3, 5, 7, 9, 14)], STANDARD), ('Names without spaces', ['n' * n for n in (12, 20, 28, 40)], STANDARD),
                               ('Longer names, wide', [' '.join(words[:n]) for n in (3, 5, 7, 9, 14)], (720, 216))):
        add(title, names(texts), fixed, size=size)


def legends():
    four = ['North', 'East', 'South', 'West']
    varied = lambda group: group.replace('<c:varyColors val="0"/>', '<c:varyColors val="1"/>')
    straight = lambda group: group.replace('</c:ser>', '<c:smooth val="0"/></c:ser>')
    line = lambda sets: ('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>%s<c:marker val="1"/>%s</c:lineChart>'
                         % (straight(''.join(g.series(i, v, four) for i, v in enumerate(sets))), IDS))
    column = lambda sets, extra='': ('<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>%s<c:gapWidth val="150"/>%s</c:barChart>'
                                     % (''.join(g.series(i, v, four, extra=extra + '<c:invertIfNegative val="0"/>') for i, v in enumerate(sets)), IDS))
    one, two = [[4, 7, 3, 6]], [[4, 7, 3, 6], [5, 2, 6, 3]]
    point = '<c:dPt><c:idx val="1"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></c:spPr></c:dPt>'
    page('Legends of points 1')
    add('Columns, colours by point', varied(column(one)), legend=True)
    add('Columns, one point with a colour', column(one).replace('<c:cat>', point + '<c:cat>'), legend=True)
    add('Two series, colours by point', varied(column(two)), legend=True)
    add('Line, colours by point', varied(line(one)), legend=True)
    page('Legends of points 2')
    add('Bars, colours by point', varied(column(one)).replace('val="col"', 'val="bar"'), g.axes('l', 'b'), legend=True)
    add('Bubbles, colours by point', bubble['varied'](bubble['unfilled'](bubble['chart']())), bubble['automatic'](), legend=True)
    add('Radar, colours by point', varied(radar_group([4, 7, 3, 6], four)), legend=True)
    add('Two rings', g.doughnut_group(2), '', legend=True)
    page('Legends of points 3')
    add('Pie with a missing name and a zero', '<c:pieChart><c:varyColors val="1"/>%s<c:firstSliceAng val="0"/></c:pieChart>' % g.series(0, [4, 0, 3, 6], ['North', 'East', '', 'West']), '', legend=True)
    add('Scatter, colours by point', varied(g.scatter_group(1)), g.axes(scatter=True), legend=True)
    add('Area, colours by point', varied('<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>%s%s</c:areaChart>' % (g.series(0, one[0], four), IDS)), legend=True)
    add('Columns, colours by point, legend at the right', varied(column(one)), legend=True, change=lambda xml: xml.replace('<c:legendPos val="b"/>', '<c:legendPos val="r"/>'))


def logarithms():
    bars, lines, area, names, scaled, scatter, source = (axis[name] for name in ('bars', 'lines', 'area', 'names', 'scaled', 'scatter', 'source'))
    three, log = names(['One', 'Two', 'Three']), scaled(base=10)
    plain = '<c:scaling><c:orientation val="minMax"/></c:scaling>'
    page('Logarithms below 1')
    add('Columns 0.02 0.5 20', bars([[0.02, 0.5, 20]], three), log)
    add('Columns 0.002 0.01 0.05', bars([[0.002, 0.01, 0.05]], three), log)
    add('Line 0.02 0.5 20', lines([[0.02, 0.5, 20]], three), log)
    add('Areas 0.02 0.5 20', area([[0.02, 0.5, 20]], three), log)
    page('Logarithms below 1, more')
    add('Bars 0.02 0.5 20', bars([[0.02, 0.5, 20]], three, 'bar'), scaled(base=10, positions=('l', 'b')))
    add('Scatter, both axes', scatter(source([0.02, 0.5, 20], 'A'), [0.003, 0.04, 0.7]), g.axes(scatter=True).replace(plain, '<c:scaling><c:logBase val="10"/><c:orientation val="minMax"/></c:scaling>'))
    add('Stack across 1', bars([[0.5, 0.2, 3], [5, 40, 1]], three, grouping='stacked'), log)
    add('Stack below 1', bars([[0.01, 0.2, 0.3], [0.05, 0.4, 0.1]], three, grouping='stacked'), log)
    page('Logarithms, limits')
    add('Columns 0.3 0.6 0.9', bars([[0.3, 0.6, 0.9]], three), log)
    add('Base 2', bars([[0.3, 3, 20]], three), scaled(base=2))
    add('Minimum 0.001', bars([[0.02, 0.5, 20]], three), scaled(low=0.001, base=10))
    add('Columns 3 60 400', bars([[3, 60, 400]], three), log)


def limits():
    bars, lines, area, scatter, source, names, scaled = (axis[name] for name in ('bars', 'lines', 'area', 'scatter', 'source', 'names', 'scaled'))
    four, title = names(['North', 'South', 'East', 'West']), lambda kind, values: kind + ' ' + ' '.join(map(str, values))
    sets = axis_sets = ([91, 93, 95, 92], [84, 100, 90, 95], [83, 100, 90, 95], [1000, 1010, 1005, 1002], [-91, -93, -95, -92], [5, 5, 5, 5], [1000000, 1020000, 1015000, 1005000], [0.5, 0.51, 0.505, 0.502])
    for start in (0, 4):
        page('Limits of columns %d' % (start // 4 + 1))
        for values in axis_sets[start:start + 4]:
            add(title('Columns', values), bars([values], four))
    page('Limits of lines')
    for values in (sets[0], sets[1], sets[2], sets[4]):
        add(title('Line', values), lines([values], four))
    page('Limits of other charts')
    add(title('Area', sets[0]), area([sets[0]], four))
    add(title('Bars', sets[0]), bars([sets[0]], four, 'bar'), axis['axes'](positions=('l', 'b')))
    add(title('Scatter', sets[0]), scatter(source(sets[0], 'A'), sets[0]), g.axes(scatter=True))
    add('Stacked columns, close totals', bars([[90, 91, 92, 93], [3, 3, 3, 3]], four, grouping='stacked'))
    spread, heights = [4, 17, 9, 12], (100, 130, 160, 190)
    page('Steps by height 1')
    for height in heights:
        add('Height %d' % height, bars([spread], four), size=(360, height))
    page('Steps by height 2')
    add('Height 250', bars([spread], four), size=(360, 250))
    add('Height 460', bars([spread], four), size=(360, 460))
    page('Steps by width')
    for width in (160, 210, 270):
        add('Width %d' % width, bars([spread], four, 'bar'), axis['axes'](positions=('l', 'b')), size=(width, 216))
    PAGES[-1] = (PAGES[-1][0], 3, PAGES[-1][2])
    for low, high, unit in ((3, None, None), (None, 17, None), (3, None, 5)):
        add('Minimum %s, maximum %s, unit %s' % (low, high, unit), bars([spread], four), scaled(low, high, unit), size=(220, 216))


def radar_group(values, names, style='marker'):
    return '<c:radarChart><c:radarStyle val="%s"/><c:varyColors val="0"/>%s%s</c:radarChart>' % (style, g.series(0, values, names), IDS)


def radars():
    def placed(target, x=0.15, y=0.2, width=0.7, height=0.7):
        return lambda xml: xml.replace('<c:plotArea><c:layout/>', '<c:plotArea><c:layout><c:manualLayout>%s<c:xMode val="edge"/><c:yMode val="edge"/><c:x val="%s"/><c:y val="%s"/>'
                                       '<c:w val="%s"/><c:h val="%s"/></c:manualLayout></c:layout>' % ('<c:layoutTarget val="inner"/>' if target == 'inner' else '', x, y, width, height))
    short, lengthy = ['N', 'E', 'S', 'W', 'C'], ['Northern region', 'Eastern region', 'Southern region', 'Western region', 'Central region']
    five, twelve = [4, 7, 3, 6, 5], [4, 7, 3, 6, 5, 8, 6, 4, 7, 5, 3, 6]
    months = 'January February March April May June July August September October November December'.split()
    page('Radar, automatic')
    add('Short names', radar_group(five, short))
    add('Long names', radar_group(five, lengthy))
    add('Twelve names', radar_group(twelve, months))
    add('Long names, legend', radar_group(five, lengthy), legend=True)
    page('Radar, outer plot area')
    add('Outer, short names', radar_group(five, short), change=placed('outer'))
    add('Outer, long names', radar_group(five, lengthy), change=placed('outer'))
    add('Outer, twelve names', radar_group(twelve, months), change=placed('outer'))
    add('Outer, three names', radar_group([4, 7, 5], lengthy[:3]), change=placed('outer'))
    page('Radar, plot area')
    add('Inner, long names', radar_group(five, lengthy), change=placed('inner'))
    add('Outer, high', radar_group(five, lengthy), change=placed('outer', 0.3, 0.2, 0.4, 0.7))
    add('Outer, flat', radar_group(five, lengthy), change=placed('outer', 0.05, 0.4, 0.9, 0.4))
    add('Outer, 14 points', radar_group(five, lengthy), g.axes().replace('<c:crossAx val="5002"/>', label['run'](1400) + '<c:crossAx val="5002"/>', 1), change=placed('outer'))


def fill_pages():
    for index, (title, xml, _, _) in enumerate(fills.g.SLIDES):
        if index % 4 == 0:
            page('Fills %d' % (index // 4 + 1))
        PAGES[-1][2].append(Chart(title, xml))


# Office 2016 charts

def nested(index, rows, kind='val'):
    """Names from the outermost to the innermost, then the value."""
    depth, last = len(rows[0]) - 1, len(rows) + 1
    letter = 'ABCDEFG'[depth + index]
    levels = ''.join('<cx:lvl ptCount="%d">%s</cx:lvl>' % (len(rows), ''.join('<cx:pt idx="%d">%s</cx:pt>' % (i, row[level]) for i, row in enumerate(rows) if row[level] is not None))
                     for level in reversed(range(depth)))
    return ('<cx:data id="%d"><cx:strDim type="cat"><cx:f>Sheet1!$A$2:$%s$%d</cx:f>%s</cx:strDim><cx:numDim type="%s"><cx:f>Sheet1!$%s$2:$%s$%d</cx:f><cx:lvl ptCount="%d" formatCode="General">%s</cx:lvl></cx:numDim></cx:data>'
            % (index, 'ABCDEFG'[depth - 1], last, levels, kind, letter, letter, last, len(rows), ''.join('<cx:pt idx="%d">%s</cx:pt>' % (i, row[-1]) for i, row in enumerate(rows))))


def new(kind, title, rows, totals=(), before=None, legend=None, sheet='Data', hidden=(), size=STANDARD):
    """One Office 2016 chart over rows of names and a value; hidden counts sheet rows from 1 at the head of its data."""
    column = 'ABCDEFG'[len(rows[0]) - 1]
    before = {'boxWhisker': '', 'treemap': w.labels(None, shown=(0, 1, 0)), 'sunburst': w.labels(None, shown=(0, 1, 0)), 'funnel': w.labels(None)}.get(kind, w.labels('outEnd')) if before is None else before
    layout = {'waterfall': w.layout(totals), 'funnel': '', 'histogram': '<cx:layoutPr><cx:binning intervalClosed="r"/></cx:layoutPr>', 'pareto': '<cx:layoutPr><cx:aggregation/></cx:layoutPr>',
              'boxWhisker': '<cx:layoutPr><cx:visibility meanLine="0" meanMarker="1" nonoutliers="0" outliers="1"/><cx:statistics quartileMethod="exclusive"/></cx:layoutPr>',
              'treemap': '<cx:layoutPr><cx:parentLabelLayout val="overlapping"/></cx:layoutPr>', 'sunburst': ''}[kind]
    content = nested(0, rows, 'size' if kind in ('treemap', 'sunburst') else 'val')
    if kind == 'histogram':
        content = re.sub('<cx:strDim.*?</cx:strDim>', '', content)
    shape = kind if kind not in ('histogram', 'pareto') else 'clusteredColumn'
    text = ('<cx:series layoutId="%s" uniqueId="{00000000-0000-4000-8000-000000000001}"><cx:tx><cx:txData><cx:f>Sheet1!$%s$1</cx:f><cx:v>Amount</cx:v></cx:txData></cx:tx>%s<cx:dataId val="0"/>%s%s</cx:series>'
            % (shape, column, before, layout, '<cx:axisId val="1"/>' if kind == 'pareto' else ''))
    axes = {'treemap': '', 'sunburst': '', 'funnel': '<cx:axis id="0"><cx:catScaling gapWidth="0.06"/><cx:tickLabels/></cx:axis>'}.get(kind)
    if axes is None:
        axes = w.axes({'waterfall': '0.5', 'boxWhisker': '1'}.get(kind, '0'))
    if kind == 'pareto':
        text += '<cx:series layoutId="paretoLine" ownerIdx="0" uniqueId="{00000000-0000-4000-8000-000000000009}"><cx:axisId val="2"/></cx:series>'
        axes += '<cx:axis id="2"><cx:valScaling max="1" min="0"/><cx:units unit="percentage"/><cx:tickLabels/></cx:axis>'
    xml = g.XML_HEADER + (
        '<cx:chartSpace xmlns:a="%s" xmlns:r="%s" xmlns:cx="%s"><cx:chartData>%s</cx:chartData><cx:chart><cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>%s</cx:v></cx:txData></cx:tx></cx:title>'
        '<cx:plotArea><cx:plotAreaRegion>%s</cx:plotAreaRegion>%s</cx:plotArea>%s</cx:chart></cx:chartSpace>'
        % (g.NS_A, g.NS_R, w.CX, content, title, text, axes, '<cx:legend pos="%s" align="ctr" overlay="0"/>' % legend if legend else ''))
    PAGES[-1][2].append(Chart(title, xml, size, sheet, hidden, True))


def modern_pages(names=True):
    steps = [tuple(row) for row in w.STEPS]
    boxes = [(name, value) for name, value in modern.groups()]
    marks = [(None, value) for value in modern.MARKS]
    kinds = (('waterfall', 'Waterfall', steps, [0, 6]), ('funnel', 'Funnel', modern.STAGES, ()), ('boxWhisker', 'Box', boxes, ()), ('histogram', 'Histogram', [('Mark %d' % (i + 1), row[1]) for i, row in enumerate(marks)], ()),
             ('pareto', 'Pareto', modern.CAUSES, ()), ('treemap', 'Treemap', [('Rent', 50), ('Food', 30), ('Travel', 12), ('Books', 6), ('Other', 2)], ()), ('sunburst', 'Sunburst', [('Rent', 50), ('Food', 30), ('Travel', 12), ('Books', 6), ('Other', 2)], ()))
    page('All rows 1')
    for index, (kind, name, rows, totals) in enumerate(kinds):
        if index == 4:
            page('All rows 2')
        new(kind, name, rows, totals)
    page('Hidden rows 1')
    for index, (kind, name, rows, totals) in enumerate(kinds):
        if index == 4:
            page('Hidden rows 2')
        # The third row of values, and for longer lists the last ten.
        new(kind, name + ', hidden rows', rows, totals, sheet='Hidden', hidden=[4] if len(rows) < 20 else [4] + list(range(len(rows) - 8, len(rows) + 2)))
    new('funnel', 'Funnel, hidden column of names', modern.STAGES, sheet='NoNames')
    page('Filtered rows')
    table = [('North', 12), ('North', 15), ('North', 31), ('South', 8), ('South', 14), ('South', 22), ('West', 30), ('West', 36), ('West', 47), ('East', 5), ('East', 9), ('East', 18)]
    for kind, name in (('waterfall', 'Waterfall'), ('funnel', 'Funnel'), ('boxWhisker', 'Box'), ('histogram', 'Histogram')):
        new(kind, name + ', South is filtered out', table, sheet='Filtered', hidden=[5, 6, 7])
    if not names:
        return
    page('Nested names 1')
    two = [('2024', 'Tea', 40), (None, 'Milk', 25), (None, 'Bread', -10), ('2025', 'Tea', 30), (None, 'Rice', 22), (None, 'Eggs', -14)]
    spread = [(outer, inner, value) for outer, inner, values in (('2024', 'North', [12, 15, 17, 18, 48]), (None, 'South', [8, 9, 14, 15, 24]), ('2025', 'North', [30, 31, 35, 40, 52]), (None, 'South', [20, 21, 26, 28, 29]))
              for outer, value in zip([outer] + [None] * 4, values)]
    new('waterfall', 'Waterfall, two levels', two)
    new('funnel', 'Funnel, two levels', [(a, b, abs(c)) for a, b, c in two])
    new('boxWhisker', 'Box, two levels', [(a, b if i % 5 == 0 else None, c) for i, (a, b, c) in enumerate(spread)])
    new('pareto', 'Pareto, two levels', [(a, b, abs(c)) for a, b, c in two])
    page('Nested names 2')
    full = lambda rows: [(('2024' if i < len(rows) / 2 else '2025'),) + row[1:] for i, row in enumerate(rows)]
    new('waterfall', 'Waterfall, repeated outer names', full(two))
    new('waterfall', 'Waterfall, three levels', [('Shop', '2024', 'Tea', 40), (None, None, 'Milk', 25), (None, '2025', 'Tea', -10), ('Web', '2024', 'Tea', 30), (None, None, 'Rice', 22), (None, '2025', 'Eggs', -14)])
    new('funnel', 'Funnel, three levels', [('Shop', '2024', 'Tea', 90), (None, None, 'Milk', 70), (None, '2025', 'Tea', 55), ('Web', '2024', 'Tea', 40), (None, None, 'Rice', 22), (None, '2025', 'Eggs', 14)])
    new('boxWhisker', 'Box, repeated names', full([(a, b, c) for a, b, c in spread]))
    page('Long names 1')
    lengthy = [('Quarterly result of region %d' % (i + 1), 12 if i % 3 else -9) for i in range(6)]
    new('waterfall', 'Waterfall, six long names', lengthy)
    new('waterfall', 'Waterfall, sixteen names', [('Result %d' % (i + 1), 12 if i % 3 else -9) for i in range(16)])
    new('boxWhisker', 'Box, long names', [('Quarterly result of the %s region' % name.lower(), value) for name, value in boxes])
    new('pareto', 'Pareto, long names', [('%s on arrival at the warehouse' % name, value) for name, value in modern.CAUSES])
    page('Long names 2', 1)
    new('waterfall', 'Waterfall, wide', [('Quarterly result %d' % (i + 1), 12 if i % 3 else -9) for i in range(16)], size=(720, 216))
    new('funnel', 'Funnel, long names', [('Quarterly result of region %d' % (i + 1), 100 - 12 * i) for i in range(7)])


if __name__ == '__main__':
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE
    bubbles()
    legends()
    logarithms()
    limits()
    radars()
    if folder != HERE:
        fill_pages()
    build(folder / 'excel-defaults.xlsx')
    modern_pages(names=folder != HERE)
    build(folder / 'excel-2016-charts.xlsx', filters=('A1:B13', ['North', 'West', 'East']))
    if folder != HERE:
        fills.g.build_presentation(str(folder / 'fills.pptx'))
