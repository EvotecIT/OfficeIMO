"""Reproduce the charts in Word drawing canvases using the chart package writer of the AutomaticColors fixtures."""
import importlib.util
import struct
import zipfile
import zlib
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('automatic_colors', HERE.parent / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)

POINT = 12700
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
SPACES = ('xmlns:w="' + W + '" xmlns:r="' + g.NS_R + '" xmlns:a="' + g.NS_A + '" xmlns:c="' + g.NS_C + '" '
          'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
          'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
          'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
          'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
          'xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" '
          'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" '
          'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" mc:Ignorable="w14"')


def png(rows):
    def part(kind, data):
        return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))
    return (b'\x89PNG\r\n\x1a\n' + part(b'IHDR', struct.pack('>IIBBBBB', len(rows[0]) // 3, len(rows), 8, 2, 0, 0, 0))
            + part(b'IDAT', zlib.compress(b''.join(b'\0' + row for row in rows))) + part(b'IEND', b''))


# Red, green, blue and yellow quarters.
PICTURE = png([bytes([255, 0, 0] * 8 + [0, 160, 0] * 8)] * 8 + [bytes([0, 0, 255] * 8 + [255, 255, 0] * 8)] * 8)
# Word for Mac leaves out a chart that stands directly in a canvas. In the copy for the reference each has a group of its own.
GROUPED = False
CHARTS, IDS = [], iter(range(1, 1000))


def place(x, y, width, height, rotation=0):
    return '%s<a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>' % (
        '<a:xfrm rot="%d">' % (rotation * 60000) if rotation else '<a:xfrm>', x * POINT, y * POINT, width * POINT, height * POINT)


def fill(color):
    return '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % color if color else '<a:noFill/>'


def shape(x, y, width, height, color, preset='rect', text=None, line=None, rotation=0):
    box = ('<wps:txbx><w:txbxContent><w:p><w:r><w:t>%s</w:t></w:r></w:p></w:txbxContent></wps:txbx>' % text) if text else ''
    number = next(IDS)
    return ('<wps:wsp><wps:cNvPr id="%d" name="Shape %d"/><wps:cNvSpPr/><wps:spPr>%s<a:prstGeom prst="%s"><a:avLst/></a:prstGeom>%s<a:ln w="12700">%s</a:ln></wps:spPr>%s<wps:bodyPr/></wps:wsp>'
            % (number, number, place(x, y, width, height, rotation), preset, fill(color), fill(line), box))


def chart(x, y, width, height, title, owner='wpc', background=''):
    CHARTS.append(g.chart_xml(title, g.bar_group('col', 2), g.axes()).replace('</c:chart></c:chartSpace>', '</c:chart>' + background + '</c:chartSpace>'))
    if GROUPED and owner == 'wpc':
        x, y, wrapper = 0, 0, group(x, y, width, height, width, height, '%s')
        owner = 'wpg'
    else:
        wrapper = '%s'
    number = next(IDS)
    transform = place(x, y, width, height).replace('a:xfrm', 'wpg:xfrm')
    return wrapper % ('<%s:graphicFrame><wpg:cNvPr id="%d" name="Chart %d"/><wpg:cNvFrPr/>%s<a:graphic><a:graphicData uri="%s"><c:chart r:id="rIdChart%d"/></a:graphicData></a:graphic></%s:graphicFrame>'
            % (owner, number, number, transform, g.NS_C, len(CHARTS), owner))


def picture(x, y, width, height):
    number = next(IDS)
    return ('<pic:pic><pic:nvPicPr><pic:cNvPr id="%d" name="Picture %d"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPicture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            '<pic:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' % (number, number, place(x, y, width, height)))


def group(x, y, width, height, child_width, child_height, content):
    number = next(IDS)
    transform = place(x, y, width, height).replace('</a:xfrm>', '<a:chOff x="0" y="0"/><a:chExt cx="%d" cy="%d"/></a:xfrm>' % (child_width * POINT, child_height * POINT))
    return '<wpg:wgp><wpg:cNvPr id="%d" name="Group %d"/><wpg:cNvGrpSpPr/><wpg:grpSpPr>%s</wpg:grpSpPr>%s</wpg:wgp>' % (number, number, transform, content)


def canvas(content, width=400, height=200, anchor=None, wrap='<wp:wrapNone/>', background='<wpc:bg/>', whole='<wpc:whole/>', behind=0):
    number = next(IDS)
    properties = '<wp:extent cx="%d" cy="%d"/><wp:effectExtent l="0" t="0" r="0" b="0"/>' % (width * POINT, height * POINT)
    graphic = ('<wp:docPr id="%d" name="Canvas %d"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas">'
               '<wpc:wpc>%s%s%s</wpc:wpc></a:graphicData></a:graphic>' % (number, number, background, whole, content))
    if anchor:
        frame = ('<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="%d" behindDoc="%d" locked="0" layoutInCell="1" allowOverlap="1">'
                 '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>%d</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>%d</wp:posOffset></wp:positionV>%s</wp:anchor>'
                 % (251658240 + number, behind, anchor[0] * POINT, anchor[1] * POINT, properties + wrap + graphic))
    else:
        frame = '<wp:inline distT="0" distB="0" distL="0" distR="0">%s</wp:inline>' % (properties + graphic)
    return '<w:r><mc:AlternateContent><mc:Choice Requires="wpc"><w:drawing>%s</w:drawing></mc:Choice><mc:Fallback/></mc:AlternateContent></w:r>' % frame


def paragraph(content):
    return '<w:p>%s</w:p>' % content


def words(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


SOLID = '<c:spPr>%s<a:ln>%s</a:ln></c:spPr>' % (fill('FFFFFF'), fill('7F7F7F'))
FRAME = '<wpc:whole><a:ln w="25400">%s</a:ln></wpc:whole>' % fill('00B050')
def pages():
    return [
        # A chart between two shapes.
        [canvas(shape(0, 0, 200, 200, 'BDD7EE') + chart(40, 20, 320, 160, 'Between two shapes', background=SOLID) + shape(300, 120, 80, 60, 'C00000', 'ellipse'))],
        # Background, outline, text and picture.
        [canvas(chart(10, 10, 240, 180, 'With text') + shape(270, 20, 110, 50, 'FFF2CC', text='TEXT BOX', line='7F6000') + picture(270, 100, 60, 60) + shape(345, 100, 40, 60, '7030A0', rotation=30),
                background='<wpc:bg>%s</wpc:bg>' % fill('E2F0D9'), whole=FRAME)],
        # In front of the text, at its place on the page.
        [canvas(shape(0, 0, 300, 180, 'FCE4D6') + chart(20, 20, 260, 140, 'On the page'), 300, 180, anchor=(200, 250))],
        # The text runs around the canvas.
        [canvas(chart(0, 0, 220, 160, 'Beside the text'), 220, 160, anchor=(72, 90), wrap='<wp:wrapSquare wrapText="bothSides"/>', whole=FRAME)],
        # A group in the canvas shows its chart at twice the size.
        [canvas(group(20, 20, 360, 160, 180, 80, shape(0, 0, 60, 80, 'BDD7EE') + chart(30, 10, 140, 60, 'In a group', 'wpg', SOLID)) + shape(0, 0, 60, 40, 'FFC000'))],
        # Content that passes the edges of the canvas.
        [canvas(chart(-40, -20, 260, 150, 'Past the edges', background=SOLID) + shape(360, 150, 80, 80, '00B0F0'), whole=FRAME)],
        # Two canvases on one page over each other, the second behind the text.
        [canvas(chart(0, 0, 240, 150, 'In front', background=SOLID), 240, 150, anchor=(100, 100)) + canvas(chart(0, 0, 240, 150, 'Behind', background=SOLID), 240, 150, anchor=(220, 180), behind=1)],
    ]


def build(path, grouped=False):
    global GROUPED, CHARTS, IDS
    GROUPED, CHARTS, IDS = grouped, [], iter(range(1, 1000))
    body = ''
    for number, page in enumerate(pages(), 1):
        filler = words('PAGE %d ' % number + 'The text of the page runs past the drawing and shows where it stands. ' * (12 if number in (3, 4, 7) else 1))
        body += paragraph(('<w:r><w:br w:type="page"/></w:r>' if number > 1 else '') + (page[0] + filler if number in (3, 4, 7) else filler))
        if number not in (3, 4, 7):
            body += paragraph(page[0]) + paragraph(words('After the drawing.'))
    document = g.XML_HEADER + '<w:document %s><w:body>%s<w:sectPr><w:pgSz w="12240" w:h="0"/></w:sectPr></w:body></w:document>' % (SPACES, body)
    document = document.replace('<w:pgSz w="12240" w:h="0"/>', '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>')
    relations = ''.join('<Relationship Id="rIdChart%d" Type="%s/chart" Target="charts/chart%d.xml"/>' % (i, g.REL, i) for i in range(1, len(CHARTS) + 1))
    parts = {
        '[Content_Types].xml': g.XML_HEADER + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
            + ''.join('<Override PartName="/word/charts/chart%d.xml" ContentType="%s"/>' % (i, g.CT_CHART) for i in range(1, len(CHARTS) + 1)) + '</Types>',
        '_rels/.rels': g.XML_HEADER + '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/officeDocument" Target="word/document.xml"/></Relationships>' % (g.REL_PKG, g.REL),
        'word/document.xml': document,
        'word/_rels/document.xml.rels': g.XML_HEADER + '<Relationships xmlns="%s"><Relationship Id="rIdTheme" Type="%s/theme" Target="theme/theme1.xml"/><Relationship Id="rIdPicture" Type="%s/image" Target="media/image1.png"/>%s</Relationships>' % (g.REL_PKG, g.REL, g.REL, relations),
        'word/theme/theme1.xml': g.THEME,
        'word/media/image1.png': PICTURE,
    }
    parts.update(('word/charts/chart%d.xml' % i, content) for i, content in enumerate(CHARTS, 1))
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as package:
        for name, content in parts.items():
            package.writestr(zipfile.ZipInfo(name, g.STAMP), content, zipfile.ZIP_DEFLATED)


if __name__ == '__main__':
    build(HERE / 'charts-in-canvases.docx')
    build(HERE / 'charts-in-canvas-groups.docx', grouped=True)
