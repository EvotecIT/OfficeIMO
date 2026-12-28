"""Writes slide-appearance.pptx: autofit, fills, transparency, effects, groups, pictures, connectors and preset shapes, a few of them on each slide."""
import struct
import sys
import zipfile
import zlib
from pathlib import Path

HERE = Path(__file__).resolve().parent
STAMP = (2026, 10, 16, 0, 0, 0)
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
NS = 'xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"' % (A, R, P)
PT = 12700
WORDS = 'Autumn brings colder mornings and longer evenings to the harbour towns along the northern coast.'


def solid(color, inner=''):
    kind = 'srgbClr' if len(color) == 6 and color.upper() == color else 'schemeClr'
    return '<a:solidFill><a:%s val="%s">%s</a:%s></a:solidFill>' % (kind, color, inner, kind)


def alpha(percent):
    return '<a:alpha val="%d"/>' % (percent * 1000)


def line(width, color='404040', inner='', extra='', attributes=''):
    return '<a:ln w="%d"%s>%s%s</a:ln>' % (width * PT, attributes, solid(color, inner), extra)


def effects(*items):
    return '<a:effectLst>%s</a:effectLst>' % ''.join(items)


def shadow(blur, distance, angle, percent=40, more='', color='000000', kind='outerShdw', align=' algn="tl"'):
    return '<a:%s blurRad="%d" dist="%d" dir="%d"%s%s><a:srgbClr val="%s">%s</a:srgbClr></a:%s>' % (
        kind, blur * PT, distance * PT, angle * 60000, more, align if kind == 'outerShdw' else '', color, alpha(percent), kind)


def gradient(stops, how='<a:lin ang="5400000" scaled="0"/>', more=''):
    return '<a:gradFill rotWithShape="1"><a:gsLst>%s</a:gsLst>%s%s</a:gradFill>' % (''.join(
        '<a:gs pos="%d"><a:srgbClr val="%s">%s</a:srgbClr></a:gs>' % (at * 1000, color, alpha(percent) if percent < 100 else '') for at, color, percent in stops), how, more)


def paragraphs(text, size, color='tx1', run='', paragraph=''):
    look = (solid(color) if color else '') + run
    size = ' sz="%d"' % (size * 100) if size else ''
    return ''.join('<a:p>%s<a:r><a:rPr lang="en-US"%s>%s</a:rPr><a:t>%s</a:t></a:r></a:p>' % (paragraph, size, look, part) for part in text.split('|'))


class Slide:
    def __init__(self, title, layout=1):
        self.title, self.layout, self.parts, self.next = title, layout, [], 2

    def identify(self, name):
        self.next += 1
        return '<p:cNvPr id="%d" name="%s"/>' % (self.next, name)

    def frame(self, box, more='', tag='a'):
        x, y, w, h = box
        return '<%s:xfrm%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/>' % (tag, more, x * PT, y * PT, w * PT, h * PT)

    def shape(self, box, look='', geometry='rect', text='', size=10, color='tx1', body='', turn='', style='', adjust='', run='', name='Shape', custom=None):
        outline = custom or '<a:prstGeom prst="%s"><a:avLst>%s</a:avLst></a:prstGeom>' % (geometry, adjust)
        return ('<p:sp><p:nvSpPr>%s<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>%s</a:xfrm>%s%s</p:spPr>%s<p:txBody>%s<a:lstStyle/>%s</p:txBody></p:sp>' % (
            self.identify(name), self.frame(box, turn), outline, look, style, body or '<a:bodyPr wrap="square" lIns="36000" tIns="36000" rIns="36000" bIns="36000" anchor="ctr"/>',
            paragraphs(text, size, color, run, '<a:pPr algn="ctr"/>') if text else '<a:p><a:endParaRPr lang="en-US"/></a:p>'))

    def add(self, *parts):
        self.parts.extend(parts)
        return self

    def picture(self, box, look='', geometry='rect', turn='', blip='', crop='', adjust=''):
        return ('<p:pic><p:nvPicPr>%s<p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2">%s</a:blip>%s<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                '<p:spPr>%s</a:xfrm><a:prstGeom prst="%s"><a:avLst>%s</a:avLst></a:prstGeom>%s</p:spPr></p:pic>' % (
                    self.identify('Picture'), blip, crop, self.frame(box, turn), geometry, adjust, look))

    def group(self, box, inner, children, look='', turn=''):
        x, y, w, h = inner
        return '<p:grpSp><p:nvGrpSpPr>%s<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>%s<a:chOff x="%d" y="%d"/><a:chExt cx="%d" cy="%d"/></a:xfrm>%s</p:grpSpPr>%s</p:grpSp>' % (
            self.identify('Group'), self.frame(box, turn), x * PT, y * PT, w * PT, h * PT, look, ''.join(children))

    def placeholder(self, kind, index, text, body='<a:bodyPr/>', size=None, look='', color=None):
        return '<p:sp><p:nvSpPr>%s<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph%s%s/></p:nvPr></p:nvSpPr><p:spPr>%s</p:spPr><p:txBody>%s<a:lstStyle/>%s</p:txBody></p:sp>' % (
            self.identify('Placeholder'), ' type="%s"' % kind if kind else '', ' idx="%d"' % index if index else '', look, body, paragraphs(text, size, color))

    def xml(self):
        label = '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Label"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>%s</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/>%s</p:txBody></p:sp>' % (
            self.frame((20, 8, 900, 16)), paragraphs(self.title, 10))
        return HEAD + '<p:sld %s><p:cSld><p:spTree>%s%s%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>' % (NS, TREE, label, ''.join(self.parts))


TREE = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
SLIDES = []


def slide(title, layout=1):
    SLIDES.append(Slide(title, layout))
    return SLIDES[-1]


def grid(columns, rows, gap=24, top=34):
    width, height = (920 - gap * (columns + 1)) / columns, (536 - top - gap * (rows + 1)) / rows
    return [(20 + gap + c * (width + gap), top + gap + r * (height + gap), width, height) for r in range(rows) for c in range(columns)]


def sheet(title, columns, rows, items, make):
    page = slide(title)
    for box, item in zip(grid(columns, rows), items):
        page.add(make(page, box, item))
    return page


def style(line_index, fill_index, effect_index, color='accent1'):
    return ('<p:style><a:lnRef idx="%d"><a:schemeClr val="%s"/></a:lnRef><a:fillRef idx="%d"><a:schemeClr val="%s"/></a:fillRef><a:effectRef idx="%d"><a:schemeClr val="%s"/></a:effectRef>'
            '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>' % (line_index, color, fill_index, color, effect_index, color))


def autofit():
    long = '|'.join(WORDS for _ in range(5))
    longer = '|'.join(WORDS for _ in range(9))
    for title, layout, first, second in (
            ('Autofit of the master: too much text, much too much text', 2, (long, '<a:bodyPr/>'), (longer, '<a:bodyPr/>')),
            ('Own autofit: without and with a stored scale', 2, (longer, '<a:bodyPr><a:normAutofit/></a:bodyPr>'), (longer, '<a:bodyPr><a:normAutofit fontScale="62500" lnSpcReduction="20000"/></a:bodyPr>')),
            ('Autofit of the master, own no autofit and own shape autofit', 2, (long, '<a:bodyPr><a:noAutofit/></a:bodyPr>'), (long, '<a:bodyPr><a:spAutoFit/></a:bodyPr>')),
            ('Autofit with a stored scale in the layout: long and short text', 3, (long, '<a:bodyPr/>'), ('Short text|Second line', '<a:bodyPr/>')),
            ('Shape autofit in the layout: long and short text', 4, (long, '<a:bodyPr/>'), ('Short text|Second line', '<a:bodyPr/>')),
            ('No autofit in the layout', 5, (long, '<a:bodyPr/>'), (long, '<a:bodyPr><a:normAutofit fontScale="77500" lnSpcReduction="20000"/></a:bodyPr>'))):
        page = slide(title, layout)
        page.add(page.placeholder('title', 0, 'A title that is far too long for its placeholder and would need three lines at least at its size of forty-four points' if layout == 2 else 'Title'))
        page.add(page.placeholder('', 1, *first), page.placeholder('', 2, *second))
    page = slide('Text boxes: autofit without a scale, with one, shape autofit with a small and a large frame')
    for box, body in zip(grid(4, 1), ('<a:normAutofit/>', '<a:normAutofit fontScale="70000" lnSpcReduction="10000"/>', '<a:spAutoFit/>', '<a:spAutoFit/>')):
        x, y, w, h = box
        height = 380 if len(page.parts) == 3 else 140
        page.add(page.shape((x, y, w, height), line(1), text='|'.join([WORDS] * (2 if len(page.parts) == 3 else 3)), size=16, body='<a:bodyPr wrap="square">%s</a:bodyPr>' % body))


def fills():
    sheet('Transparent fills over a bar, and transparent lines', 4, 2, [
        solid('C00000', alpha(50)), solid('accent1', alpha(20)), solid('00B050', alpha(70)) + line(8, '000000', alpha(40)), gradient([(0, '156082', 100), (100, '156082', 0)]),
        gradient([(0, 'C00000', 80), (50, 'FFC000', 20), (100, '00B050', 80)], '<a:lin ang="0" scaled="0"/>'), '<a:noFill/>' + line(10, '7030A0', alpha(50)),
        solid('FFFFFF', alpha(60)) + line(1), solid('000000', alpha(35))],
        lambda page, box, look: page.shape((box[0] - 10, box[1] + box[3] / 2 - 6, box[2] + 20, 12), solid('404040')) + page.shape(box, look, text='Text'))
    patterns = '''pct5 pct10 pct20 pct25 pct30 pct40 pct50 pct60 pct70 pct75 pct80 pct90 horz vert ltHorz ltVert dkHorz dkVert narHorz narVert dashHorz dashVert cross dnDiag upDiag ltDnDiag ltUpDiag dkDnDiag dkUpDiag
        wdDnDiag wdUpDiag dashDnDiag dashUpDiag diagCross smCheck lgCheck smGrid lgGrid dotGrid smConfetti lgConfetti horzBrick diagBrick solidDmnd openDmnd dotDmnd plaid sphere weave divot shingle wave trellis zigZag'''.split()
    sheet('Pattern fills', 9, 6, patterns, lambda page, box, name: page.shape(box, '<a:pattFill prst="%s"><a:fgClr><a:srgbClr val="156082"/></a:fgClr><a:bgClr><a:srgbClr val="FFF2CC"/></a:bgClr></a:pattFill>' % name + line(0.75)))
    stretch = '<a:stretch><a:fillRect/></a:stretch>'
    sheet('Picture fills: stretched, transparent, in an ellipse, inset, tiled, tiled from the centre, cropped, turned with the shape', 4, 2, [
        ('rect', '', '', stretch, ''), ('roundRect', '<a:alphaModFix amt="40000"/>', '', stretch, ''), ('ellipse', '', '', stretch, ''),
        ('rect', '', '', '<a:stretch><a:fillRect l="20000" t="20000" r="20000" b="20000"/></a:stretch>', ''),
        ('rect', '', '', '<a:tile tx="0" ty="0" sx="50000" sy="50000" flip="none" algn="tl"/>', ''), ('hexagon', '', '', '<a:tile tx="0" ty="0" sx="30000" sy="30000" flip="xy" algn="ctr"/>', ''),
        ('rect', '', '<a:srcRect l="25000" t="0" r="25000" b="50000"/>', stretch, ''), ('rect', '', '', stretch, ' rot="1800000"')],
        lambda page, box, item: page.shape(box, '<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId2">%s</a:blip>%s%s</a:blipFill>' % item[1:4] + line(1), item[0], turn=item[4]))
    three = [(0, 'FFFFFF', 100), (60, '4EA72E', 100), (100, '0E2841', 100)]
    path = '<a:path path="%s"><a:fillToRect l="%d" t="%d" r="%d" b="%d"/></a:path>'
    sheet('Gradients: 45 degrees, scaled, circle from the centre, from a corner, rectangle, shape, in a line, in an ellipse', 4, 2, [
        ('rect', gradient(three, '<a:lin ang="2700000" scaled="0"/>')), ('rect', gradient(three, '<a:lin ang="2700000" scaled="1"/>')), ('rect', gradient(three, path % ('circle', 50000, 50000, 50000, 50000))),
        ('rect', gradient(three, path % ('circle', 0, 0, 100000, 100000))), ('rect', gradient(three, path % ('rect', 50000, 50000, 50000, 50000))), ('ellipse', gradient(three, path % ('shape', 50000, 50000, 50000, 50000))),
        ('rect', '<a:noFill/><a:ln w="127000">%s</a:ln>' % gradient(three)), ('ellipse', gradient(three, '<a:lin ang="8100000" scaled="0"/>'))], lambda page, box, item: page.shape(box, item[1], item[0]))
    sheet('Lines: double, thick and thin, triple, dashes, round and square ends, no width, thin', 4, 2, [
        line(8, attributes=' cmpd="dbl"'), line(8, attributes=' cmpd="thickThin"'), line(9, attributes=' cmpd="tri"'), line(4, extra='<a:prstDash val="dash"/>'), line(4, extra='<a:prstDash val="sysDot"/>', attributes=' cap="rnd"'),
        line(6, extra='<a:prstDash val="lgDashDotDot"/>', attributes=' cap="sq"'), '<a:ln>%s</a:ln>' % solid('C00000'), line(0.25)], lambda page, box, look: page.shape(box, '<a:noFill/>' + look, 'roundRect'))


def shape_effects():
    blue = solid('156082')
    sheet('Shadows: below right, below, above left, centred, larger, perspective, cast, coloured', 4, 2, [
        shadow(4, 3, 45), shadow(4, 3, 90), shadow(4, 3, 225, align=' algn="br"'), shadow(5, 0, 0, align=' algn="ctr"', more=' sx="102000" sy="102000"'), shadow(12, 8, 90, more=' sx="110000" sy="110000"', align=' algn="t"'),
        shadow(6, 12, 135, 20, ' sy="23000" kx="1200000"', align=' algn="br"'), shadow(6, 0, 90, 30, ' sy="-23000" kx="-800400"', align=' algn="bl"'), shadow(10, 6, 45, 80, color='C00000')],
        lambda page, box, look: page.shape(box, blue + effects(look), 'roundRect', 'Shadow', color='bg1'))
    sheet('Shadows without a fill, with a transparent fill, without blur, of an ellipse, a line, an arrow, a turned shape and one that keeps its direction', 4, 2, [
        ('rect', '<a:noFill/>' + line(3), '', ''), ('rect', solid('156082', alpha(50)), '', ''), ('rect', blue, 'hard', ''), ('ellipse', blue + line(3), '', ''), ('line', line(4), '', ''), ('rightArrow', blue, '', ''),
        ('rect', blue, '', ' rot="1800000"'), ('rect', blue, ' rotWithShape="0"', ' rot="1800000"')],
        lambda page, box, item: page.shape(box, item[1] + effects(shadow(0, 8, 45) if item[2] == 'hard' else shadow(6, 8, 45, more=item[2])), item[0], turn=item[3]))
    sheet('Inner shadows, and the shadow of text without a fill', 4, 2, [
        shadow(5, 4, 225, 50, kind='innerShdw'), shadow(9, 0, 0, 60, kind='innerShdw'), shadow(5, 4, 90, 50, kind='innerShdw'), shadow(0, 8, 45, 50, kind='innerShdw'),
        shadow(12, 6, 45, 80, kind='innerShdw', color='C00000'), None, None, None],
        lambda page, box, look: page.shape(box, solid('4EA72E') + effects(look), 'roundRect') if look else page.shape(box, '<a:noFill/>' + effects(shadow(3, 4, 45, 60)), text='Large', size=36, name='Text'))
    glow = lambda radius, color='accent2': '<a:glow rad="%d"><a:schemeClr val="%s"><a:satMod val="175000"/><a:alpha val="40000"/></a:schemeClr></a:glow>' % (radius * PT, color)
    sheet('Glows of 5, 8, 11 and 18 points, soft edges of 2.5, 5, 10 and 25 points', 4, 2, [glow(5), glow(8, 'accent6'), glow(11), glow(18, 'accent4')] + ['<a:softEdge rad="%d"/>' % (radius * PT) for radius in (2.5, 5, 10, 25)],
          lambda page, box, look: page.shape(box, blue + effects(look), 'roundRect'))
    mirror = lambda end, distance, more='': '<a:reflection blurRad="6350" stA="50000" endA="300" endPos="%d" dist="%d" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>' % (end * 1000, distance * PT)
    sheet('Reflections: tight, half and full, next to the shape and further away', 4, 2, [mirror(35, 0), mirror(55, 0), mirror(90, 0), mirror(55, 4), mirror(90, 8)], lambda page, box, look: page.shape((box[0], box[1], box[2], box[3] * 0.55), blue + effects(look), 'roundRect', 'Mirror', color='bg1'))
    sheet('Theme styles: subtle, moderate and intense effect in three colours, and an empty effect list', 4, 3, [(2, 1, 1), (3, 2, 2), (0, 3, 3), None] * 3,
          lambda page, box, item: page.shape(box, '' if item else effects(), 'roundRect', 'Style', style=style(*(item or (0, 3, 3)), 'accent%d' % (1 + (len(page.parts) // 4))), color=''))
    light = lambda top, rig='threePt', more='': '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="%s" dir="t"/></a:scene3d><a:sp3d%s><a:bevelT%s/></a:sp3d>' % (rig, more, top)
    sheet('Bevels: circle, relaxed, slope, soft, cross, metal, large, and on an ellipse', 4, 2, [light(''), light(' w="101600" prst="relaxedInset"'), light(' prst="slope"'), light(' w="152400" h="50800" prst="softRound"'), light(' prst="cross"'),
        light('', more=' prstMaterial="metal"'), light(' w="254000" h="127000"'), light(' w="127000" h="63500"')],
        lambda page, box, look: page.shape(box, blue + look, 'ellipse' if len(page.parts) == 7 else 'roundRect'))


def text_effects():
    sheet('Text: shadow, glow, outline, gradient, transparent, curved, arched, reflected', 4, 2, [
        ('', effects(shadow(3, 3, 45, 60))), ('', effects('<a:glow rad="101600"><a:srgbClr val="FFC000"><a:alpha val="60000"/></a:srgbClr></a:glow>')), ('', 'outline'), ('', gradient([(0, 'C00000', 100), (100, '156082', 100)])), ('', solid('156082', alpha(40))),
        ('textWave1', ''), ('textArchUp', ''), ('', effects('<a:reflection blurRad="6350" stA="55000" endA="300" endPos="45500" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>'))],
        lambda page, box, item: page.shape(box, '<a:noFill/>', text='Large text', size=36, color='' if 'Fill' in item[1][:12] else '156082', run=item[1] if item[1] != 'outline' else '', name='Text',
            body='<a:bodyPr wrap="square" anchor="ctr"><a:prstTxWarp prst="%s"><a:avLst/></a:prstTxWarp></a:bodyPr>' % (item[0] or 'textNoShape')).replace('<a:rPr lang="en-US" sz="3600">' + solid('156082'), '<a:rPr lang="en-US" sz="3600">' + (line(1.5, 'C00000') + solid('FFFFFF') if item[1] == 'outline' else solid('156082')), 1))


def pictures():
    frame = line(6, 'FFFFFF') + effects(shadow(8, 5, 45, 50))
    sheet('Pictures: plain, rounded, ellipse, outline, white frame with shadow, soft edges, glow, turned with frame', 4, 2, [
        ('rect', '', ''), ('roundRect', '', ''), ('ellipse', '', ''), ('rect', line(4, 'C00000'), ''), ('rect', frame, ''), ('rect', effects('<a:softEdge rad="112500"/>'), ''),
        ('roundRect', effects('<a:glow rad="101600"><a:srgbClr val="FFC000"><a:alpha val="60000"/></a:srgbClr></a:glow>'), ''), ('rect', frame, ' rot="900000"')], lambda page, box, item: page.picture(box, item[1], item[0], item[2]))
    sheet('Pictures: transparent, grey, black and white, brighter, duotone, washed out, reflected, cropped in a shape', 4, 2, [
        ('<a:alphaModFix amt="40000"/>', '', '', 'rect'), ('<a:grayscl/>', '', '', 'rect'), ('<a:biLevel thresh="50000"/>', '', '', 'rect'), ('<a:lum bright="30000" contrast="20000"/>', '', '', 'rect'),
        ('<a:duotone><a:prstClr val="black"/><a:schemeClr val="accent2"><a:tint val="45000"/><a:satMod val="400000"/></a:schemeClr></a:duotone>', '', '', 'rect'), ('<a:lum bright="70000" contrast="-70000"/>', '', '', 'rect'),
        ('', effects('<a:reflection blurRad="6350" stA="50000" endA="300" endPos="35000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>'), '', 'rect'), ('', line(2), '<a:srcRect l="20000" t="10000" r="20000" b="10000"/>', 'hexagon')],
        lambda page, box, item: page.picture((box[0], box[1], box[2], box[3] * 0.7), item[1], item[3], blip=item[0], crop=item[2]))


def groups():
    def pair(page, look=''):
        return [page.shape((0, 0, 60, 60), look or solid('156082') + line(2), 'roundRect', 'One', 12, 'bg1'), page.shape((40, 40, 60, 60), look or solid('E97132') + line(2), 'ellipse', 'Two', 12, 'bg1')]
    inner = (0, 0, 100, 100)
    group_fill = '<a:grpFill/>'
    sheet('Groups: same size, stretched, turned, mirrored, with a shadow, filled by the group, gradient of the group, turned parts', 4, 2, [
        ('', ''), ('wide', ''), (' rot="1800000"', ''), (' flipH="1"', ''), ('', effects(shadow(6, 6, 45, 60))), ('fill', solid('7030A0')), ('fill', gradient([(0, 'C00000', 100), (100, '0F9ED5', 100)], '<a:lin ang="0" scaled="0"/>')), ('parts', '')],
        lambda page, box, item: page.group((box[0], box[1], box[2], box[3] if item[0] == 'wide' else box[2]), inner,
            [page.shape((0, 0, 60, 30), solid('156082'), 'rightArrow', turn=' rot="2700000"'), page.shape((30, 50, 60, 30), solid('E97132'), 'rightArrow', turn=' rot="5400000"')] if item[0] == 'parts'
            else pair(page, group_fill if item[0] == 'fill' else ''), item[1], item[0] if item[0].startswith(' ') else ''))
    page = slide('Groups in groups: turned twice, a picture and a glow of the group, soft edges of the group')
    boxes = grid(3, 1)
    square = lambda box: (box[0], box[1] + 60, box[2], box[2])
    nested = page.group((10, 10, 80, 80), inner, pair(page), turn=' rot="1800000"')
    page.add(page.group(square(boxes[0]), inner, [page.shape((0, 0, 100, 100), solid('E8E8E8')), nested], turn=' rot="900000"'))
    page.add(page.group(square(boxes[1]), inner, [page.picture((0, 0, 70, 50)), page.shape((30, 40, 60, 40), solid('FFC000'), 'ellipse')], effects('<a:glow rad="127000"><a:srgbClr val="7030A0"><a:alpha val="50000"/></a:srgbClr></a:glow>')))
    page.add(page.group(square(boxes[2]), inner, pair(page), effects('<a:softEdge rad="127000"/>')))


def inherited():
    for title, layout, looks in (('Fill, line and shadow of the layout, and own fills over them', 6, ('', '', solid('FFC000'), '<a:noFill/>')),):
        page = slide(title, layout)
        for index, look in enumerate(looks):
            page.add(page.placeholder('body', 11 + index, 'Placeholder %d' % (index + 1), look=look))


TEXT_SHAPES = '''roundRect ellipse triangle rtTriangle diamond parallelogram trapezoid hexagon octagon plus rightArrow leftArrow upArrow downArrow leftRightArrow chevron homePlate wedgeRoundRectCallout
wedgeEllipseCallout cloud can cube foldedCorner heart flowChartDecision flowChartTerminator flowChartInputOutput flowChartDocument star5 round2SameRect snip1Rect donut'''.split()
ADJUSTED = {
    'roundRect': [('adj', 40000)], 'round2SameRect': [('adj1', 40000), ('adj2', 20000)], 'snip2SameRect': [('adj1', 35000), ('adj2', 10000)], 'triangle': [('adj', 20000)], 'parallelogram': [('adj', 60000)],
    'trapezoid': [('adj', 60000)], 'hexagon': [('adj', 45000), ('vf', 115470)], 'octagon': [('adj', 15000)], 'plus': [('adj', 40000)], 'rightArrow': [('adj1', 70000), ('adj2', 30000)],
    'leftRightArrow': [('adj1', 30000), ('adj2', 80000)], 'homePlate': [('adj', 25000)], 'chevron': [('adj', 25000)], 'star5': [('adj', 35000), ('hf', 105146), ('vf', 110557)], 'star8': [('adj', 20000)],
    'donut': [('adj', 10000)], 'blockArc': [('adj1', 13500000), ('adj2', 18900000), ('adj3', 15000)], 'pie': [('adj1', 0), ('adj2', 5400000)], 'arc': [('adj1', 10800000), ('adj2', 0)], 'chord': [('adj1', 5400000), ('adj2', 16200000)],
    'wedgeRectCallout': [('adj1', 60000), ('adj2', -70000)], 'wedgeRoundRectCallout': [('adj1', -70000), ('adj2', 20000), ('adj3', 30000)], 'wedgeEllipseCallout': [('adj1', 60000), ('adj2', 60000)],
    'cloudCallout': [('adj1', -60000), ('adj2', -60000)], 'borderCallout1': [('adj1', 50000), ('adj2', 0), ('adj3', 110000), ('adj4', -30000)], 'can': [('adj', 45000)], 'cube': [('adj', 40000)], 'foldedCorner': [('adj', 40000)],
    'frame': [('adj1', 30000)], 'leftBrace': [('adj1', 30000), ('adj2', 30000)], 'rightBracket': [('adj', 50000)], 'bentUpArrow': [('adj1', 40000), ('adj2', 35000), ('adj3', 40000)]}

PRESETS = '''line lineInv triangle rtTriangle rect diamond parallelogram trapezoid nonIsoscelesTrapezoid pentagon hexagon heptagon octagon decagon dodecagon star4 star5 star6 star7 star8 star10 star12 star16 star24
star32 roundRect round1Rect round2SameRect round2DiagRect snipRoundRect snip1Rect snip2SameRect snip2DiagRect plaque ellipse teardrop homePlate chevron pieWedge pie blockArc donut noSmoking rightArrow
leftArrow upArrow downArrow stripedRightArrow notchedRightArrow bentUpArrow leftRightArrow upDownArrow leftUpArrow leftRightUpArrow quadArrow leftArrowCallout rightArrowCallout upArrowCallout
downArrowCallout leftRightArrowCallout upDownArrowCallout quadArrowCallout bentArrow uturnArrow circularArrow leftCircularArrow leftRightCircularArrow curvedRightArrow curvedLeftArrow curvedUpArrow
curvedDownArrow swooshArrow cube can lightningBolt heart sun moon smileyFace irregularSeal1 irregularSeal2 foldedCorner bevel frame halfFrame corner diagStripe chord arc leftBracket rightBracket
leftBrace rightBrace bracketPair bracePair straightConnector1 bentConnector2 bentConnector3 bentConnector4 bentConnector5 curvedConnector2 curvedConnector3 curvedConnector4 curvedConnector5 callout1
callout2 callout3 accentCallout1 accentCallout2 accentCallout3 borderCallout1 borderCallout2 borderCallout3 accentBorderCallout1 accentBorderCallout2 accentBorderCallout3 wedgeRectCallout
wedgeRoundRectCallout wedgeEllipseCallout cloudCallout cloud ribbon ribbon2 ellipseRibbon ellipseRibbon2 leftRightRibbon verticalScroll horizontalScroll wave doubleWave plus flowChartProcess
flowChartDecision flowChartInputOutput flowChartPredefinedProcess flowChartInternalStorage flowChartDocument flowChartMultidocument flowChartTerminator flowChartPreparation flowChartManualInput
flowChartManualOperation flowChartConnector flowChartPunchedCard flowChartPunchedTape flowChartSummingJunction flowChartOr flowChartCollate flowChartSort flowChartExtract flowChartMerge
flowChartOfflineStorage flowChartOnlineStorage flowChartMagneticTape flowChartMagneticDisk flowChartMagneticDrum flowChartDisplay flowChartDelay flowChartAlternateProcess flowChartOffpageConnector
actionButtonBlank actionButtonHome actionButtonHelp actionButtonInformation actionButtonForwardNext actionButtonBackPrevious actionButtonEnd actionButtonBeginning actionButtonReturn actionButtonDocument
actionButtonSound actionButtonMovie gear6 gear9 funnel mathPlus mathMinus mathMultiply mathDivide mathEqual mathNotEqual cornerTabs squareTabs plaqueTabs chartX chartStar chartPlus'''.split()


def presets():
    for start in range(0, len(PRESETS), 48):
        sheet('Preset shapes %d to %d' % (start + 1, min(start + 48, len(PRESETS))), 8, 6, PRESETS[start:start + 48], lambda page, box, name: page.shape(box, solid('4EA72E') + line(1.5, '0E2841'), name, name=name))


def mirrored():
    one = lambda page, box, turn, text: page.shape(box, solid('156082'), 'homePlate', text, 14, 'bg1', turn=turn)
    page = slide('Text in mirrored shapes: across, down, both, turned; in groups mirrored across, down, with a turned part and with a mirrored part')
    boxes = grid(4, 2)
    for box, turn in zip(boxes, (' flipH="1"', ' flipV="1"', ' flipH="1" flipV="1"', ' rot="1800000" flipH="1"')):
        page.add(one(page, (box[0], box[1] + 40, box[2], box[3] - 80), turn, 'Text|Line two'))
    for box, turn, part in zip(boxes[4:], (' flipH="1"', ' flipV="1"', ' flipH="1"', ' flipH="1"'), ('', '', ' rot="1800000"', ' flipH="1"')):
        page.add(page.group((box[0], box[1], box[2], box[2]), (0, 0, 200, 200), [one(page, (10, 40, 180, 70), part, 'Text|Line two'), page.shape((0, 160, 80, 30), solid('E97132'), text='Left', size=14)], turn=turn))


def text_shapes():
    body = '<a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"/>'
    sheet('Text areas of shapes', 8, 4, TEXT_SHAPES, lambda page, box, name: page.shape(box, solid('FFF2CC') + line(0.75), name, body=body, name=name).replace(
        '<a:p><a:endParaRPr lang="en-US"/></a:p>', paragraphs('Autumn brings colder mornings', 8)))


def adjusted():
    sheet('Shapes with stored adjustments', 8, 4, ADJUSTED.items(), lambda page, box, item: page.shape(box, solid('4EA72E') + line(1.5, '0E2841'), item[0], name=item[0],
        adjust=''.join('<a:gd name="%s" fmla="val %d"/>' % pair for pair in item[1])))


def connectors():
    def connector(page, box, look, geometry='line', adjust='', turn=''):
        return '<p:cxnSp><p:nvCxnSpPr>%s<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>%s</a:xfrm><a:prstGeom prst="%s"><a:avLst>%s</a:avLst></a:prstGeom>%s</p:spPr></p:cxnSp>' % (
            page.identify('Connector'), page.frame(box, turn), geometry, adjust, look)
    page = slide('Connectors: line ends in three sizes and two widths, routes with and without adjustments')
    for column, kind in enumerate(('triangle', 'stealth', 'diamond', 'oval', 'arrow')):
        for row, (size, width) in enumerate((('sm', 3), ('med', 3), ('lg', 3), ('med', 1), ('med', 0.5))):
            page.add(connector(page, (40 + column * 175, 50 + row * 26, 130, 0), line(width, extra='<a:headEnd type="%s" w="%s" len="%s"/><a:tailEnd type="%s" w="%s" len="%s"/>' % (kind, size, size, kind, size, size))))
    end = '<a:tailEnd type="triangle"/>'
    gd = lambda *values: ''.join('<a:gd name="adj%d" fmla="val %d"/>' % (i + 1, value) for i, value in enumerate(values))
    for box, (kind, adjust, turn) in zip([(40 + 175 * (i % 5), 210 + 110 * (i // 5), 120, 70) for i in range(15)], (
            ('bentConnector2', '', ''), ('bentConnector3', '', ''), ('bentConnector3', gd(20000), ''), ('bentConnector3', gd(130000), ''), ('bentConnector4', gd(30000, 70000), ''),
            ('bentConnector5', gd(-20000, 50000, 120000), ''), ('curvedConnector2', '', ''), ('curvedConnector3', '', ''), ('curvedConnector3', gd(20000), ''), ('curvedConnector3', gd(130000), ''),
            ('curvedConnector4', gd(30000, 70000), ''), ('curvedConnector5', gd(-20000, 50000, 120000), ''), ('bentConnector3', '', ' rot="5400000"'), ('bentConnector3', '', ' flipV="1"'), ('curvedConnector3', '', ' rot="16200000" flipH="1"'))):
        page.add(connector(page, box, line(2, extra=end), kind, adjust, turn))


EFFECTS_2007 = '<a:effectLst><a:outerShdw blurRad="40000" dist="%d" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="%d"/></a:srgbClr></a:outerShdw></a:effectLst>'
THEME = HEAD + (
    '<a:theme xmlns:a="' + A + '" name="Appearance"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    + ''.join('<a:%s><a:srgbClr val="%s"/></a:%s>' % (name, color, name) for name, color in zip('dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink'.split(),
              '0E2841 E8E8E8 156082 E97132 196B24 0F9ED5 A02B93 4EA72E 467886 96607D'.split())) +
    '</a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
    '<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="50000"/><a:satMod val="300000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="15000"/><a:satMod val="350000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="16200000" scaled="1"/></a:gradFill>'
    '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:shade val="51000"/><a:satMod val="130000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="94000"/><a:satMod val="135000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="16200000" scaled="0"/></a:gradFill></a:fillStyleLst>'
    '<a:lnStyleLst>' + ''.join('<a:ln w="%d"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' % width for width in (9525, 25400, 38100)) + '</a:lnStyleLst>'
    '<a:effectStyleLst><a:effectStyle>' + EFFECTS_2007 % (20000, 38000) + '</a:effectStyle><a:effectStyle>'
    '<a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle><a:effectStyle>' + EFFECTS_2007 % (23000, 35000) +
    '<a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="0"/></a:camera><a:lightRig rig="threePt" dir="t"><a:rot lat="0" lon="0" rev="1200000"/></a:lightRig></a:scene3d><a:sp3d><a:bevelT w="63500" h="25400"/></a:sp3d></a:effectStyle></a:effectStyleLst>'
    '<a:bgFillStyleLst>' + '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' * 3 + '</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>')


def holder(kind, index, box, body, look='', text='Text', identity=2):
    x, y, w, h = box
    return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="Placeholder %d"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph%s%s/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>%s</p:spPr>'
            '<p:txBody>%s<a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>%s</a:t></a:r></a:p></p:txBody></p:sp>' % (identity, identity, ' type="%s"' % kind if kind else '', ' idx="%d"' % index if index else '', x * PT, y * PT, w * PT, h * PT, look, body, text))


TITLE, LEFT, RIGHT = (66, 32, 828, 80), (66, 144, 400, 342), (494, 144, 400, 342)


def layouts():
    body = '<a:bodyPr>%s</a:bodyPr>'
    pair = lambda content: holder('title', 0, TITLE, '<a:bodyPr/>', identity=2) + holder('', 1, LEFT, body % content, identity=3) + holder('', 2, RIGHT, body % content, identity=4)
    look = '<a:prstGeom prst="%s"><a:avLst/></a:prstGeom>'
    boxes = grid(4, 1)
    filled = ''.join(holder('body', 11 + i, (box[0], 120, box[2], 200), '<a:bodyPr anchor="ctr"/>', content, identity=3 + i) for i, (box, content) in enumerate(zip(boxes, (
        look % 'roundRect' + solid('accent1', alpha(60)) + line(3, 'C00000') + effects(shadow(6, 6, 45, 60)), look % 'ellipse' + gradient([(0, 'FFFFFF', 100), (100, '0F9ED5', 100)]) + line(2),
        look % 'roundRect' + solid('accent1') + line(3, 'C00000') + effects(shadow(6, 6, 45, 60)), look % 'rect' + solid('accent1') + line(3, 'C00000')))))
    return ['', pair(''), pair('<a:normAutofit fontScale="70000" lnSpcReduction="20000"/>'), pair('<a:spAutoFit/>'), pair('<a:noAutofit/>'), filled]


def level(size):
    return '<a:defRPr sz="%d"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr>' % size


def png(width=120, height=80):
    """A picture with four coloured quarters and a gradient, so crops, turns and mirrors can be told apart."""
    rows = b''
    for y in range(height):
        rows += b'\0'
        for x in range(width):
            base = ((21, 96, 130), (233, 113, 50), (78, 167, 46), (255, 192, 0))[(x >= width // 2) + 2 * (y >= height // 2)]
            rows += bytes(min(255, channel + (x % (width // 2))) for channel in base)
    chunk = lambda kind, data: struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))
    return b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0)) + chunk(b'IDAT', zlib.compress(rows, 9)) + chunk(b'IEND', b'')


def relationships(*items):
    return HEAD + '<Relationships xmlns="%s">%s</Relationships>' % (PKG, ''.join('<Relationship Id="rId%d" Type="%s/%s" Target="%s"/>' % (i + 1, R, kind, target) for i, (kind, target) in enumerate(items)))


def write(path):
    pages = layouts()
    parts = {}
    part = 'application/vnd.openxmlformats-officedocument.presentationml.%s+xml'
    overrides = [('ppt/presentation.xml', part % 'presentation.main'), ('ppt/slideMasters/slideMaster1.xml', part % 'slideMaster'), ('ppt/theme/theme1.xml', 'application/vnd.openxmlformats-officedocument.theme+xml')]
    parts['_rels/.rels'] = relationships(('officeDocument', 'ppt/presentation.xml'))
    count = len(SLIDES)
    parts['ppt/presentation.xml'] = HEAD + '<p:presentation %s><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>%s</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>' % (
        NS, ''.join('<p:sldId id="%d" r:id="rId%d"/>' % (256 + i, 3 + i) for i in range(count)))
    parts['ppt/_rels/presentation.xml.rels'] = relationships(('slideMaster', 'slideMasters/slideMaster1.xml'), ('theme', 'theme/theme1.xml'), *(('slide', 'slides/slide%d.xml' % (i + 1)) for i in range(count)))
    parts['ppt/theme/theme1.xml'] = THEME
    body = ''.join('<a:lvl%dpPr marL="%d" indent="-228600"><a:spcBef><a:spcPts val="1000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>%s</a:lvl%dpPr>' % (i + 1, 228600 + 457200 * i, level(2800 - 400 * min(i, 2)), i + 1) for i in range(5))
    parts['ppt/slideMasters/slideMaster1.xml'] = HEAD + (
        '<p:sldMaster %s><p:cSld><p:bg><p:bgPr>%s<a:effectLst/></p:bgPr></p:bg><p:spTree>%s%s%s</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        '<p:sldLayoutIdLst>%s</p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr><a:lnSpc><a:spcPct val="90000"/></a:lnSpc>%s</a:lvl1pPr></p:titleStyle><p:bodyStyle>%s</p:bodyStyle><p:otherStyle/></p:txStyles></p:sldMaster>') % (
            NS, solid('bg1'), TREE, holder('title', 0, TITLE, '<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="ctr"><a:normAutofit/></a:bodyPr>', '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'),
            holder('body', 1, (66, 144, 828, 342), '<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720"><a:normAutofit/></a:bodyPr>', '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', identity=3),
            ''.join('<p:sldLayoutId id="%d" r:id="rId%d"/>' % (2147483649 + i, i + 1) for i in range(len(pages))), level(4400), body)
    parts['ppt/slideMasters/_rels/slideMaster1.xml.rels'] = relationships(*(('slideLayout', '../slideLayouts/slideLayout%d.xml' % (i + 1)) for i in range(len(pages))), ('theme', '../theme/theme1.xml'))
    for index, content in enumerate(pages, 1):
        parts['ppt/slideLayouts/slideLayout%d.xml' % index] = HEAD + '<p:sldLayout %s preserve="1"><p:cSld name="Layout %d"><p:spTree>%s%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>' % (NS, index, TREE, content)
        parts['ppt/slideLayouts/_rels/slideLayout%d.xml.rels' % index] = relationships(('slideMaster', '../slideMasters/slideMaster1.xml'))
        overrides.append(('ppt/slideLayouts/slideLayout%d.xml' % index, part % 'slideLayout'))
    for index, page in enumerate(SLIDES, 1):
        parts['ppt/slides/slide%d.xml' % index] = page.xml()
        parts['ppt/slides/_rels/slide%d.xml.rels' % index] = relationships(('slideLayout', '../slideLayouts/slideLayout%d.xml' % page.layout), ('image', '../media/image1.png'))
        overrides.append(('ppt/slides/slide%d.xml' % index, part % 'slide'))
    parts['ppt/media/image1.png'] = png()
    types = HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>%s</Types>' % (
        ''.join('<Override PartName="/%s" ContentType="%s"/>' % item for item in overrides))
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED, compresslevel=9) as package:
        for name, content in [('[Content_Types].xml', types)] + list(parts.items()):
            entry = zipfile.ZipInfo(name, STAMP)
            entry.compress_type, entry.external_attr = zipfile.ZIP_DEFLATED, 0o644 << 16
            package.writestr(entry, content)


if __name__ == '__main__':
    for build in (autofit, fills, shape_effects, text_effects, pictures, groups, inherited, mirrored, text_shapes, adjusted, connectors, presets):
        build()
    write((Path(sys.argv[1]) if len(sys.argv) > 1 else HERE) / 'slide-appearance.pptx')
    print(*('%d %s' % (number, page.title) for number, page in enumerate(SLIDES, 1)), sep='\n')
