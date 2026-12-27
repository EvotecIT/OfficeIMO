"""Reproduce the charts with shadows, glows and bevels using the chart package writer of the AutomaticColors fixtures."""
import importlib.util
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('automatic_colors', HERE.parent / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)
g.SLIDES = []


def rgb(color, alpha=None):
    return '<a:srgbClr val="%s"%s' % (color, '/>' if alpha is None else '><a:alpha val="%d"/></a:srgbClr>' % (alpha * 1000))


def fill(color, alpha=None):
    return '<a:solidFill>%s</a:solidFill>' % rgb(color, alpha)


def line(points, color):
    return '<a:ln w="%d">%s</a:ln>' % (points * 12700, fill(color))


def shadow(blur, distance, angle, alpha=40, color='000000', kind='outerShdw', extra=''):
    return '<a:%s blurRad="%d" dist="%d" dir="%d"%s>%s</a:%s>' % (kind, blur, distance, angle * 60000, extra, rgb(color, alpha), kind)


def effects(*items):
    return '<a:effectLst>%s</a:effectLst>' % ''.join(items)


def bevel(top, rig='threePt', direction='t', camera='orthographicFront', material='', turn=''):
    return ('<a:effectLst/><a:scene3d><a:camera prst="%s"/><a:lightRig rig="%s" dir="%s">%s</a:lightRig></a:scene3d><a:sp3d%s>%s</a:sp3d>'
            % (camera, rig, direction, turn, material, top))


def shape(content):
    return '<c:spPr>%s</c:spPr>' % content


def styled(group, *contents):
    """Gives the series of a group their shape properties, in order."""
    parts = re.split('(?<=</c:tx>)', group)
    return ''.join(part + (shape(contents[index % len(contents)]) if index < len(parts) - 1 else '') for index, part in enumerate(parts))


def add(name, group, axes=None, style=2, legend=True, plot='', area=''):
    chart = g.chart_xml(name, group, g.axes() if axes is None else axes, style, legend)
    if plot:
        chart = chart.replace('</c:plotArea>', shape(plot) + '</c:plotArea>')
    if area:
        chart = chart.replace('</c:chart></c:chartSpace>', '</c:chart>' + shape(area) + '</c:chartSpace>')
    g.SLIDES.append((name, chart, None, None))


BLUE, ORANGE, GREEN = '4472C4', 'ED7D31', '70AD47'
ONE, TWO = g.bar_group('col', 1), g.bar_group('col', 2)
OFFICE2007 = shadow(40000, 23000, 90, 35, extra=' rotWithShape="0"')
HARD = shadow(0, 127000, 45, 50)
SOFT = shadow(127000, 0, 0, 60)


def markers(group, content):
    return group.replace('</c:spPr>', '</c:spPr><c:marker><c:symbol val="square"/><c:size val="20"/>%s</c:marker>' % shape(content))


def point(index, content):
    return '<c:dPt><c:idx val="%d"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/>%s</c:dPt>' % (index, shape(content))


def shadows():
    add('No shadow', styled(ONE, fill(BLUE)))
    add('Shadow of Office 2007', styled(ONE, fill(BLUE) + effects(OFFICE2007)))
    add('Shadow 4 pt blur, 3 pt at 45', styled(ONE, fill(BLUE) + effects(shadow(50800, 38100, 45))))
    add('Hard shadow, 10 pt at 45', styled(ONE, fill(BLUE) + effects(HARD)))
    add('Soft shadow, 10 pt blur', styled(ONE, fill(BLUE) + effects(SOFT)))
    add('Soft shadow, 30 pt blur', styled(ONE, fill(BLUE) + effects(shadow(381000, 0, 0, 100))))
    add('Hard red shadow, 110 %', styled(ONE, fill(BLUE) + effects(shadow(0, 0, 0, 100, 'FF0000', extra=' sx="110000" sy="110000" algn="ctr"'))))
    add('Two series', styled(TWO, fill(BLUE) + effects(HARD), fill(ORANGE) + effects(HARD)))
    add('Overlapping series', styled(TWO, fill(BLUE) + effects(HARD), fill(ORANGE) + effects(HARD)).replace('<c:gapWidth val="150"/>', '<c:gapWidth val="50"/><c:overlap val="50"/>'))
    add('Stacked columns', styled(g.bar_group('col', 3, 'stacked'), *(fill(color) + effects(HARD) for color in (BLUE, ORANGE, GREEN))))
    add('Bars', styled(g.bar_group('bar', 2), fill(BLUE) + effects(HARD), fill(ORANGE) + effects(HARD)), g.axes('l', 'b'))
    add('Outline only', styled(ONE, '<a:noFill/>' + line(3, BLUE) + effects(HARD)))
    add('Fill and outline', styled(ONE, fill(BLUE) + line(3, 'C00000') + effects(HARD)))
    add('Half transparent fill', styled(ONE, fill(BLUE, 50) + effects(shadow(0, 127000, 45, 100))))
    add('Lines', styled(g.line_group(2), line(3, BLUE) + effects(HARD), line(3, ORANGE) + effects(HARD)))
    add('Lines and markers', markers(styled(g.line_group(1), line(3, BLUE) + effects(HARD)), fill(ORANGE) + effects(HARD)))
    add('Markers only', markers(styled(g.line_group(1), line(3, BLUE)), fill(ORANGE) + effects(HARD)))
    add('Areas', styled(g.area_group(2), fill(BLUE) + effects(HARD), fill(ORANGE) + effects(HARD)))
    add('Pie', styled(g.pie_group(4), effects(HARD)), '')
    add('Pie, soft', styled(g.pie_group(4), effects(SOFT)), '')
    add('Doughnut', styled(g.doughnut_group(2), effects(HARD)), '')
    add('Plot area', styled(ONE, fill(BLUE)), plot=fill('FFF2CC') + effects(HARD))
    add('Plot area without fill', styled(ONE, fill(BLUE)), plot='<a:noFill/>' + effects(HARD))
    add('Chart area', styled(ONE, fill(BLUE)), area=fill('E2EFDA') + effects(HARD))
    add('Point with its own fill', styled(ONE, fill(BLUE) + effects(HARD)).replace('<c:cat>', point(1, fill(ORANGE)) + point(2, fill(GREEN) + '<a:effectLst/>') + '<c:cat>'))
    add('Smooth line', styled(g.line_group(1), line(3, BLUE) + effects(shadow(50800, 63500, 90, 60))).replace('<c:smooth val="0"/>', '<c:smooth val="1"/>'))
    add('Bars below zero', styled(ONE, fill(BLUE) + effects(HARD)).replace('<c:v>2.5</c:v>', '<c:v>-2.5</c:v>'))
    add('Inner shadow', styled(ONE, fill(BLUE) + effects(shadow(63500, 50800, 45, 50, kind='innerShdw'))))
    add('Glow', styled(ONE, fill(BLUE) + effects('<a:glow rad="127000">%s</a:glow>' % rgb('FF0000', 40))))
    add('Soft edges', styled(ONE, fill(BLUE) + effects('<a:softEdge rad="63500"/>')))
    add('Shadow of the preset 14', styled(ONE, fill(BLUE) + effects('<a:prstShdw prst="shdw14" dist="127000" dir="2700000">%s</a:prstShdw>' % rgb('000000', 50))))


def bevels():
    top = '<a:bevelT w="63500" h="25400"/>'
    turned = '<a:rot lat="0" lon="0" rev="1200000"/>'
    for color in (BLUE, '808080', 'FF0000'):
        add('Bevel of Office 2007, ' + color, styled(ONE, fill(color) + bevel(top, turn=turned)))
    add('Bevel without a turn', styled(ONE, fill('808080') + bevel(top)))
    add('Bevel 12 x 4 pt', styled(ONE, fill('808080') + bevel('<a:bevelT w="152400" h="50800"/>')))
    add('Bevel 12 x 12 pt', styled(ONE, fill('808080') + bevel('<a:bevelT w="152400" h="152400"/>')))
    add('Default bevel', styled(ONE, fill('808080') + bevel('<a:bevelT/>')))
    add('Bevel, balanced light', styled(ONE, fill('808080') + bevel('<a:bevelT w="152400" h="50800"/>', rig='balanced')))
    add('Bevel, flat light', styled(ONE, fill('808080') + bevel('<a:bevelT w="152400" h="50800"/>', rig='flat')))
    add('Angled bevel', styled(ONE, fill('808080') + bevel('<a:bevelT w="152400" h="50800" prst="angle"/>')))
    add('Bevels of bars', styled(g.bar_group('bar', 2), fill(BLUE) + bevel(top, turn=turned), fill(ORANGE) + bevel(top, turn=turned)), g.axes('l', 'b'))
    add('Bevels of slices', styled(g.pie_group(4), bevel(top, turn=turned)), '')
    add('Wide bevels of slices', styled(g.pie_group(4), bevel('<a:bevelT w="152400" h="50800"/>')), '')
    add('Bevels of a ring', styled(g.doughnut_group(1), bevel('<a:bevelT w="152400" h="50800"/>')), '')
    add('Bevel of an area', styled(g.area_group(1), fill('808080') + bevel('<a:bevelT w="152400" h="50800"/>')))
    add('Bevel wider than the columns', styled(ONE, fill('808080') + bevel('<a:bevelT w="635000" h="254000"/>')))
    add('Bevel and outline', styled(ONE, fill('808080') + line(3, 'C00000') + bevel('<a:bevelT w="152400" h="50800"/>')))
    add('Bevel and shadow', styled(ONE, fill('808080') + bevel('<a:bevelT w="152400" h="50800"/>').replace('<a:effectLst/>', effects(HARD))))
    add('Bevel of a gradient', styled(ONE, '<a:gradFill><a:gsLst><a:gs pos="0">%s</a:gs><a:gs pos="100000">%s</a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>' % (rgb(BLUE), rgb(ORANGE)) + bevel(top)))
    add('Light without a bevel', styled(ONE, fill('808080') + bevel('')))


def theme_effects():
    """Theme effects that tell apart which of them a chart style uses."""
    raised = bevel('<a:bevelT w="152400" h="50800"/>').replace('<a:effectLst/>', '')
    styles = ''.join('<a:effectStyle>%s</a:effectStyle>' % (effects(shadow(0, 127000, 45, 100, color)) + more)
                     for color, more in (('FF0000', ''), ('00B050', ''), ('0070C0', raised)))
    g.THEME = re.sub('<a:effectStyleLst>.*</a:effectStyleLst>', '<a:effectStyleLst>%s</a:effectStyleLst>' % styles, g.THEME)
    for style in (2, 10, 18, 26, 34, 42):
        add('Columns, style %d' % style, g.bar_group('col', 2), style=style)
    for style in (2, 18, 26, 34):
        add('Lines, style %d' % style, g.line_group(2), style=style)
    add('Pie, style 26', g.pie_group(4), '', style=26)
    add('Filled columns, style 26', styled(TWO, fill(BLUE), fill(ORANGE)), style=26)
    add('No effects, style 26', styled(TWO, fill(BLUE) + '<a:effectLst/>', fill(ORANGE)), style=26)
    add('Areas, style 26', g.area_group(1), style=26)
    add('Scatter, style 26', g.scatter_group(1), g.axes(scatter=True), style=26)
    add('Plot area, style 26', g.bar_group('col', 1), style=26, plot=fill('FFF2CC'), area=fill('E2EFDA'))


if __name__ == '__main__':
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE
    for file_name, charts in (('effects.pptx', shadows), ('bevels.pptx', bevels), ('theme-effects.pptx', theme_effects)):
        g.SLIDES = []
        charts()
        g.build_presentation(folder / file_name)
        print(file_name, len(g.SLIDES))
