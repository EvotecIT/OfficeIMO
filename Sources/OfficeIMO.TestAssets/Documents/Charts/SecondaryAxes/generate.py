"""Reproduce the secondary value axis cohort using the chart package writer of the AutomaticColors fixtures."""
import importlib.util
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
CHARTS = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE.parent
spec = importlib.util.spec_from_file_location('automatic_colors', CHARTS / 'AutomaticColors' / 'generate.py')
g = importlib.util.module_from_spec(spec)
spec.loader.exec_module(g)
g.SLIDES = []

IDS, SECOND = '<c:axId val="5001"/><c:axId val="5002"/>', '<c:axId val="5003"/><c:axId val="5004"/>'
NAMES = ['One', 'Two', 'Three', 'Four']
VALUES = ('<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>')
NONE = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>'


def line(color, points=1.0, dash=''):
    return '<c:spPr><a:ln w="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill>%s</a:ln></c:spPr>' % (points * 12700, color, '<a:prstDash val="%s"/>' % dash if dash else '')


def text(size=None, bold=None, color=None, font=None):
    attributes = ('' if size is None else ' sz="%d"' % (size * 100)) + ('' if bold is None else ' b="%d"' % bold)
    fill = '' if color is None else '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % color
    face = '' if font is None else '<a:latin typeface="%s"/>' % font
    return '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr%s>%s%s</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>' % (attributes, fill, face)


def title(value):
    return ('<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>%s</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>' % value)


def value_axis(first, look='', ticks='none', minor='none', labels='nextTo', letters='', delete=0, grid='', name='', horizontal=False, crosses='autoZero', scale='<c:orientation val="minMax"/>', units=''):
    ids = (5002, 5001) if first else (5004, 5003)
    place = ('b' if first else 't') if horizontal else ('l' if first else 'r')
    return ('<c:valAx><c:axId val="%d"/><c:scaling>%s</c:scaling><c:delete val="%d"/><c:axPos val="%s"/>%s%s<c:numFmt formatCode="General" sourceLinked="1"/>'
            '<c:majorTickMark val="%s"/><c:minorTickMark val="%s"/><c:tickLblPos val="%s"/>%s%s<c:crossAx val="%d"/><c:crosses val="%s"/><c:crossBetween val="between"/>%s</c:valAx>'
            % (ids[0], scale, delete, place, grid, name, ticks, minor, labels, look, letters, ids[1], crosses if first else 'max', units))


def display_units(name, label=True):
    return '<c:dispUnits><c:builtInUnit val="%s"/>%s</c:dispUnits>' % (name, '<c:dispUnitsLbl/>' if label else '')


def category_axis(first, horizontal=False, look=''):
    ids = (5001, 5002) if first else (5003, 5004)
    return ('<c:catAx><c:axId val="%d"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="%d"/><c:axPos val="%s"/><c:numFmt formatCode="General" sourceLinked="1"/>'
            '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>%s<c:crossAx val="%d"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/>'
            '<c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>' % (ids[0], 0 if first else 1, 'l' if horizontal else 'b', look, ids[1]))


def columns(index, values, ids, direction='col'):
    return ('<c:barChart><c:barDir val="%s"/><c:grouping val="clustered"/><c:varyColors val="0"/>%s<c:gapWidth val="%d"/>%s</c:barChart>'
            % (direction, g.series(index, values, NAMES, extra='<c:invertIfNegative val="0"/>'), 150 if index == 0 else 400, ids))


def lines(index, values, ids):
    return ('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>%s<c:marker val="1"/>%s</c:lineChart>'
            % (g.series(index, values, NAMES).replace('</c:ser>', '<c:smooth val="0"/></c:ser>'), ids))


def add(name, primary=None, secondary=None, horizontal=False, numbers=((4, 7, 3, 6), (40, 25, 90, 60)), values=False):
    first, second = value_axis(True, horizontal=horizontal, **(primary or {})), value_axis(False, horizontal=horizontal, **(secondary or {}))
    group = columns(0, numbers[0], IDS, 'bar') + columns(1, numbers[1], SECOND, 'bar') if horizontal else columns(0, numbers[0], IDS) + lines(1, numbers[1], SECOND)
    if values:
        group = group.replace('<c:cat>', VALUES + '<c:cat>')
    g.SLIDES.append((name, g.chart_xml(name, group, category_axis(True, horizontal) + first + second + category_axis(False, horizontal), legend=False), None, None))


RED, BLUE = line('FF0000', 2), line('0000FF', 3, 'dash')
for horizontal, kind in ((False, 'Columns and line'), (True, 'Bars')):
    add(kind + ', automatic lines', horizontal=horizontal)
    add(kind + ', secondary without a line', None, dict(look=NONE, ticks='out'), horizontal)
    add(kind + ', primary without a line', dict(look=NONE, ticks='out'), dict(ticks='out'), horizontal)
    add(kind + ', two lines', dict(look=RED, ticks='out', minor='in'), dict(look=BLUE, ticks='cross', minor='out'), horizontal)
    add(kind + ', only a secondary line', dict(look=NONE), dict(look=RED, ticks='in'), horizontal)
    add(kind + ', secondary text', dict(letters=text(12, 1, '00B050')), dict(letters=text(18, 0, 'C00000')), horizontal)
    add(kind + ', only secondary text', None, dict(letters=text(18, 1, 'C00000', 'Georgia')), horizontal)
    add(kind + ', only primary text', dict(letters=text(18, 1, 'C00000', 'Georgia')), None, horizontal)
    add(kind + ', secondary labels off', None, dict(labels='none', ticks='out'), horizontal)
    add(kind + ', primary labels off', dict(labels='none', ticks='out'), dict(ticks='out'), horizontal)
    add(kind + ', secondary labels low', None, dict(labels='low', ticks='out'), horizontal)
    add(kind + ', secondary deleted', None, dict(delete=1), horizontal)
    add(kind + ', primary deleted', dict(delete=1), dict(ticks='out'), horizontal)
    add(kind + ', secondary gridlines', dict(grid='<c:majorGridlines/>'), dict(grid='<c:majorGridlines>%s</c:majorGridlines>' % RED), horizontal)
    add(kind + ', only secondary gridlines', None, dict(grid='<c:majorGridlines>%s</c:majorGridlines>' % RED), horizontal)
    add(kind + ', titles', dict(name=title('Primary')), dict(name=title('Secondary'), look=NONE, letters=text(18, None, 'C00000')), horizontal)

g.build_presentation(HERE / 'secondary-axes.pptx')
print(len(g.SLIDES))

# Scales and display units, one chart per page of a Word document.
g.SLIDES = []
SMALL, LARGE, WIDE = (4, 7, 3, 6), (4000, 2500, 9000, 6000), (4, 250, 9000, 60)
LOG, REVERSED = '<c:logBase val="10"/><c:orientation val="minMax"/>', '<c:orientation val="maxMin"/>'
LOG_REVERSED = LOG.replace('minMax', 'maxMin')
for horizontal, kind in ((False, 'Columns and line'), (True, 'Bars')):
    add(kind + ', secondary units', None, dict(units=display_units('thousands')), horizontal, (SMALL, LARGE), True)
    add(kind + ', units without a label', None, dict(units=display_units('hundreds', False)), horizontal, (SMALL, LARGE), True)
    add(kind + ', units on both axes', dict(units=display_units('hundreds')), dict(units=display_units('thousands'), letters=text(14, 1, 'C00000')), horizontal, (WIDE, LARGE), True)
    add(kind + ', logarithmic secondary', None, dict(scale=LOG), horizontal, (SMALL, WIDE))
    add(kind + ', reversed secondary', None, dict(scale=REVERSED), horizontal)
    add(kind + ', reversed logarithmic secondary', None, dict(scale=LOG_REVERSED, units=display_units('hundreds')), horizontal, (SMALL, WIDE))
    add(kind + ', logarithmic, primary deleted', dict(delete=1), dict(scale=LOG), horizontal, (SMALL, WIDE))
    add(kind + ', logarithmic, secondary deleted', dict(scale=LOG), dict(delete=1), horizontal, (WIDE, SMALL))
    add(kind + ', reversed, primary deleted', dict(delete=1), dict(scale=REVERSED), horizontal)
    add(kind + ', reversed, secondary deleted', dict(scale=REVERSED), dict(delete=1), horizontal)
    add(kind + ', units, primary deleted', dict(delete=1), dict(units=display_units('thousands')), horizontal, (LARGE, WIDE), True)
    add(kind + ', units, secondary deleted', dict(units=display_units('thousands')), dict(delete=1), horizontal, (LARGE, WIDE), True)
    add(kind + ', logarithmic beside a deleted reversed', dict(scale=LOG), dict(delete=1, scale=REVERSED), horizontal, (WIDE, SMALL))

g.build_document(HERE / 'secondary-scales.docx')
g.build_presentation(HERE / 'secondary-scales.pptx')
print(len(g.SLIDES))
