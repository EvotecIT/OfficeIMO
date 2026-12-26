"""Reproduce the fraction formats cohort using the existing chart package writer."""
import importlib.util
from pathlib import Path

HERE = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location('source_formats', HERE.parent / 'SourceFormats' / 'generate.py')
source = importlib.util.module_from_spec(spec)
spec.loader.exec_module(source)
g = source.g
g.SLIDES = []


def add(values, code):
    """One column per value, named after it, with its label in the fraction format."""
    group = source.bars([values], source.names([repr(value) for value in values]), extra=source.labels(source.code(code)))
    source.add('%s from %s' % (code, values[0]), group, source.axes(value=source.code('General')))


HUNDREDTHS = [n / 100 for n in range(100)]
for start in range(0, 100, 10):
    add(HUNDREDTHS[start:start + 10], '# ?/?')
IRREGULAR = [0.004, 0.0051, 0.0099, 0.0101, 0.0123, 0.0333, 0.0617, 0.1234, 0.1415926, 0.2071, 0.3101, 0.3333, 0.4142, 0.4567, 0.5005,
             0.6180339, 0.6667, 0.7182818, 0.7321, 0.8765, 0.9009, 0.9876, 0.9899, 0.9901, 0.9951]
for start in range(0, 25, 9):
    add(IRREGULAR[start:start + 9], '# ??/??')
for start in range(0, 25, 9):
    add(IRREGULAR[start:start + 9], '# ???/???')
MIXED = [1.1, 1.05, 2.3, 3.14159, 12.96, 0, 5, -0.1, -0.3, -2.75]
for code in ('# ?/?', '# ??/??', '0 ?/?', '?/?', '# ?/8', '# ??/16', '# ?/10'):
    add(MIXED, code)
add([0.05, 0.06, 0.0625, 0.1, 0.45, 0.5, 0.55, 0.9375, 0.94, 0.95], '# ?/8')
SIGNS = [-0.5, -0.01, 0.01, -0.04, -1.5, -0.96, 2]
for code in ('&quot;0/&quot;?/?', '? / ?', '0 0/0', '?/8'):
    add(SIGNS, code)

if __name__ == '__main__':
    g.build_presentation(HERE / 'fractions.pptx')
