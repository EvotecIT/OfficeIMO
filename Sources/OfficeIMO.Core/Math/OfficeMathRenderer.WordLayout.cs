using OfficeIMO.Internal;

namespace OfficeIMO.Drawing;

public static partial class OfficeMathRenderer {
    // Sizes and distances measured in PDFs saved by Word with Cambria Math at 11 and 22 points,
    // where Word departs from the OpenType MATH and MathML Core rules the engine follows otherwise.
    private sealed partial class LayoutEngine {
        private bool WordLayout => _options.WordLayout && _mathConstants != null;

        /// <summary>The thin space between a sum or integral sign with its limits and what follows.</summary>
        private double WordOperatorSpace(double scale) => FontSize(scale) / 6D;

        private static bool IsWordLargeOperator(OfficeMathExpression expression) => expression.Kind switch {
            OfficeMathKind.Operator => expression.LargeOperator == true,
            OfficeMathKind.Subscript or OfficeMathKind.Superscript or OfficeMathKind.SubSuperscript => IsWordLargeOperator(expression.Children[0]),
            _ => false
        };

        /// <summary>Word lets a fence fall a little short of its content before it takes the next larger one.</summary>
        private double WordFenceHeight(double height, double scale) => Math.Max(height * 0.79D, height - FontSize(scale) * 0.45D);

        /// <summary>Bars between the parts of a fence stand as tall as the fence, with no space beside them.</summary>
        /// <summary>The lists whose fence the font can't stretch, with the scale they were tried at.</summary>
        private readonly Dictionary<OfficeMathExpression, double> _listsWithoutFence = new(OfficeReferenceEqualityComparer<OfficeMathExpression>.Instance);

        private LayoutBox? WordBarList(OfficeMathExpression expression, double scale) {
            string separator = expression.SeparatorCharacter ?? ",";
            // The box-drawing line is how the file format names its default bar.
            if (separator == "\u2502") separator = "|";
            if (separator is not ("" or "|" or "\u2016")) return null;
            LayoutBox[] parts = expression.Children.Select(child => Layout(child, scale)).ToArray();
            double axis = MathAxis(scale);
            double target = WordFenceHeight(2D * Math.Max(parts.Max(part => part.Baseline) - axis, parts.Max(part => part.Height - part.Baseline) + axis), scale);
            var row = new List<LayoutBox>();
            bool AddFence(string text) {
                if (text.Length == 0) return true;
                if (StretchGlyph(text, scale, target) is not { } fence) return false;
                // Fences are centred on the math axis.
                var placed = new LayoutBox(fence.Width, fence.Height, fence.Height / 2D + axis);
                placed.Add(fence, 0D, 0D);
                row.Add(placed);
                return true;
            }
            if (!AddFence(expression.Character ?? "(")) return null;
            for (int index = 0; index < parts.Length; index++) {
                if (index > 0 && !AddFence(separator)) return null;
                row.Add(parts[index]);
            }
            if (!AddFence(expression.SecondaryCharacter ?? ")")) return null;
            double baseline = row.Max(item => item.Baseline);
            var box = new LayoutBox(row.Sum(item => item.Width), baseline + row.Max(item => item.Height - item.Baseline), baseline);
            double x = 0D;
            foreach (LayoutBox item in row) {
                box.Add(item, x, baseline - item.Baseline);
                x += item.Width;
            }
            return box;
        }

        private static bool IsCombiningMark(string text) =>
            text.Length == 1 && text[0] is >= '\u0300' and <= '\u036f' or >= '\u20d0' and <= '\u20ff';

        /// <summary>The widest form of an accent that stays inside its base.</summary>
        private LayoutBox? WordAccent(string text, double scale, double width) {
            if (!TryGlyph(text, scale, out IOfficeFontProgram? font, out OfficeMathGlyphData? data, out int glyph) ||
                !data!.Horizontal.TryGetValue(glyph, out OfficeMathGlyphConstruction? construction)) return null;
            double size = FontSize(scale), unit = size / font!.UnitsPerEm;
            int widest = glyph;
            foreach (var variant in construction.Variants) {
                if (variant.Advance * unit <= width) widest = variant.Glyph;
            }
            return widest == glyph ? null
                : OutlineBox(font, data, widest, text, size, GlyphContours(font, widest, text, size), tightInk: true);
        }

        /// <summary>
        /// Rows of a matrix or equation array: at least one line of text apart, and never closer than a third of an em.
        /// </summary>
        private LayoutBox WordGrid(IReadOnlyList<OfficeMathExpression> content, LayoutBox[,] cells, double[] widths, double[] baselines, double[] descents, bool aligned, string? alignment, double scale) {
            int rows = baselines.Length, columns = widths.Length;
            double em = FontSize(scale), line = em * 1.18D, clearance = em * 0.34D;
            bool IsEmpty(int row, int column) =>
                content[row * columns + column] is { Kind: OfficeMathKind.Text, Text: null or "" };
            for (int row = 0; aligned && row < rows; row++) {
                // An empty side of an alignment point has no height of its own.
                int[] filled = Enumerable.Range(0, columns).Where(column => !IsEmpty(row, column)).ToArray();
                if (filled.Length == 0) continue;
                baselines[row] = filled.Max(column => cells[row, column].Baseline);
                descents[row] = filled.Max(column => cells[row, column].Height - cells[row, column].Baseline);
            }
            var positions = new double[rows];
            for (int row = 0; row < rows; row++) {
                positions[row] = row == 0 ? baselines[0]
                    : positions[row - 1] + Math.Max(line, descents[row - 1] + clearance + baselines[row]);
            }
            double height = positions[rows - 1] + descents[rows - 1];
            // A row that marks no alignment point is centred over the first pair of columns, and widens the pair on both sides when it is longer.
            var centred = new bool[rows];
            if (aligned && columns > 1) {
                Array.Clear(widths, 0, columns);
                for (int row = 0; row < rows; row++) {
                    centred[row] = content[row * columns + 1].LayoutHint == OfficeMathLayoutHint.MissingCell;
                    for (int column = 0; !centred[row] && column < columns; column++)
                        if (!IsEmpty(row, column)) widths[column] = Math.Max(widths[column], cells[row, column].Width);
                }
            }
            double pair = columns > 1 ? widths[0] + widths[1] : 0D, widest = pair;
            for (int row = 0; row < rows; row++)
                if (centred[row]) widest = Math.Max(widest, cells[row, 0].Width);
            double side = (widest - pair) / 2D;
            var table = new LayoutBox(Sum(widths) + (aligned ? 0D : em * (columns - 1)) + side * 2D, height, height / 2D + MathAxis(scale));
            for (int row = 0; row < rows; row++) {
                if (centred[row]) {
                    table.Add(cells[row, 0], (widest - cells[row, 0].Width) / 2D, positions[row] - cells[row, 0].Baseline);
                    continue;
                }
                double x = side;
                for (int column = 0; column < columns; column++) {
                    LayoutBox cell = cells[row, column];
                    double free = widths[column] - cell.Width;
                    // Columns pair up around each alignment point, and Word leaves no gap between the pairs.
                    char place = aligned && columns > 1 ? column % 2 == 0 ? 'r' : 'l' : alignment?[column] ?? 'c';
                    double offset = place == 'l' ? 0D : place == 'r' ? free : free / 2D;
                    table.Add(cell, x + offset, positions[row] - cell.Baseline);
                    x += widths[column] + (aligned ? 0D : em) + (column == 1 ? side : 0D);
                }
            }
            return table;
        }

        /// <summary>A fraction without a bar, as in a binomial.</summary>
        private LayoutBox FontStack(LayoutBox upper, LayoutBox lower, double scale) {
            double up = MathValue(_compact ? OfficeMathConstant.StackTopShiftUp : OfficeMathConstant.StackTopDisplayStyleShiftUp, scale);
            double down = MathValue(_compact ? OfficeMathConstant.StackBottomShiftDown : OfficeMathConstant.StackBottomDisplayStyleShiftDown, scale);
            double gap = up - (upper.Height - upper.Baseline) + down - lower.Baseline;
            double missing = MathValue(_compact ? OfficeMathConstant.StackGapMin : OfficeMathConstant.StackDisplayStyleGapMin, scale) - gap;
            if (missing > 0D) {
                up += missing / 2D;
                down += missing / 2D;
            }
            double baseline = Math.Max(0D, up + upper.Baseline);
            double width = Math.Max(upper.Width, lower.Width);
            var box = new LayoutBox(width, baseline + Math.Max(0D, down + lower.Height - lower.Baseline), baseline);
            box.Add(upper, (width - upper.Width) / 2D, 0D);
            box.Add(lower, (width - lower.Width) / 2D, baseline + down - lower.Baseline);
            return box;
        }

        /// <summary>A skewed fraction: full-size parts either side of the math axis, with the slash drawn as tall as both.</summary>
        private LayoutBox WordSkewedFraction(OfficeMathExpression expression, double scale) {
            LayoutBox numerator = Layout(expression.Children[0], scale), denominator = Layout(expression.Children[1], scale);
            double axis = MathAxis(scale), gap = MathValue(OfficeMathConstant.SkewedFractionVerticalGap, scale);
            double height = numerator.Height + gap + denominator.Height;
            double natural = Text("/", scale, tightInk: true).Height;
            LayoutBox slash = Text("/", scale * Math.Max(1D, height * 0.92D / Math.Max(0.01D, natural)), tightInk: true);
            double baseline = Math.Max(0D, axis + gap / 2D + numerator.Height);
            double space = MathValue(OfficeMathConstant.SkewedFractionHorizontalGap, scale);
            double middle = numerator.Width + space / 2D;
            double left = Math.Min(0D, middle - slash.Width / 2D);
            double width = Math.Max(numerator.Width + space + denominator.Width, middle + slash.Width / 2D) - left;
            var box = new LayoutBox(width, Math.Max(height, baseline), baseline);
            box.Add(numerator, -left, 0D);
            box.Add(slash, middle - slash.Width / 2D - left, (height - slash.Height) / 2D);
            box.Add(denominator, numerator.Width + space - left, numerator.Height + gap);
            return box;
        }
    }
}
