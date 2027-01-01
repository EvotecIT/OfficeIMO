namespace OfficeIMO.Excel {
    /// <summary>
    /// The bar of one value: where it stands, in shares of the room a cell has for it, and its colors. Measured in the PDF files of Excel.
    /// </summary>
    internal sealed class ExcelDataBar {
        internal double StartRatio { get; private set; }

        internal double Ratio { get; private set; }

        /// <summary>The middle of the axis between negative and positive values, or null where the cell shows none.</summary>
        internal double? AxisRatio { get; private set; }

        /// <summary>Whether the bar grows from right to left, so that its full color is on the right.</summary>
        internal bool GrowsLeft { get; private set; }

        internal OfficeColor Color { get; private set; }

        internal bool IsGradient { get; private set; }

        internal OfficeColor? BorderColor { get; private set; }

        internal OfficeColor AxisColor { get; private set; }

        /// <summary>Excel fades data bars to a light tint, so the value on top stays readable.</summary>
        internal OfficeColor? EndColor => IsGradient ? OfficeColor.FromRgb(Tint(Color.R), Tint(Color.G), Tint(Color.B)) : null;

        private static byte Tint(byte channel) => (byte)Math.Round(channel + (255 - channel) * 0.84D);

        /// <summary>The bar of a value whose rule runs from <paramref name="min"/> to <paramref name="max"/>.</summary>
        internal static ExcelDataBar Create(ExcelConditionalFormat rule, double value, double min, double max) {
            bool negative = value < 0D;
            bool extended = rule.Source == ExcelConditionalFormattingSource.Office2010Extension;
            OfficeColor color = rule.DataBarColor ?? default;
            OfficeColor? border = rule.DataBarBorder == true ? rule.DataBarBorderColor : null;
            if (extended && negative) {
                if (rule.DataBarNegativeColorSameAsPositive != true) color = rule.DataBarNegativeColor ?? color;
                if (border.HasValue && rule.DataBarNegativeBorderColorSameAsPositive == false) border = rule.DataBarNegativeBorderColor ?? border;
            }
            var bar = new ExcelDataBar {
                Color = color, IsGradient = rule.DataBarGradient != false, BorderColor = border, AxisColor = rule.DataBarAxisColor ?? OfficeColor.Black
            };
            if (max <= min) {
                bar.Ratio = 1D;
            } else if (extended && rule.DataBarAxisPosition != ExcelDataBarAxisPosition.None
                && (rule.DataBarAxisPosition == ExcelDataBarAxisPosition.Middle || min <= 0D && max >= 0D)) {
                bar.PlaceAtAxis(rule, Math.Max(min, Math.Min(max, value)), min, max);
            } else {
                bar.PlaceAtEdge(rule, value, min, max);
            }
            if (extended && rule.DataBarDirection == ExcelDataBarDirection.RightToLeft) {
                bar.StartRatio = Math.Max(0D, 1D - bar.StartRatio - bar.Ratio);
                bar.AxisRatio = 1D - bar.AxisRatio;
                bar.GrowsLeft = !bar.GrowsLeft;
            }
            return bar;
        }

        /// <summary>
        /// Without an axis the bars run from the least to the greatest length of the rule, which are 10 and 90 percent of the cell
        /// unless the rule states others. Negative values are then only shorter than the others.
        /// </summary>
        private void PlaceAtEdge(ExcelConditionalFormat rule, double value, double min, double max) {
            double least = Math.Min(100U, rule.DataBarMinimumLength ?? Math.Min(10U, rule.DataBarMaximumLength ?? 10U)) / 100D;
            double greatest = Math.Max(least, Math.Min(100U, rule.DataBarMaximumLength ?? 90U) / 100D);
            Ratio = least + (greatest - least) * Math.Max(0D, Math.Min(1D, (value - min) / (max - min)));
        }

        /// <summary>
        /// Bars grow away from an axis at zero, or in the middle of the cell. Half the least length is kept free at both edges and
        /// added to every bar. The greatest length has no effect here. An axis at the edge of the cell is not drawn.
        /// </summary>
        private void PlaceAtAxis(ExcelConditionalFormat rule, double value, double min, double max) {
            double gap = Math.Min(50U, rule.DataBarMinimumLength ?? 10U) / 200D, room = 1D - gap * 4D;
            bool middle = rule.DataBarAxisPosition == ExcelDataBarAxisPosition.Middle;
            double range = middle ? Math.Max(-min, max) * 2D : max - min;
            double axis = gap * 2D + room * (middle ? 0.5D : -min / range);
            Ratio = value == 0D ? 0D : gap + room * Math.Abs(value) / range;
            StartRatio = value < 0D ? Math.Max(0D, axis - Ratio) : Math.Min(1D, axis);
            Ratio = Math.Min(Ratio, 1D - StartRatio);
            GrowsLeft = value < 0D;
            if (axis > 0.0001D && axis < 0.9999D) AxisRatio = axis;
        }
    }
}
