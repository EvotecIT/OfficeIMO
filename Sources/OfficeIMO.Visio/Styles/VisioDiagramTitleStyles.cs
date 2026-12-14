using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    internal static class VisioDiagramTitleStyles {
        public static VisioTextStyle Create(VisioStyleTheme theme, double minimumSize = 20D) {
            VisioTextStyle style = theme.TitleText?.Clone()
                ?? theme.Emphasis.TextStyle?.Clone()
                ?? new VisioTextStyle();
            style.FontFamily = string.IsNullOrWhiteSpace(style.FontFamily) ? "Aptos Display" : style.FontFamily;
            style.FontSizePoints = Math.Max(style.FontSizePoints ?? 0D, minimumSize);
            style.Bold = true;
            if (!style.Color.HasValue || style.Color.Value.A == 0) {
                style.Color = Color.FromRgb(32, 55, 75);
            }
            style.HorizontalAlignment = OfficeAlignment.Center;
            style.VerticalAlignment = OfficeTextVerticalAlignment.Center;
            return style;
        }
    }
}
