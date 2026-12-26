using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>
/// The text, lines and surfaces Office gives a chart that stores no formatting for them, which follow from the
/// classic chart style and the theme.
/// </summary>
internal sealed class OfficeOpenXmlChartAutomaticFrame {
    /// <summary>The size of chart text without a stored one, in points.</summary>
    internal const double TextSize = 10D;

    /// <summary>The size of a title whose runs and paragraph defaults store none, in points.</summary>
    internal const double PlainTitleSize = 18D;

    /// <summary>The font of a title whose runs and paragraph defaults store none.</summary>
    internal const string PlainTitleFont = "Arial";

    /// <summary>The width of chart lines without a stored one, in points.</summary>
    internal const double LineWidth = 1D;

    private OfficeOpenXmlChartAutomaticFrame(OfficeXmlNode chartSpace, OfficeXmlNode scheme, OfficeXmlNode colorMap, bool presentation) {
        int style = OfficeOpenXmlChartAutomaticColors.ReadStyle(chartSpace);
        OfficeColor text = OfficeOpenXmlChartAutomaticColors.ResolveTheme("tx1", scheme, colorMap) ?? OfficeColor.Black;
        OfficeColor background = OfficeOpenXmlChartAutomaticColors.ResolveTheme("bg1", scheme, colorMap) ?? OfficeColor.White;
        bool dark = style > 40;
        Line = PlainTitle = text;
        Text = dark ? background : text;
        MinorGridline = Tint(dark ? 0.9D : 0.5D);
        Background = dark ? text : background;
        Border = Tint(0.75D);
        // PowerPoint leaves the charts of the first 32 styles unfilled and unframed; Word and Excel do not.
        ShowBackground = !presentation || style > 32;
        ShowBorder = !dark && ShowBackground;
        PlotBackground = dark ? Tint(0.95D) :
            style > 34 ? OfficeOpenXmlChartAutomaticColors.ResolveTheme("accent" + (style - 34).ToString(System.Globalization.CultureInfo.InvariantCulture), scheme, colorMap) :
            style > 32 ? Tint(0.2D) :
            presentation ? null : background;

        OfficeColor Tint(double ratio) => OfficeOpenXmlChartAutomaticColors.ChartTint(text, ratio);
    }

    internal static OfficeOpenXmlChartAutomaticFrame Read(OfficeXmlNode chartSpace, OfficeXmlNode scheme, OfficeXmlNode colorMap, bool presentation = false) =>
        new(chartSpace, scheme, colorMap, presentation);

    /// <summary>Axis labels, data labels, legends and the titles that follow the chart text.</summary>
    internal OfficeColor Text { get; }

    /// <summary>Titles that do not follow the chart text; they stay dark on the dark styles.</summary>
    internal OfficeColor PlainTitle { get; }

    /// <summary>Axis lines and major gridlines.</summary>
    internal OfficeColor Line { get; }
    internal OfficeColor MinorGridline { get; }
    internal OfficeColor Background { get; }
    internal OfficeColor Border { get; }
    internal OfficeColor? PlotBackground { get; }
    internal bool ShowBackground { get; }
    internal bool ShowBorder { get; }

    /// <summary>The automatic look with the fonts of <paramref name="text"/>, for a chart whose formatting cannot be read.</summary>
    internal OfficeChartStyle Apply(OfficeChartStyle? text) {
        OfficeLength width = OfficeLength.Points(LineWidth);
        return (text ?? new OfficeChartStyle()) with {
            BackgroundColor = Background, BorderColor = Border, ChartBorderWidth = width, ShowBackground = ShowBackground, ShowBorder = ShowBorder,
            PlotAreaBackgroundColor = PlotBackground, TextColor = Text, MutedTextColor = Text, AxisTitleColor = PlainTitle, TitleColor = PlainTitle,
            TitleFontSize = OfficeLength.Points(PlainTitleSize), TitleFontStyle = OfficeFontStyle.Regular,
            CategoryAxisColor = Line, ValueAxisColor = Line, CategoryAxisLineWidth = width, ValueAxisLineWidth = width,
            GridlineColor = Line, GridlineWidth = width, CategoryMinorGridlineColor = MinorGridline, ValueMinorGridlineColor = MinorGridline
        };
    }
}
