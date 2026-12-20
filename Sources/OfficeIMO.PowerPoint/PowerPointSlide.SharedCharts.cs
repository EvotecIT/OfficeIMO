using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        /// Adds a native chart from the shared OfficeIMO chart contract. Supports all shared chart kinds,
        /// per-series combo kinds, and primary or secondary value axes where the selected families are compatible.
        /// </summary>
        /// <param name="type">The chart type.</param>
        /// <param name="data">The categories and series.</param>
        /// <param name="options">
        ///     Title, size and accessibility; <see cref="PowerPointChartOptions" /> also places the chart. Another format's
        ///     chart options are rejected.
        /// </param>
        /// <exception cref="ArgumentException">The options belong to another format.</exception>
        [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026, RS0027 // The typed AddChart overloads take other data arguments, so no call is ambiguous.
        public PowerPointChart AddChart(OfficeChartType type, OfficeChartData data, OfficeChartOptions? options = null) {
#pragma warning restore RS0026, RS0027
            ArgumentNullException.ThrowIfNull(data);
            if (options != null && options.GetType() != typeof(OfficeChartOptions) && options is not PowerPointChartOptions) {
                throw new ArgumentException("These chart options belong to another format; use OfficeChartOptions or PowerPointChartOptions.",
                    nameof(options));
            }
            OfficeChartType chartKind = type;
            var placement = options as PowerPointChartOptions;
            bool automatic = placement?.Left == null && placement?.Top == null && options?.Width == null && options?.Height == null;
            OfficeRect defaults = placement?.Left is OfficeLength x && placement?.Top is OfficeLength y &&
                options?.Width is OfficeLength w && options?.Height is OfficeLength h
                ? new OfficeRect(x, y, w, h) : GetAuthoringContentBounds(automatic);
            long nativeLeft = (placement?.Left ?? defaults.Left).ToEmus();
            long nativeTop = (placement?.Top ?? defaults.Top).ToEmus();
            long nativeWidth = (options?.Width ?? defaults.Width).ToEmus();
            long nativeHeight = (options?.Height ?? defaults.Height).ToEmus();
            if (nativeWidth <= 0) throw new ArgumentOutOfRangeException(nameof(options), "Chart width must be positive.");
            if (nativeHeight <= 0) throw new ArgumentOutOfRangeException(nameof(options), "Chart height must be positive.");
            bool extended = OfficeOpenXmlChartExWriter.IsChartExKind(type);
            if (extended) PowerPointChart.ValidateExtendedData(type, data);
            byte[] workbookBytes = OfficeOpenXmlChartWriter.BuildWorkbook(PowerPointChart.WorkbookData(type, data), chartKind);
            PowerPointChart chart = AddChartInternal(workbookBytes, (chartPart, embeddedRelId) =>
                OfficeOpenXmlChartWriter.PopulateSharedChart(chartPart, embeddedRelId, data, chartKind,
                    AuthoringTheme),
                nativeLeft, nativeTop, nativeWidth, nativeHeight,
                extended ? id => PowerPointChart.ExtendedMarkup(type, data, options?.Title, id, AuthoringTheme) : null);
            if (!extended && options?.Title != null) chart.SetTitle(options.Title);
            ApplySharedChartAccessibility(chart, data, chartKind, options);
            if (automatic) AttachAuthoringContent(chart);
            return chart;
        }

        private static void ApplySharedChartAccessibility(PowerPointChart chart, OfficeChartData data,
            OfficeChartType chartKind, OfficeChartOptions? options) {
            if (options == null) return;
            if (options.Decorative) {
                chart.Decorative = true;
                return;
            }
            string? alternativeText = OfficeChartAccessibility.ResolveAltText(options, chartKind, data);
            if (alternativeText != null) chart.AltText = alternativeText;
            if (!string.IsNullOrWhiteSpace(options.AltTextTitle)) chart.AltTextTitle = options.AltTextTitle;
        }
    }
}
