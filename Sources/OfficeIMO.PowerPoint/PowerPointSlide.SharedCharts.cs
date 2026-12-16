using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        /// Adds a native chart from the shared OfficeIMO chart contract. Supports all shared chart kinds,
        /// per-series combo kinds, and primary or secondary value axes where the selected families are compatible.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026, RS0027 // The typed AddChart overloads take other data arguments, so no call is ambiguous.
        public PowerPointChart AddChart(OfficeChartType chartKind, OfficeChartData data, OfficeChartOptions? options = null) {
#pragma warning restore RS0026, RS0027
            ArgumentNullException.ThrowIfNull(data);
            var placement = options as PowerPointChartOptions;
            bool automatic = placement?.Left == null && placement?.Top == null && options?.Width == null && options?.Height == null;
            PowerPointLayoutBox defaults = placement?.Left is OfficeLength x && placement?.Top is OfficeLength y &&
                options?.Width is OfficeLength w && options?.Height is OfficeLength h
                ? new PowerPointLayoutBox(x, y, w, h) : GetAuthoringContentBounds(automatic);
            long nativeLeft = (placement?.Left ?? defaults.Left).ToEmus();
            long nativeTop = (placement?.Top ?? defaults.Top).ToEmus();
            long nativeWidth = (options?.Width ?? defaults.Width).ToEmus();
            long nativeHeight = (options?.Height ?? defaults.Height).ToEmus();
            if (nativeWidth <= 0) throw new ArgumentOutOfRangeException(nameof(options), "Chart width must be positive.");
            if (nativeHeight <= 0) throw new ArgumentOutOfRangeException(nameof(options), "Chart height must be positive.");
            byte[] workbookBytes = OfficeOpenXmlChartWriter.BuildWorkbook(data, chartKind);
            PowerPointChart chart = AddChartInternal(workbookBytes, (chartPart, embeddedRelId) =>
                OfficeOpenXmlChartWriter.PopulateSharedChart(chartPart, embeddedRelId, data, chartKind,
                    AuthoringTheme),
                nativeLeft, nativeTop, nativeWidth, nativeHeight);
            if (options?.Title != null) chart.SetTitle(options.Title);
            if (placement?.Accessibility != null) ApplyChartAccessibility(chart, data, chartKind, placement.Accessibility);
            else ApplySharedChartAccessibility(chart, data, chartKind, options);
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
            if (!string.IsNullOrWhiteSpace(options.AltTextTitle)) chart.Title = options.AltTextTitle;
        }

        private static void ApplyChartAccessibility(PowerPointChart chart, OfficeChartData data,
            OfficeChartType chartKind, PowerPointChartAccessibilityOptions? options) {
            if (options == null) return;
            if (!string.IsNullOrWhiteSpace(options.Name)) chart.Name = options.Name;
            string? summary = options.DataSummary;
            if (string.IsNullOrWhiteSpace(summary) && options.IncludeDataSummaryInAlternativeText) {
                summary = PowerPointChart.CreateDataSummary(chartKind, data);
            }
            string? alternativeText = options.AlternativeText;
            if (options.IncludeDataSummaryInAlternativeText && !string.IsNullOrWhiteSpace(summary)) {
                alternativeText = string.IsNullOrWhiteSpace(alternativeText)
                    ? "Data summary:" + Environment.NewLine + summary!.Trim()
                    : alternativeText!.Trim() + Environment.NewLine + Environment.NewLine + "Data summary:" +
                      Environment.NewLine + summary!.Trim();
            }
            if (!string.IsNullOrWhiteSpace(alternativeText)) chart.AltText = alternativeText;
        }
    }
}
