using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointChart {
        /// <summary>
        ///     Updates the native chart from the shared OfficeIMO chart contract. Advanced imported charts keep their native
        ///     chart group and update their series in place; their series count can't change.
        /// </summary>
        public PowerPointChart UpdateData(OfficeChartData data) {
            ArgumentNullException.ThrowIfNull(data);
            if (IsExtended) return UpdateExtendedData(data);
            PowerPointImportedChartReport imported = InspectImportedContent();
            if (AdvancedChartProjections.ContainsKey(imported.Family)) {
                return UpdateImportedData(data);
            }
            if (!TryGetSnapshotForUpdate(out PowerPointChartSnapshot current)) {
                throw new NotSupportedException(
                    "The current chart kind cannot be updated through the shared OfficeIMO chart contract.");
            }
            OfficeChartType chartKind = MapKind(current.ChartKind);
            OfficeOpenXmlChartWriter.ValidateSharedChartData(data, chartKind);

            IOfficeChartPart chartPart = SharedChartPart;
            IOfficeChartEmbeddedPackage? embedded = OfficeOpenXmlChartWriter.GetSharedEmbeddedWorkbook(chartPart);
            if (chartKind == OfficeChartType.Bubble && embedded == null) {
                throw new NotSupportedException(
                    "Bubble chart data cannot be updated without an embedded workbook.");
            }
            byte[]? workbookBytes = embedded != null ? OfficeOpenXmlChartWriter.BuildWorkbook(data, chartKind) : null;
            Action? preserveBindings = embedded != null ? OfficeOpenXmlChartWriter.PrepareSharedWorkbookBindings(
                chartPart, data.Series.Select(series => series.Values.Count).ToArray()) : null;
            PowerPointChartAxisIdGenerator.EnsureSeeded(ChartPartRef.Document);
            OfficeOpenXmlChartWriter.UpdateSharedChartData(chartPart, data, chartKind,
                ColorTheme, OwnerColorScheme);
            preserveBindings?.Invoke();

            embedded?.Replace(workbookBytes!);
            MarkChartEdited();
            return this;
        }

        /// <summary>Creates a deterministic plain-text data summary from the current native chart.</summary>
        public string CreateDataSummary() {
            if (!TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot)) {
                throw new NotSupportedException("The current chart cannot be represented by the shared chart snapshot contract.");
            }
            return OfficeChartAccessibility.CreateDataSummary(snapshot.ChartType, snapshot.Data);
        }

        /// <summary>Applies native alternative text and optionally includes a plain-text data summary.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointChart SetAccessibility(string alternativeText, string? dataSummary = null,
            bool includeDataSummary = true) {
            ArgumentException.ThrowIfNullOrWhiteSpace(alternativeText);
            string resolved = dataSummary ?? (includeDataSummary ? CreateDataSummary() : string.Empty);
            AltText = includeDataSummary && !string.IsNullOrWhiteSpace(resolved)
                ? alternativeText.Trim() + Environment.NewLine + Environment.NewLine + "Data summary:" +
                  Environment.NewLine + resolved.Trim()
                : alternativeText.Trim();
            return this;
        }

        /// <summary>Tries to expose the current chart through the shared dependency-free chart contract.</summary>
        public bool TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot) {
            bool drawn = !IsExtended || IsDrawnExtended;
            snapshot = null!;
            return drawn && TryGetOfficeSnapshot(null, null, out snapshot, out _, out _) || IsExtended && TryReadExtended(out snapshot);
        }

        /// <summary>Projects the chart at an optional logical extent (point units by default) and reports why an unsupported chart cannot be projected.</summary>
        internal bool TryGetOfficeSnapshot(double? width, double? height, out OfficeChartSnapshot snapshot,
            out string? failureReason, out string? projectionNotice) {
            projectionNotice = null;
            if (!TryGetSnapshot(out PowerPointChartSnapshot powerPointSnapshot, out failureReason)) {
                snapshot = null!;
                failureReason ??= "The chart could not be projected.";
                return false;
            }
            if (powerPointSnapshot.Data.Series.Any(item => item.BubbleSizes != null && item.XValues == null)) {
                snapshot = null!;
                failureReason = "The bubble sizes are missing X values.";
                return false;
            }
            snapshot = PowerPointChartSnapshotMapper.ToOfficeSnapshot(powerPointSnapshot,
                width ?? powerPointSnapshot.Width.ToPoints(), height ?? powerPointSnapshot.Height.ToPoints());

            if (IsExtended) snapshot = OfficeOpenXmlChartExReader.AsStoredType(snapshot, ChartSpaceNode);
            if (!IsExtended && HasUnprojectedNativeAxisUnits(snapshot.Layout) ||
                OfficeChartDrawingRenderer.HasUnsupportedAxisUnitBudget(snapshot)) {
                snapshot = null!;
                failureReason = "The chart axis units cannot be projected.";
                return false;
            }
            projectionNotice = powerPointSnapshot.ProjectionNotice;
            return true;
        }

        private bool HasUnprojectedNativeAxisUnits(OfficeChartLayout layout) {
            OfficeXmlNode secondaryAxis = OfficeOpenXmlChartSecondaryAxis.Resolve(PlotAreaNode);
            foreach (OfficeXmlNode axis in ChartSpaceNode.ContentDescendants(CNs, "valAx")) {
                bool secondary = axis == secondaryAxis;
                // The other axis sets the scale of a deleted one.
                if (secondaryAxis.Exists && IsHiddenAxis(axis)) continue;
                string? position = axis.ChildVal(CNs, "axPos");
                OfficeXmlNode majorUnit = axis.Child(CNs, "majorUnit"), minorUnit = axis.Child(CNs, "minorUnit");
                if (position == null && (majorUnit.Exists || minorUnit.Exists)) return true;
                bool horizontal = position is "b" or "t";
                double? projectedMajor = secondary ? layout.SecondaryValueAxis?.MajorUnit :
                    horizontal ? layout.HorizontalAxisMajorUnit : layout.VerticalAxisMajorUnit;
                double? projectedMinor = secondary ? layout.SecondaryValueAxis?.MinorUnit :
                    horizontal ? layout.HorizontalAxisMinorUnit : layout.VerticalAxisMinorUnit;
                if (majorUnit.DoubleVal() is double major &&
                    major != projectedMajor ||
                    minorUnit.DoubleVal() is double minor &&
                    minor != projectedMinor) return true;
            }
            return false;
        }

        private OfficeChartStyle? ReadSharedTextStyle(OfficeXmlNode chart) {
            return TryReadSharedTextStyle(chart,
                out OfficeChartStyle? style)
                ? style
                : null;
        }

        private bool TryReadSharedTextStyle(OfficeXmlNode chart, out OfficeChartStyle? style) =>
            new OfficeOpenXmlChartTextReader(GetChartThemeFontScheme()).TryReadSharedTextStyle(chart, out style);

        private static string? ReadChartDefaultTypeface(OfficeXmlNode chart) =>
            OfficeOpenXmlChartTextReader.ReadChartDefaultTypeface(chart);

        private bool TryReadAxisTitleTypeface(OfficeXmlNode chart, string? chartDefaultTypeface, out string? axisTitleFont) =>
            new OfficeOpenXmlChartTextReader(GetChartThemeFontScheme()).TryReadAxisTitleTypeface(chart, chartDefaultTypeface, out axisTitleFont);

        private OfficeXmlNode GetChartThemeFontScheme() => PowerPointChartPart.HostScheme(OwnerPartRef, "fontScheme");

        private static HashSet<uint> GetHiddenLegendSeriesIndexes(OfficeXmlNode chart) {
            var result = new HashSet<uint>();
            foreach (OfficeXmlNode entry in chart.Child(CNs, "legend").Children(CNs, "legendEntry")) {
                if (IsOn(entry.Child(CNs, "delete")) &&
                    entry.Child(CNs, "idx").UIntVal() is uint seriesIndex) {
                    result.Add(seriesIndex);
                }
            }
            return result;
        }

        private static OfficeChartType MapKind(PowerPointChartSnapshotKind kind) =>
            PowerPointChartSnapshotMapper.MapKind(kind);
    }
}
