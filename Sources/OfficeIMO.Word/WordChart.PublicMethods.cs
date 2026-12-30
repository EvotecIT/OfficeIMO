using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    // Partial class containing public methods for building chart content.
    public partial class WordChart {
        /// <summary>Sets the chart frame width and, when supplied, its height.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal WordChart SetSize(OfficeLength width, OfficeLength? height = null) {
            long widthEmus = width.ToEmus();
            long? heightEmus = height?.ToEmus();
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(widthEmus, nameof(width));
            if (heightEmus <= 0) throw new ArgumentOutOfRangeException(nameof(height));
            SetDrawingExtent(widthEmus, heightEmus);
            return this;
        }

        /// <summary>Reads persisted inline or anchored package geometry for this chart.</summary>
        public bool TryGetLayoutSnapshot(out WordDrawingLayoutInfo snapshot) => TryReadDrawingLayout(out snapshot);

        /// <summary>Fits chart width to its owning section or cell, optionally adjusting its height.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal WordChart SetWidthToPageContent(double fraction = 1.0, OfficeLength? height = null) {
            if (_paragraph == null) return this;
            try {
                var width = _paragraph.GetContentWidth()
                    * System.Math.Max(0.05, System.Math.Min(1.0, fraction));
                return SetSize(width, height);
            } catch { return this; }
        }

        /// <summary>Shows the legend at <paramref name="position"/>, adding one when the chart has none.</summary>
        /// <param name="position">Where the legend sits.</param>
        /// <param name="overlay">Whether the legend may overlap the plot area.</param>
        /// <returns>The current chart.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordChart SetLegend(OfficeChartLegendPosition position, bool overlay = false) {
            OfficeXmlNode chart = RequireClassicChart();
            OfficeXmlNode legend = SelectedChild(chart, NsC, "legend");
            if (legend.IsNone) {
                legend = NewC(chart, "legend");
                AddC(legend, "legendPos", position.ToOpenXmlToken());
                AddC(legend, "overlay", overlay);
                // The legend follows the plot area and precedes c:plotVisOnly; without it the legend goes at the end.
                OfficeChartXml.SetOrdered(chart, legend, CChartView.Order);
            } else {
                var entries = OfficeOpenXmlChartLegendEntries.Read(chart);
                OfficeChartXml.SetOrdered(legend, legend.CreateVal(NsC, "legendPos", position.ToOpenXmlToken()), CLegendView.Order);
                entries.Renumber(chart);
                legend.RemoveChildren(NsC, "overlay");
                OfficeChartXml.SetOrdered(legend, legend.CreateVal(NsC, "overlay", OfficeChartXml.Text(overlay)), CLegendView.Order);
            }
            SaveChartSpace();
            return this;
        }

        /// <summary>Removes the chart legend.</summary>
        /// <returns>The current chart.</returns>
        public WordChart HideLegend() {
            OfficeXmlNode legend = SelectedChild(RequireClassicChart(), NsC, "legend");
            if (!legend.IsNone) legend.Remove();
            SaveChartSpace();
            return this;
        }

        /// <summary>Sets the title of the category axis; an empty title removes it.</summary>
        /// <param name="title">Axis title text.</param>
        /// <param name="axisGroup">The axis pair the title belongs to.</param>
        /// <returns>The current chart.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordChart SetCategoryAxisTitle(string title, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) =>
            SetAxisTitle(category: true, title, axisGroup);

        /// <summary>Sets the title of the value axis; an empty title removes it.</summary>
        /// <param name="title">Axis title text.</param>
        /// <param name="axisGroup">The axis pair the title belongs to.</param>
        /// <returns>The current chart.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordChart SetValueAxisTitle(string title, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) =>
            SetAxisTitle(category: false, title, axisGroup);

        /// <summary>Formats the category axis title. Null arguments leave that setting unchanged.</summary>
        /// <returns>The current chart.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordChart SetCategoryAxisTitleTextStyle(OfficeLength? fontSize = null, bool? bold = null, bool? italic = null,
            OfficeColor? color = null, string? fontFamily = null, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) =>
            SetAxisTitleTextStyle(category: true, fontSize, bold, italic, color, fontFamily, axisGroup);

        /// <summary>Formats the value axis title. Null arguments leave that setting unchanged.</summary>
        /// <returns>The current chart.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordChart SetValueAxisTitleTextStyle(OfficeLength? fontSize = null, bool? bold = null, bool? italic = null,
            OfficeColor? color = null, string? fontFamily = null, OfficeChartAxisGroup axisGroup = OfficeChartAxisGroup.Primary) =>
            SetAxisTitleTextStyle(category: false, fontSize, bold, italic, color, fontFamily, axisGroup);

        /// <summary>
        /// Sets the color of a pie, 3-D pie or doughnut slice.
        /// </summary>
        /// <param name="index">Zero-based point index in the first series of the pie group.</param>
        /// <param name="color">The slice fill.</param>
        /// <returns>The current chart.</returns>
        public WordChart SetPieSliceColor(int index, OfficeIMO.OfficeColor color) {
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            OfficeXmlNode family = PieFamily;
            OfficeXmlNode series = family.IsNone ? default : family.Child(NsC, "ser");
            if (series.IsNone) return this;
            OfficeXmlNode dataPoint = default;
            foreach (OfficeXmlNode candidate in series.Children(NsC, "dPt")) {
                OfficeXmlNode pointIndex = candidate.Child(NsC, "idx");
                if (!pointIndex.IsNone && pointIndex.UIntVal() == (uint)index) {
                    dataPoint = candidate;
                    break;
                }
            }
            if (dataPoint.IsNone) {
                dataPoint = NewC(series, "dPt");
                AddC(dataPoint, "idx", (uint)index);
                dataPoint = series.InsertOrdered(dataPoint, CPieSerView.Order);
            }
            OfficeXmlNode shapeProperties = dataPoint.Child(NsC, "spPr");
            if (shapeProperties.IsNone) {
                OfficeXmlNode properties = NewC(dataPoint, "spPr");
                properties.Append(CreateChartFill(properties, color));
                dataPoint.Append(properties);
            } else {
                SetChartFill(shapeProperties, color);
            }
            SaveChartSpace();
            return this;
        }

        /// <summary>
        /// Sets the base fill of a filled cartesian, filled radar, bubble or 3-D line series, or the connecting
        /// stroke of a 2-D line, scatter or unfilled radar series. Explicit point and marker overrides are retained.
        /// </summary>
        /// <param name="seriesIndex">Zero-based series index in plot order.</param>
        /// <param name="color">The series color.</param>
        /// <returns>The current chart.</returns>
        public WordChart SetSeriesColor(int seriesIndex, OfficeIMO.OfficeColor color) {
            ApplyNativeSeriesColor(SeriesAt(seriesIndex), color);
            SaveChartSpace();
            return this;
        }

        private void ApplyNativeSeriesColor(OfficeXmlNode series, OfficeIMO.OfficeColor color) {
            OfficeOpenXmlChartAutomaticColors.ClearAutomaticSeriesColor(series);
            OfficeXmlNode properties = series.Child(NsC, "spPr");
            if (properties.IsNone) properties = OfficeChartXml.SetOrdered(series, NewC(series, "spPr"), SeriesOrderOf(series));
            OfficeXmlNode group = ContentParent(series);
            OfficeXmlNode radarStyle = group.LocalName == "radarChart" ? group.Child(NsC, "radarStyle") : default;
            bool line = group.LocalName == "lineChart" || group.LocalName == "scatterChart" ||
                group.LocalName == "radarChart" && (radarStyle.IsNone || radarStyle.Val() != "filled");
            if (line) {
                OfficeXmlNode outline = properties.Child(NsA, "ln");
                if (outline.IsNone) outline = OfficeChartXml.SetOrdered(properties, properties.CreateElement(NsA, "ln"), DmlShapePropertiesView.Order);
                SetChartFill(outline, color);
            } else {
                SetChartFill(properties, color);
            }
        }

        /// <summary>The schema order of a series, from the chart group that holds it.</summary>
        private static OfficeXmlChildOrder SeriesOrderOf(OfficeXmlNode series) => ContentParent(series).LocalName switch {
            "lineChart" or "line3DChart" or "stockChart" => CLineSerView.Order,
            "scatterChart" => CScatterSerView.Order,
            "radarChart" => CRadarSerView.Order,
            "areaChart" or "area3DChart" => CAreaSerView.Order,
            "pieChart" or "pie3DChart" or "doughnutChart" or "ofPieChart" => CPieSerView.Order,
            "bubbleChart" => CBubbleSerView.Order,
            "surfaceChart" or "surface3DChart" => CSurfaceSerView.Order,
            _ => CBarSerView.Order
        };
    }
}
