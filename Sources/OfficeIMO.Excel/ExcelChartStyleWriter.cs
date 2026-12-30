using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Writes the formatting of the attached chart style into the chart. Excel takes a chart for one of the style only when
    /// the chart stores all of that formatting, down to empty effect lists; otherwise it treats it as the old style 2, draws
    /// what is missing in black and resets to that. Formatting that is already there stays.
    /// </summary>
    internal static class ExcelChartStyleWriter {
        private static readonly string[] TitleText = { "rot", "0", "spcFirstLastPara", "1", "vertOverflow", "ellipsis", "vert", "horz", "wrap", "square", "anchor", "ctr", "anchorCtr", "1" };
        private static readonly string[] LabelText = { "rot", "0", "spcFirstLastPara", "1", "vertOverflow", "ellipsis", "vert", "horz", "wrap", "square",
            "lIns", "38100", "tIns", "19050", "rIns", "38100", "bIns", "19050", "anchor", "ctr", "anchorCtr", "1" };
        private static readonly string[] ShownLabelParts = { "showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize" };

        /// <summary>Formats the whole chart after a style was attached to it.</summary>
        internal static void Apply(ExcelPartRef chartPart) {
            if (!TryGetStyle(chartPart, out ChartStyleParts style)) return;
            RemoveDefaultTheme(chartPart.Root);
            FormatChart(style, chartPart.Root);
        }

        /// <summary>
        /// Removes the formatting that still is exactly what the attached style gives, before another style is attached.
        /// Anything that differs was chosen by someone and stays.
        /// </summary>
        internal static void Remove(ExcelPartRef chartPart) {
            if (!TryGetStyle(chartPart, out ChartStyleParts style)) return;
            // The same chart with nothing but the formatting of the style.
            OfficeXmlNode styled = chartPart.Root.Clone();
            foreach (OfficeXmlNode look in styled.Descendants(C, "spPr").Concat(styled.Descendants(C, "txPr")).Concat(styled.Descendants(A, "bodyPr"))
                .Concat(styled.Descendants(A, "defRPr")).Where(IsLook).ToList()) look.Remove();
            FormatChart(style, styled);
            RemoveSame(chartPart.Root, styled);
            OfficeXmlNode layout = style.Entry("dataPointMarkerLayout");
            foreach (OfficeXmlNode marker in chartPart.Root.Descendants(C, "marker").Where(marker => marker.Parent.Is(C, "ser")).ToList()) {
                if (layout.Attribute("size") is { } size && marker.ChildVal(C, "size") == size) marker.RemoveChildren(C, "size");
                if (HasAutomaticMarkers(marker.Parent) && layout.Attribute("symbol") is { } symbol && marker.ChildVal(C, "symbol") == symbol) marker.RemoveChildren(C, "symbol");
                if (marker.FirstChild.IsNone) marker.Remove();
            }

            static bool IsLook(OfficeXmlNode node) => node.Is(C, "spPr") || node.Is(C, "txPr") ||
                node.Is(A, "bodyPr") && node.Parent.Is(C, "rich") && IsTitle(node.Parent) ||
                node.Is(A, "defRPr") && node.Parent.Parent.Parent.Is(C, "rich") && IsTitle(node.Parent.Parent.Parent);

            static bool IsTitle(OfficeXmlNode rich) => rich.Parent.Parent.Is(C, "title");

            static void RemoveSame(OfficeXmlNode stored, OfficeXmlNode styled) {
                List<OfficeXmlNode> looks = styled.Children().ToList().Where(IsLook).ToList();
                foreach (OfficeXmlNode child in stored.Children().ToList().Where(IsLook).ToList()) {
                    OfficeXmlNode look = looks.FirstOrDefault(look => look.LocalName == child.LocalName);
                    if (look.IsNone) continue;
                    if (look.OuterXmlText() == child.OuterXmlText()) child.Remove();
                    else RemoveShared(child, look);
                }
                foreach ((OfficeXmlNode child, OfficeXmlNode other) in stored.Children().ToList().Where(node => !IsLook(node))
                    .Zip(styled.Children().ToList().Where(node => !IsLook(node)), (child, other) => (child, other)).ToList())
                    RemoveSame(child, other);
            }
        }

        // Takes away the attributes and elements that both have, so that only what someone changed is left.
        private static void RemoveShared(OfficeXmlNode stored, OfficeXmlNode styled) {
            foreach (OfficeXmlAttribute attribute in styled.Attributes())
                if (attribute.NamespaceUri.Length == 0 && stored.Attribute(attribute.LocalName) == attribute.Value) stored.RemoveAttribute(attribute.LocalName);
            foreach (OfficeXmlNode child in stored.Children().ToList()) {
                OfficeXmlNode other = styled.Child(child.NamespaceId, child.LocalName);
                if (other.IsNone) continue;
                if (child.LocalName is "ln" or "bodyPr" or "p" or "pPr" or "defRPr") RemoveShared(child, other);
                else if (child.LocalName is not ("lstStyle" or "endParaRPr") && child.OuterXmlText() == other.OuterXmlText()) child.Remove();
            }
        }

        private static void FormatChart(ChartStyleParts style, OfficeXmlNode space) {
            FormatShape(style, space, "chartArea", CChartSpaceView.Order);
            if (space.Child(C, "txPr").IsNone) {
                OfficeXmlNode text = space.New(C, "txPr").With(space.New(A, "bodyPr"), space.New(A, "lstStyle"));
                OfficeXmlNode paragraph = text.Append(text.New(A, "p"));
                paragraph.With(paragraph.New(A, "pPr").With(paragraph.New(A, "defRPr")), paragraph.New(A, "endParaRPr").Attr("lang", "en-US"));
                space.SetOrdered(text, CChartSpaceView.Order);
            }

            OfficeXmlNode chart = space.Child(C, "chart"), plot = chart.Child(C, "plotArea");
            FormatElement(style, chart.Child(C, "title"));
            FormatElement(style, chart.Child(C, "legend"));
            FormatShape(style, plot, chart.Child(C, "view3D").Exists ? "plotArea3D" : "plotArea", CPlotAreaView.Order);
            foreach (OfficeXmlNode element in plot.Children().ToList()) {
                if (IsAxis(element)) {
                    FormatElement(style, element);
                    foreach (string part in new[] { "title", "majorGridlines", "minorGridlines" }) FormatElement(style, element.Child(C, part));
                    continue;
                }
                foreach (OfficeXmlNode series in element.Children(C, "ser").ToList()) FormatSeries(style, series);
                OfficeXmlNode labels = element.Child(C, "dLbls");
                FormatElement(style, labels);
                if (HasSlices(element) && labels.Exists && labels.Child(C, "showLeaderLines").IsNone)
                    labels.AddOrdered(labels.NewVal(C, "showLeaderLines", true), CDLblsView.Order);
                foreach (string part in new[] { "hiLowLines", "dropLines", "serLines" }) FormatElement(style, element.Child(C, part));
                foreach (string part in new[] { "upBars", "downBars" }) FormatElement(style, element.Child(C, "upDownBars").Child(C, part));
            }
        }

        /// <summary>Gives an element added to a chart the formatting of the chart's style. Returns false for a chart without one.</summary>
        internal static bool Format(ExcelPartRef chartPart, OfficeXmlNode element) {
            if (!TryGetStyle(chartPart, out ChartStyleParts style)) return false;
            FormatElement(style, element);
            return true;
        }

        /// <summary>Whether a style is attached to the chart that its elements follow.</summary>
        internal static bool HasStyle(ExcelPartRef chartPart) => TryGetStyle(chartPart, out _);

        /// <summary>Completes the series of a styled chart after they got formatting of their own, such as markers.</summary>
        internal static void FormatSeries(ExcelPartRef chartPart) {
            if (!TryGetStyle(chartPart, out ChartStyleParts style)) return;
            foreach (OfficeXmlNode series in chartPart.Root.Descendants(C, "ser").ToList()) FormatSeries(style, series);
        }

        /// <summary>
        /// Changes a series and formats the marker, trend lines and error bars it got. The slices of a pie store the look of
        /// the style themselves, so they are formatted again and take over what the change gave the whole series.
        /// </summary>
        internal static void EditSeries(ExcelPartRef chartPart, OfficeXmlNode series, Action<OfficeXmlNode> edit) {
            if (!TryGetStyle(chartPart, out ChartStyleParts style)) {
                edit(series);
                return;
            }
            if (!FormatsPoints(series)) {
                edit(series);
                FormatSeriesParts(style, series);
                return;
            }
            string entry = SeriesEntry(series)!;
            foreach (OfficeXmlNode slice in series.Children(C, "dPt").ToList()) {
                RemovePointLook(style, series, slice, entry);
            }
            try {
                edit(series);
            } finally {
                // Also after a change that was refused, so that the slices keep their look.
                FormatSeries(style, series);
            }
        }

        // Leaves a point only what differs from the look the style gives it.
        private static void RemovePointLook(ChartStyleParts style, OfficeXmlNode series, OfficeXmlNode slice, string entry) {
            OfficeXmlNode look = slice.Child(C, "spPr");
            if (look.IsNone || slice.Child(C, "idx").Int32Val() is not { } point) return;
            OfficeXmlNode styled = slice.New(C, "spPr");
            AddMissing(styled, series.Child(C, "spPr"), DmlShapePropertiesView.Order);
            CompleteShape(style, styled, entry, point, IsSolid(series));
            RemoveShared(look, styled);
            RemoveIfEmpty(look);
        }

        // A second series ends the varying colors, so the colors that the points have from the style go.
        private static void RemovePointLooks(ChartStyleParts style, OfficeXmlNode series) {
            foreach (OfficeXmlNode point in series.Children(C, "dPt").ToList()) {
                RemovePointLook(style, series, point, SeriesEntry(series)!);
                if (point.Children().ToList().All(child => child.Is(C, "idx") || child.Is(C, "bubble3D") ||
                    child.Is(C, "invertIfNegative") && child.BoolVal() == series.ChildBoolVal(C, "invertIfNegative"))) point.Remove();
            }
        }

        private static void RemoveIfEmpty(OfficeXmlNode properties) {
            if (properties.Child(A, "ln") is { Exists: true } line && line.FirstChild.IsNone && !line.HasAttributes) line.Remove();
            if (properties.FirstChild.IsNone && !properties.HasAttributes) properties.Remove();
        }

        // Adds copies of the attributes and elements that the target has none of.
        private static void AddMissing(OfficeXmlNode target, OfficeXmlNode source, OfficeXmlChildOrder order) {
            foreach (OfficeXmlAttribute attribute in source.Attributes())
                if (attribute.NamespaceUri.Length == 0 && !target.HasAttribute(attribute.LocalName)) target.SetAttribute(attribute.LocalName, attribute.Value);
            foreach (OfficeXmlNode child in source.Children().ToList()) {
                if (child.NamespaceId != A) continue;
                bool join = child.LocalName is "round" or "bevel" or "miter";
                OfficeXmlNode own = IsFill(child) ? Fill(target) : join ? Join(target) : child.LocalName switch {
                    "effectLst" or "effectDag" => Either("effectLst", "effectDag"),
                    "prstDash" or "custDash" => Either("prstDash", "custDash"),
                    _ => target.Child(A, child.LocalName)
                };
                if (own.IsNone) target.AddOrdered(child.Clone(), order);
                else if (child.LocalName == "ln") AddMissing(own, child, DmlLinePropertiesView.Order);
            }

            OfficeXmlNode Either(string name, string other) => target.Child(A, name) is { IsNone: false } found ? found : target.Child(A, other);
        }

        // A series that moves to another kind of chart is created again there, so its index alone does not identify it.
        private static string Key(OfficeXmlNode series) => series.Parent.LocalName + " " + series.ChildVal(C, "idx");

        /// <summary>The chart kinds and <c>c:idx</c> values of the chart's series, or none for a chart without a style.</summary>
        /// <param name="chartPart">The chart.</param>
        /// <param name="varied">The chart kinds whose only series has points that differ in color.</param>
        internal static HashSet<string> SeriesIndexes(ExcelPartRef chartPart, out HashSet<string> varied) {
            var indexes = new HashSet<string>();
            varied = new HashSet<string>();
            if (TryGetStyle(chartPart, out _))
                foreach (OfficeXmlNode series in chartPart.Root.Descendants(C, "ser")) {
                    indexes.Add(Key(series));
                    if (FormatsPoints(series)) varied.Add(series.Parent.LocalName);
                }
            return indexes;
        }

        /// <summary>
        /// Formats the series and pie slices that new data added. A series is added as a copy of another one, whose own
        /// style color it must not keep.
        /// </summary>
        internal static void FormatAddedSeries(ExcelPartRef chartPart, HashSet<string> existing, HashSet<string> varied) {
            if (existing.Count == 0 || !TryGetStyle(chartPart, out ChartStyleParts style)) return;
            foreach (OfficeXmlNode series in chartPart.Root.Descendants(C, "ser")) {
                bool variedBefore = varied.Contains(series.Parent.LocalName) && !VariesByPoint(series);
                if (variedBefore) RemovePointLooks(style, series);
                if (existing.Contains(Key(series))) {
                    if (variedBefore || series.Child(C, "dPt").Exists && VariesByPoint(series)) FormatSeries(style, series);
                    if (variedBefore) CompletePoints(series);
                    continue;
                }
                foreach (OfficeXmlNode owner in new[] { series, series.Child(C, "marker") }.Concat(series.Children(C, "trendline").ToList())) {
                    OfficeXmlNode look = owner.Child(C, "spPr");
                    if (look.IsNone) continue;
                    string? entry = owner == series ? SeriesEntry(series) : owner.Is(C, "trendline") ? "trendline" : "dataPointMarker";
                    foreach (string index in existing) {
                        if (entry == null || !int.TryParse(index.Substring(index.IndexOf(' ') + 1), out int slot)) continue;
                        OfficeXmlNode styled = owner.New(C, "spPr");
                        CompleteShape(style, styled, entry, slot, owner == series && IsSolid(series));
                        RemoveShared(look, styled);
                    }
                    RemoveIfEmpty(look);
                }
                FormatSeries(style, series);
                if (variedBefore) CompletePoints(series);
            }

            static void CompletePoints(OfficeXmlNode series) {
                foreach (OfficeXmlNode look in series.Children(C, "dPt").ToList().Select(point => point.Child(C, "spPr")).Where(look => look.Exists))
                    AddMissing(look, series.Child(C, "spPr"), DmlShapePropertiesView.Order);
            }
        }

        private static bool IsAxis(OfficeXmlNode element) =>
            element.NamespaceId == C && element.LocalName is "catAx" or "dateAx" or "valAx" or "serAx";

        private static void FormatElement(ChartStyleParts style, OfficeXmlNode element) {
            if (element.IsNone) return;
            switch (element.LocalName) {
                case "title":
                    bool axisTitle = IsAxis(element.Parent);
                    string entry = axisTitle ? "axisTitle" : "title";
                    FormatShape(style, element, entry, CTitleView.Order);
                    FormatTitleText(style, element, entry, axisTitle && element.Parent.ChildVal(C, "axPos") is "l" or "r" ? "-5400000" : "0");
                    break;
                case "legend":
                    FormatShape(style, element, "legend", CLegendView.Order);
                    FormatText(style, element, "legend", TitleText, "0", CLegendView.Order);
                    break;
                case "catAx" or "dateAx" or "valAx" or "serAx":
                    string axis = element.LocalName switch {
                        "serAx" => "seriesAxis",
                        // The X axis of a scatter chart keeps a line, as a category axis does.
                        "valAx" when !(element.ChildVal(C, "axPos") is "b" or "t" && element.Parent.Child(C, "catAx").IsNone && element.Parent.Child(C, "dateAx").IsNone) => "valueAxis",
                        _ => "categoryAxis"
                    };
                    OfficeXmlChildOrder order = element.LocalName switch {
                        "catAx" => CCatAxView.Order, "dateAx" => CDateAxView.Order, "serAx" => CSerAxView.Order, _ => CValAxView.Order
                    };
                    FormatShape(style, element, axis, order);
                    FormatText(style, element, axis, TitleText, "-60000000", order);
                    break;
                case "dLbls" or "dLbl":
                    if (!ShownLabelParts.Any(part => element.ChildBoolVal(C, part) == true)) break;
                    OfficeXmlChildOrder labels = element.LocalName == "dLbls" ? CDLblsView.Order : CDLblView.Order;
                    FormatShape(style, element, "dataLabel", labels);
                    FormatText(style, element, "dataLabel", LabelText, "0", labels);
                    break;
                case "majorGridlines": FormatShape(style, element, "gridlineMajor", CChartLinesView.Order); break;
                case "minorGridlines": FormatShape(style, element, "gridlineMinor", CChartLinesView.Order); break;
                case "hiLowLines": FormatShape(style, element, "hiLoLine", CChartLinesView.Order); break;
                case "dropLines": FormatShape(style, element, "dropLine", CChartLinesView.Order); break;
                case "serLines": FormatShape(style, element, "seriesLine", CChartLinesView.Order); break;
                case "upBars": FormatShape(style, element, "upBar", CUpDownBarView.Order); break;
                case "downBars": FormatShape(style, element, "downBar", CUpDownBarView.Order); break;
            }
        }

        // Every slice has its own color. Other charts vary the colors of their points only for a single series.
        private static bool VariesByPoint(OfficeXmlNode series) => series.Parent.ChildBoolVal(C, "varyColors") == true &&
            (HasSlices(series.Parent) || !series.Parent.LocalName.StartsWith("area", StringComparison.Ordinal) && series.Parent.Children(C, "ser").ToList().Count == 1);

        // The look of points that differ in color is stored with the points. The segments of a line are left to Excel.
        private static bool FormatsPoints(OfficeXmlNode series) =>
            VariesByPoint(series) && (HasSlices(series.Parent) || series.Parent.LocalName is "barChart" or "bar3DChart" or "bubbleChart");

        private static bool HasSlices(OfficeXmlNode group) => group.LocalName is "pieChart" or "pie3DChart" or "doughnutChart" or "ofPieChart";

        // Excel also expects the empty depth formatting in the shapes of a 3-D chart.
        private static bool IsSolid(OfficeXmlNode series) => series.Parent.LocalName is "bar3DChart" or "line3DChart" or "area3DChart" or "pie3DChart";

        // The style entry a series is drawn with. Surfaces color their bands, not their series.
        private static string? SeriesEntry(OfficeXmlNode series) => series.Parent.LocalName switch {
            "lineChart" or "scatterChart" or "stockChart" => "dataPointLine",
            "radarChart" => series.Parent.ChildVal(C, "radarStyle") == "filled" ? "dataPoint" : "dataPointLine",
            "bar3DChart" or "line3DChart" or "area3DChart" or "pie3DChart" => "dataPoint3D",
            "surfaceChart" or "surface3DChart" => null,
            _ => "dataPoint"
        };

        private static void FormatSeries(ChartStyleParts style, OfficeXmlNode series) {
            string? entry = SeriesEntry(series);
            if (entry == null || series.Child(C, "idx").Int32Val() is not { } index) return;
            OfficeXmlChildOrder order = series.Parent.LocalName switch {
                "barChart" or "bar3DChart" => CBarSerView.Order,
                "areaChart" or "area3DChart" => CAreaSerView.Order,
                "scatterChart" => CScatterSerView.Order,
                "radarChart" => CRadarSerView.Order,
                "bubbleChart" => CBubbleSerView.Order,
                "lineChart" or "line3DChart" or "stockChart" => CLineSerView.Order,
                _ => CPieSerView.Order
            };
            if (VariesByPoint(series)) {
                OfficeXmlNode values = series.Child(C, "val");
                int points = FormatsPoints(series) ? Math.Min(CountValues(values.Exists ? values : series.Child(C, "yVal")), 255) : 0;
                Dictionary<int, OfficeXmlNode> stored = series.Children(C, "dPt").ToList()
                    .GroupBy(point => point.Child(C, "idx").Int32Val() ?? -1).ToDictionary(group => group.Key, group => group.First());
                // Points beyond the current values come back when the data grows again.
                foreach (int point in Enumerable.Range(0, points).Concat(stored.Keys.Where(point => points > 0 && point >= points)).ToList()) {
                    if (!stored.TryGetValue(point, out OfficeXmlNode slice)) {
                        slice = series.New(C, "dPt");
                        slice.Append(slice.NewVal(C, "idx", point));
                        if (series.ChildBoolVal(C, "invertIfNegative") is { } invert) slice.Append(slice.NewVal(C, "invertIfNegative", invert));
                        slice.Append(slice.NewVal(C, "bubble3D", false));
                        OfficeXmlNode next = series.Children(C, "dPt").ToList().FirstOrDefault(other => other.Child(C, "idx").Int32Val() > point);
                        slice = next.Exists ? series.InsertBefore(slice, next) : series.AddOrdered(slice, order);
                    }
                    if (series.Child(C, "spPr") is { Exists: true } own) {
                        OfficeXmlNode look = slice.Child(C, "spPr");
                        if (look.IsNone) look = slice.AddOrdered(slice.New(C, "spPr"), CDPtView.Order);
                        AddMissing(look, own, DmlShapePropertiesView.Order);
                    }
                    FormatShape(style, slice, entry, CDPtView.Order, point, IsSolid(series));
                }
            } else {
                FormatShape(style, series, entry, order, index, IsSolid(series));
            }

            if (HasAutomaticMarkers(series) && series.Child(C, "marker").Child(C, "symbol").IsNone && style.Entry("dataPointMarkerLayout").Attribute("symbol") is { } shape) {
                OfficeXmlNode shown = series.Child(C, "marker");
                if (shown.IsNone) shown = series.AddOrdered(series.New(C, "marker"), order);
                shown.SetOrdered(shown.NewVal(C, "symbol", shape), CMarkerView.Order);
            }
            FormatElement(style, series.Child(C, "dLbls"));
            foreach (OfficeXmlNode label in series.Child(C, "dLbls").Children(C, "dLbl").ToList()) FormatElement(style, label);
            FormatSeriesParts(style, series);
        }

        // Scatter charts and radar charts with markers show them for series that store none.
        private static bool HasAutomaticMarkers(OfficeXmlNode series) =>
            series.Parent.ChildVal(C, "scatterStyle") is "marker" or "lineMarker" or "smoothMarker" || series.Parent.ChildVal(C, "radarStyle") == "marker";

        // The number of points, also for a chart that stores the reference to its cells only.
        private static int CountValues(OfficeXmlNode values) =>
            values.Descendants(C, "ptCount").FirstOrDefault().Int32Val() ?? ExcelChartUtils.CountCells(values.Descendants(C, "f").FirstOrDefault().InnerText);

        private static void FormatSeriesParts(ChartStyleParts style, OfficeXmlNode series) {
            int index = series.Child(C, "idx").Int32Val() ?? 0;
            OfficeXmlNode marker = series.Child(C, "marker");
            if (marker.Exists && marker.ChildVal(C, "symbol") is { } symbol and not "none") {
                string? size = style.Entry("dataPointMarkerLayout").Attribute("size");
                if (marker.Child(C, "size").IsNone && size != null) marker.SetOrdered(marker.NewVal(C, "size", size), CMarkerView.Order);
                if (symbol != "picture") FormatShape(style, marker, "dataPointMarker", CMarkerView.Order, index);
            }
            foreach (OfficeXmlNode line in series.Children(C, "trendline").ToList()) FormatShape(style, line, "trendline", CTrendlineView.Order, index);
            foreach (OfficeXmlNode bars in series.Children(C, "errBars").ToList()) FormatShape(style, bars, "errorBar", CErrBarsView.Order);
        }

        // ---- Shapes ---------------------------------------------------------------------------------------------

        private static void FormatShape(ChartStyleParts style, OfficeXmlNode owner, string entry, OfficeXmlChildOrder order, int slot = 0, bool solid = false) {
            if (owner.IsNone || style.Entry(entry).IsNone) return;
            OfficeXmlNode properties = owner.Child(C, "spPr");
            if (properties.Exists) {
                CompleteShape(style, properties, entry, slot, solid);
                return;
            }
            properties = owner.New(C, "spPr");
            CompleteShape(style, properties, entry, slot, solid);
            if (properties.FirstChild.Exists) owner.SetOrdered(properties, order);
        }

        // Adds the fill, the line and the effects of a style entry that the shape properties don't have.
        private static void CompleteShape(ChartStyleParts style, OfficeXmlNode properties, string entryName, int slot, bool solid) {
            OfficeXmlNode entry = style.Entry(entryName), look = Local(entry, "spPr");
            bool lineOnly = entryName is "dataPointLine" or "dataPointWireframe" or "gridlineMajor" or "gridlineMinor" or "hiLoLine" or "dropLine" or "seriesLine" or "trendline";
            if (!lineOnly && Fill(properties).IsNone) {
                OfficeXmlNode fill = Fill(look), reference = Local(entry, "fillRef");
                if (fill.Exists) style.AddColored(properties, fill, slot);
                else if (IsNoReference(reference)) properties.AddOrdered(properties.New(A, "noFill"), DmlShapePropertiesView.Order);
                else if (reference.Attribute("idx") == "1" && Local(reference, "styleClr").Attribute("val") == "auto") style.AddSolidFill(properties, slot);
            }

            OfficeXmlNode line = properties.Child(A, "ln"), styled = look.Child(A, "ln");
            if (styled.Exists) {
                if (line.IsNone) {
                    style.AddColored(properties, styled, slot);
                } else {
                    bool drawn = !Fill(line).Is(A, "noFill");
                    foreach (string name in drawn ? new[] { "w", "cap" } : new[] { "w" })
                        if (!line.HasAttribute(name) && styled.Attribute(name) is { } value) line.SetAttribute(name, value);
                    foreach (OfficeXmlNode part in drawn ? styled.Children().ToList() : new List<OfficeXmlNode>()) {
                        bool stored = part.LocalName is "round" or "bevel" or "miter" ? Join(line).Exists
                            : part.LocalName is "prstDash" or "custDash" ? line.Child(A, "prstDash").Exists || line.Child(A, "custDash").Exists
                            : IsFill(part) || part.NamespaceId != A || line.Child(A, part.LocalName).Exists;
                        if (!stored) line.AddOrdered(part.Clone(), DmlLinePropertiesView.Order);
                    }
                    if (Fill(line).IsNone && Fill(styled) is { IsNone: false } color) style.AddColored(line, color, slot);
                }
            } else if (IsNoReference(Local(entry, "lnRef"))) {
                if (line.IsNone) line = properties.AddOrdered(properties.New(A, "ln"), DmlShapePropertiesView.Order);
                if (Fill(line).IsNone) line.InsertBefore(line.New(A, "noFill"), line.FirstChild);
            }

            if (properties.Child(A, "effectLst").IsNone && properties.Child(A, "effectDag").IsNone) {
                OfficeXmlNode effects = look.Child(A, "effectLst");
                if (effects.Exists) style.AddColored(properties, effects, slot);
                else if (IsNoReference(Local(entry, "effectRef"))) properties.AddOrdered(properties.New(A, "effectLst"), DmlShapePropertiesView.Order);
            }
            if (solid && properties.Child(A, "sp3d").IsNone) properties.AddOrdered(properties.New(A, "sp3d"), DmlShapePropertiesView.Order);
        }

        private static bool IsNoReference(OfficeXmlNode reference) => reference.Attribute("idx") is null or "0";

        private static OfficeXmlNode Fill(OfficeXmlNode owner) {
            foreach (OfficeXmlNode child in owner.Children())
                if (IsFill(child)) return child;
            return OfficeXmlNode.None;
        }

        private static bool IsFill(OfficeXmlNode node) =>
            node.NamespaceId == A && node.LocalName is "noFill" or "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill";

        private static OfficeXmlNode Join(OfficeXmlNode line) {
            foreach (OfficeXmlNode child in line.Children())
                if (child.NamespaceId == A && child.LocalName is "round" or "bevel" or "miter") return child;
            return OfficeXmlNode.None;
        }

        // ---- Text -----------------------------------------------------------------------------------------------

        private static void FormatTitleText(ChartStyleParts style, OfficeXmlNode title, string entry, string rotation) {
            OfficeXmlNode rich = title.Child(C, "tx").Child(C, "rich");
            if (rich.IsNone) {
                FormatText(style, title, entry, TitleText, rotation, CTitleView.Order);
                return;
            }
            SetBody(rich.GetOrPrependChild(A, "bodyPr"), TitleText, rotation);
            foreach (OfficeXmlNode paragraph in rich.Children(A, "p").ToList())
                CompleteRun(style, paragraph.GetOrPrependChild(A, "pPr").GetOrPrependChild(A, "defRPr"), entry);
        }

        private static void FormatText(ChartStyleParts style, OfficeXmlNode owner, string entry, string[] body, string rotation, OfficeXmlChildOrder order) {
            if (style.Entry(entry).IsNone) return;
            OfficeXmlNode text = owner.Child(C, "txPr");
            if (text.IsNone) {
                text = owner.New(C, "txPr");
                text.With(text.New(A, "bodyPr"), text.New(A, "lstStyle"), text.New(A, "p"));
                OfficeXmlNode paragraph = text.Child(A, "p");
                paragraph.With(paragraph.New(A, "pPr"), paragraph.New(A, "endParaRPr").Attr("lang", "en-US"));
                text = owner.SetOrdered(text, order);
            }
            SetBody(text.GetOrPrependChild(A, "bodyPr"), body, rotation);
            foreach (OfficeXmlNode paragraph in text.Children(A, "p").ToList())
                CompleteRun(style, paragraph.GetOrPrependChild(A, "pPr").GetOrPrependChild(A, "defRPr"), entry);
        }

        private static void SetBody(OfficeXmlNode body, string[] attributes, string rotation) {
            for (int index = 0; index < attributes.Length; index += 2)
                if (!body.HasAttribute(attributes[index])) body.SetAttribute(attributes[index], attributes[index] == "rot" ? rotation : attributes[index + 1]);
        }

        // Writes the attributes Excel gives styled text, and its color and font, where the text has none of its own.
        private static void CompleteRun(ChartStyleParts style, OfficeXmlNode run, string entryName) {
            OfficeXmlNode entry = style.Entry(entryName), source = Local(entry, "defRPr");
            foreach ((string name, string? fallback) in new (string, string?)[] {
                ("sz", null), ("b", "0"), ("i", "0"), ("u", "none"), ("strike", "noStrike"), ("kern", null), ("cap", null), ("spc", null), ("baseline", "0") }) {
                string? value = source.Attribute(name) ?? fallback;
                if (value != null && !run.HasAttribute(name)) run.SetAttribute(name, value);
            }
            OfficeXmlNode reference = Local(entry, "fontRef");
            if (Fill(run).IsNone) {
                OfficeXmlNode own = Fill(source);
                if (own.Exists) {
                    style.AddColored(run, own, 0, DmlTextCharacterPropertiesView.Order);
                } else if (reference.FirstChild.NamespaceId == A) {
                    OfficeXmlNode fill = run.New(A, "solidFill");
                    fill.Append(reference.FirstChild.Clone());
                    run.AddOrdered(fill, DmlTextCharacterPropertiesView.Order);
                }
            }
            if (reference.Attribute("idx") is not ("minor" or "major") || run.Child(A, "latin").Exists) return;
            string font = reference.Attribute("idx") == "major" ? "+mj-" : "+mn-";
            foreach ((string name, string script) in new[] { ("latin", "lt"), ("ea", "ea"), ("cs", "cs") })
                if (run.Child(A, name).IsNone) run.AddOrdered(run.New(A, name).Attr("typeface", font + script), DmlTextCharacterPropertiesView.Order);
        }

        // ---- Default look ---------------------------------------------------------------------------------------

        /// <summary>
        /// Removes what a chart without a preset is created with, so that the style replaces it. Anything that differs from
        /// that was chosen by someone and stays.
        /// </summary>
        private static void RemoveDefaultTheme(OfficeXmlNode space) {
            OfficeXmlNode sample = space.New(C, "chartSpace"), sampleChart = sample.Append(sample.New(C, "chart"));
            OfficeXmlNode sampleTitle = sampleChart.Append(sampleChart.New(C, "title"));
            sampleTitle.Append(sampleTitle.New(C, "tx")).Append(sampleTitle.New(C, "rich")).Append(sampleTitle.New(A, "p"));
            OfficeXmlNode samplePlot = sampleChart.Append(sampleChart.New(C, "plotArea"));
            OfficeXmlNode sampleLines = samplePlot.Append(samplePlot.New(C, "lineChart"));
            sampleLines.Append(sampleLines.New(C, "ser"));
            sampleLines.Append(sampleLines.New(C, "dLbls"));
            foreach (string name in new[] { "catAx", "valAx", "dateAx", "serAx" })
                samplePlot.Append(samplePlot.New(C, name)).With(samplePlot.New(C, "majorGridlines"));
            sampleChart.Append(sampleChart.New(C, "legend"));
            OfficeOpenXmlChartThemeWriter.Apply(sample, OfficeTheme.Default, fixedColors: true);

            OfficeXmlNode chart = space.Child(C, "chart");
            Remove(space, sample);
            Remove(chart.Child(C, "legend"), sampleChart.Child(C, "legend"));
            string titleRun = Run(sampleTitle).OuterXmlText();
            if (Run(chart.Child(C, "title")) is { IsNone: false } run && run.OuterXmlText() == titleRun) run.Remove();
            foreach (OfficeXmlNode element in chart.Child(C, "plotArea").Children().ToList()) {
                if (IsAxis(element)) {
                    Remove(element, samplePlot.Child(C, element.LocalName));
                    Remove(element.Child(C, "majorGridlines"), samplePlot.Child(C, "catAx").Child(C, "majorGridlines"));
                    continue;
                }
                Remove(element.Child(C, "dLbls"), sampleLines.Child(C, "dLbls"));
                foreach (OfficeXmlNode series in element.Children(C, "ser").ToList()) {
                    Remove(series, sampleLines.Child(C, "ser"));
                    Remove(series.Child(C, "dLbls"), sampleLines.Child(C, "dLbls"));
                }
            }

            static OfficeXmlNode Run(OfficeXmlNode title) => title.Child(C, "tx").Child(C, "rich").Child(A, "p").Child(A, "pPr").Child(A, "defRPr");

            static void Remove(OfficeXmlNode owner, OfficeXmlNode sample) {
                foreach (string name in new[] { "spPr", "txPr" }) {
                    OfficeXmlNode stored = owner.Child(C, name), written = sample.Child(C, name);
                    if (stored.Exists && written.Exists && stored.OuterXmlText() == written.OuterXmlText()) stored.Remove();
                }
            }
        }

        // ---- Style parts ----------------------------------------------------------------------------------------

        private static OfficeXmlNode Local(OfficeXmlNode parent, string name) {
            foreach (OfficeXmlNode child in parent.Children())
                if (child.LocalName == name) return child;
            return OfficeXmlNode.None;
        }

        private static bool TryGetStyle(ExcelPartRef chartPart, out ChartStyleParts style) {
            style = default;
            ExcelPartRef part = chartPart.FirstPartOfKind(ExcelPartKind.ChartStyle);
            // Excel 2016 charts have a style part too, but their markup differs.
            if (part.IsNone || part.Root.IsNone || !chartPart.Root.Is(C, "chartSpace")) return false;
            ExcelPartRef colors = chartPart.FirstPartOfKind(ExcelPartKind.ChartColorStyle);
            style = new ChartStyleParts(part.Root, colors.IsNone ? OfficeXmlNode.None : colors.Root);
            return true;
        }

        private readonly struct ChartStyleParts {
            private readonly OfficeXmlNode _style;
            private readonly List<OfficeXmlNode> _colors, _variations;

            internal ChartStyleParts(OfficeXmlNode style, OfficeXmlNode colorStyle) {
                _style = style;
                // The other methods spread one color over the number of series; those series are left to Excel.
                bool cycles = colorStyle.Attribute("meth") == "cycle";
                _colors = cycles ? colorStyle.Children().ToList().Where(color => color.NamespaceId == A).ToList() : new List<OfficeXmlNode>();
                _variations = cycles ? colorStyle.Children().ToList().Where(color => color.LocalName == "variation").ToList() : new List<OfficeXmlNode>();
            }

            internal OfficeXmlNode Entry(string name) => Local(_style, name);

            /// <summary>Adds a solid fill in the color of a series or point.</summary>
            internal void AddSolidFill(OfficeXmlNode owner, int slot) {
                if (_colors.Count == 0) return;
                OfficeXmlNode fill = owner.New(A, "solidFill");
                AddColor(fill, default, slot);
                owner.AddOrdered(fill, DmlShapePropertiesView.Order);
            }

            /// <summary>Adds a copy of a fill, line or effect of the style, with its placeholder color replaced.</summary>
            internal void AddColored(OfficeXmlNode owner, OfficeXmlNode source, int slot, OfficeXmlChildOrder? order = null) {
                if (_colors.Count == 0 && source.Descendants(A, "schemeClr").Any(IsPlaceholder)) return;
                OfficeXmlNode copy = owner.New(A, source.LocalName);
                foreach (OfficeXmlAttribute attribute in source.Attributes())
                    if (attribute.NamespaceUri.Length == 0) copy.SetAttribute(attribute.LocalName, attribute.Value);
                foreach (OfficeXmlNode child in source.Children()) {
                    if (IsPlaceholder(child)) AddColor(copy, child, slot);
                    else if (child.NamespaceId == A) AddCopy(copy, child, slot);
                }
                if (owner.Is(A, "ln")) owner.InsertBefore(copy, owner.FirstChild);
                else owner.AddOrdered(copy, order ?? DmlShapePropertiesView.Order);
            }

            private void AddCopy(OfficeXmlNode parent, OfficeXmlNode source, int slot) {
                OfficeXmlNode copy = parent.Append(source.Clone());
                foreach (OfficeXmlNode placeholder in copy.Descendants(A, "schemeClr").Where(IsPlaceholder).ToList()) {
                    OfficeXmlNode holder = placeholder.Parent;
                    AddColor(holder, placeholder, slot);
                    placeholder.Remove();
                }
            }

            private static bool IsPlaceholder(OfficeXmlNode color) => color.Is(A, "schemeClr") && color.Val() == "phClr";

            // The color of the slot, its variation for another round through the colors, and the changes of the style entry.
            private void AddColor(OfficeXmlNode parent, OfficeXmlNode placeholder, int slot) {
                OfficeXmlNode color = parent.Append(_colors[slot % _colors.Count].Clone());
                if (_variations.Count > 0)
                    foreach (OfficeXmlNode change in _variations[slot / _colors.Count % _variations.Count].Children()) color.Append(change.Clone());
                foreach (OfficeXmlNode change in placeholder.Children()) color.Append(change.Clone());
            }
        }
    }
}
