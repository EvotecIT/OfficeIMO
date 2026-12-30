using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    internal static partial class ExcelChartUtils {
        private static readonly Lazy<byte[]> ChartStyle251Bytes =
            new(() => LoadEmbeddedResource("OfficeIMO.Excel.Resources.chart-style-251.xml"));
        private static readonly Lazy<byte[]> ChartColorStyle10Bytes =
            new(() => LoadEmbeddedResource("OfficeIMO.Excel.Resources.chart-colors-10.xml"));

        // The builders below make detached elements with the element they will go under as the creation context, so
        // each one gets the class that parent expects.

        internal static OfficeXmlNode CreateStringReference(OfficeXmlNode parent, string formula, IReadOnlyList<string>? values) {
            OfficeXmlNode reference = parent.New(C, "strRef");
            reference.Append(reference.NewText(C, "f", formula));
            if (values == null) return reference;
            reference.Append(CreateStringCache(reference, values));
            return reference;
        }

        private static OfficeXmlNode CreateStringCache(OfficeXmlNode parent, IReadOnlyList<string> values) {
            OfficeXmlNode cache = parent.New(C, "strCache");
            cache.Append(cache.NewVal(C, "ptCount", (uint)values.Count));
            for (int i = 0; i < values.Count; i++) {
                cache.Append(CreateStringPoint(cache, (uint)i, values[i] ?? string.Empty));
            }
            return cache;
        }

        internal static OfficeXmlNode CreateStringPoint(OfficeXmlNode parent, uint index, string text) {
            OfficeXmlNode point = parent.New(C, "pt").Attr("idx", index);
            point.Append(point.NewText(C, "v", Utilities.ExcelSanitizer.EncodeXString(text)));
            return point;
        }

        private static OfficeXmlNode CreateSingleStringReference(OfficeXmlNode parent, string formula, string? value) {
            OfficeXmlNode reference = parent.New(C, "strRef");
            reference.Append(reference.NewText(C, "f", formula));
            reference.Append(CreateSingleStringCache(reference, value));
            return reference;
        }

        internal static OfficeXmlNode CreateStringLiteral(OfficeXmlNode parent, IReadOnlyList<string> values) {
            OfficeXmlNode literal = parent.New(C, "strLit");
            literal.Append(literal.NewVal(C, "ptCount", (uint)values.Count));
            for (int i = 0; i < values.Count; i++) {
                literal.Append(CreateStringPoint(literal, (uint)i, values[i] ?? string.Empty));
            }
            return literal;
        }

        private static OfficeXmlNode CreateSingleStringCache(OfficeXmlNode parent, string? value) {
            OfficeXmlNode cache = parent.New(C, "strCache");
            cache.Append(cache.NewVal(C, "ptCount", 1U));
            cache.Append(CreateStringPoint(cache, 0U, value ?? string.Empty));
            return cache;
        }

        internal static OfficeXmlNode CreateNumberReference(OfficeXmlNode parent, string formula, IReadOnlyList<double>? values) {
            OfficeXmlNode reference = parent.New(C, "numRef");
            reference.Append(reference.NewText(C, "f", formula));
            if (values == null) return reference;

            OfficeXmlNode cache = reference.New(C, "numCache");
            AppendNumberPoints(cache, values);
            reference.Append(cache);
            return reference;
        }

        internal static OfficeXmlNode CreateNumberLiteral(OfficeXmlNode parent, IReadOnlyList<double> values) {
            OfficeXmlNode literal = parent.New(C, "numLit");
            AppendNumberPoints(literal, values);
            return literal;
        }

        private static void AppendNumberPoints(OfficeXmlNode container, IReadOnlyList<double> values) {
            container.Append(container.NewText(C, "formatCode", "General"));
            container.Append(container.NewVal(C, "ptCount", (uint)values.Count));
            for (int i = 0; i < values.Count; i++) {
                // A missing value has no point.
                if (double.IsNaN(values[i])) continue;
                OfficeXmlNode point = container.New(C, "pt").Attr("idx", (uint)i);
                point.Append(point.NewText(C, "v", InvariantNumberText.Get(values[i])));
                container.Append(point);
            }
        }

        private static OfficeXmlNode CreateChartTitle(OfficeXmlNode parent, string text) {
            OfficeXmlNode title = parent.New(C, "title");
            OfficeXmlNode chartText = title.New(C, "tx");
            chartText.Append(CreateChartText(chartText, text));
            title.Append(chartText);
            title.Append(title.NewVal(C, "overlay", false));
            return title;
        }

        private static OfficeXmlNode CreateChartText(OfficeXmlNode parent, string text) {
            OfficeXmlNode rich = parent.New(C, "rich");
            rich.Append(rich.New(A, "bodyPr"));
            rich.Append(rich.New(A, "lstStyle"));
            OfficeXmlNode paragraph = rich.New(A, "p");
            OfficeXmlNode paragraphProperties = paragraph.New(A, "pPr");
            paragraphProperties.Append(paragraphProperties.New(A, "defRPr"));
            paragraph.Append(paragraphProperties);
            OfficeXmlNode run = paragraph.New(A, "r");
            run.Append(run.NewText(A, "t", text));
            paragraph.Append(run);
            rich.Append(paragraph);
            return rich;
        }

        internal static void ApplyChartStyle(ExcelPartRef chartPart, int styleId, int colorStyleId) {
            if (chartPart.IsNone) throw new ArgumentNullException(nameof(chartPart));
            ApplyChartStyle(chartPart, new ExcelChartStylePreset(styleId, colorStyleId));
        }

        internal static void ApplyChartStyle(ExcelPartRef chartPart, ExcelChartStylePreset preset) {
            if (chartPart.IsNone) throw new ArgumentNullException(nameof(chartPart));
            ArgumentNullException.ThrowIfNull(preset);

            byte[] styleBytes = preset.StyleXmlBytes ?? GetChartStyleBytes(preset.StyleId);
            byte[] colorBytes = preset.ColorXmlBytes ?? GetChartColorStyleBytes(preset.ColorStyleId);

            ExcelPartRef stylePart = chartPart.FirstPartOfKind(ExcelPartKind.ChartStyle);
            if (stylePart.IsNone) stylePart = chartPart.AddNewPart(ExcelPartKind.ChartStyle);
            else ApplyChartStyleLines(chartPart, remove: true);
            PopulateChartStyle(stylePart, styleBytes);
            ExcelPartRef colorStylePart = chartPart.FirstPartOfKind(ExcelPartKind.ChartColorStyle);
            if (colorStylePart.IsNone) colorStylePart = chartPart.AddNewPart(ExcelPartKind.ChartColorStyle);
            PopulateChartColorStyle(colorStylePart, colorBytes);
            ApplyChartStyleLines(chartPart);
        }

        /// <summary>
        /// Writes the axis lines and gridlines of the attached chart style. Office only applies a style part when the
        /// style is chosen in its interface; without stored lines it draws heavy black ones. Before another style is
        /// attached, <paramref name="remove"/> takes away the lines that still are those of the current one.
        /// </summary>
        private static void ApplyChartStyleLines(ExcelPartRef chartPart, bool remove = false) {
            OfficeXmlNode style = chartPart.FirstPartOfKind(ExcelPartKind.ChartStyle).Root;
            List<OfficeXmlNode> elements = chartPart.Root.Child(C, "chart").Child(C, "plotArea").Children().ToList();
            bool categories = elements.Any(element => element.NamespaceId == C && element.LocalName is "catAx" or "dateAx");
            foreach (OfficeXmlNode axis in elements) {
                string? entry = axis.NamespaceId != C ? null : axis.LocalName switch {
                    "catAx" or "dateAx" => "categoryAxis",
                    // The X axis of a scatter chart keeps a line, as a category axis does.
                    "valAx" => !categories && axis.Child(C, "axPos").Val() is "b" or "t" ? "categoryAxis" : "valueAxis",
                    "serAx" => "seriesAxis",
                    _ => null
                };
                if (entry == null) continue;
                Apply(axis, entry);
                Apply(axis.Child(C, "majorGridlines"), "gridlineMajor");
                Apply(axis.Child(C, "minorGridlines"), "gridlineMinor");
            }

            void Apply(OfficeXmlNode owner, string entry) {
                if (owner.IsNone) return;
                OfficeXmlNode stored = owner.Child(C, "spPr");
                if (stored.Exists != remove) return;
                OfficeXmlNode source = FindLocal(style, entry);
                if (source.IsNone) return;
                OfficeXmlNode line = FindLocal(source, "spPr").Child(A, "ln");
                // A line that depends on the series or on the effects of the theme is left to Office.
                if (line.Exists ? line.Descendants(A, "schemeClr").Any(color => color.Val() == "phClr")
                    : FindLocal(source, "lnRef").Attribute("idx") is not (null or "0")) return;
                OfficeXmlNode properties = owner.New(C, "spPr");
                if (line.Exists) properties.Append(line);
                else properties.Append(properties.New(A, "ln")).Append(properties.New(A, "noFill"));
                if (remove) {
                    if (stored.OuterXmlText() == properties.OuterXmlText()) stored.Remove();
                    return;
                }
                OfficeXmlNode text = owner.Child(C, "txPr");
                if (text.IsNone) text = owner.Child(C, "crossAx");
                owner.InsertBefore(properties, text);
            }

            static OfficeXmlNode FindLocal(OfficeXmlNode parent, string name) {
                foreach (OfficeXmlNode child in parent.Children())
                    if (child.LocalName == name) return child;
                return OfficeXmlNode.None;
            }
        }

        internal static void PopulateChartStyle(ExcelPartRef stylePart, byte[]? xmlBytes = null) {
            if (stylePart.IsNone) throw new ArgumentNullException(nameof(stylePart));

            xmlBytes ??= ChartStyle251Bytes.Value;
            stylePart.Feed(xmlBytes);
        }

        internal static void PopulateChartColorStyle(ExcelPartRef colorStylePart, byte[]? xmlBytes = null) {
            if (colorStylePart.IsNone) throw new ArgumentNullException(nameof(colorStylePart));

            xmlBytes ??= ChartColorStyle10Bytes.Value;
            colorStylePart.Feed(xmlBytes);
        }

        private static byte[] GetChartStyleBytes(int styleId) {
            if (styleId == 251) return ChartStyle251Bytes.Value;
            return ChartStyle251Bytes.Value;
        }

        private static byte[] GetChartColorStyleBytes(int colorStyleId) {
            if (colorStyleId == 10) return ChartColorStyle10Bytes.Value;
            return ChartColorStyle10Bytes.Value;
        }

        private static byte[] LoadEmbeddedResource(string resourceName) {
            var assembly = typeof(ExcelChartUtils).Assembly;
            using Stream? stream = assembly.GetManifestResourceStream(resourceName);
            if (stream == null) {
                throw new InvalidOperationException($"Missing embedded resource '{resourceName}'.");
            }

            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            return buffer.ToArray();
        }
    }
}
