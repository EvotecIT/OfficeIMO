using System.Xml.Linq;
using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointChart {
        internal const string Cx = OfficeOpenXmlChartExWriter.Namespace;
        private bool IsExtended => XmlElement.Child(ANs, "graphic").Child(ANs, "graphicData").Child(Cx, "chart").Exists;
        private bool IsDrawnExtended => OfficeOpenXmlChartExReader.IsDrawnType(ChartSpaceNode);
        private OfficeXmlNode ExtendedChart => ChartSpaceNode.Child(Cx, "chart");
        private OfficeXmlNode ExtendedRegion => ExtendedChart.Child(Cx, "plotArea").Child(Cx, "plotAreaRegion");
        private string ExtendedRenderNotice => "Image and PDF export cannot draw the ChartEx layout '" +
            ExtendedRegion.Child(Cx, "series").Attribute("layoutId") + "'.";

        private bool HasSingleExtendedFrame() {
            // Two frames can share one relationship and therefore a single package graph edge.
            string? id = XmlElement.Child(ANs, "graphic").Child(ANs, "graphicData").Child(Cx, "chart")
                .Attribute(OfficeXmlNamespaces.Relationships, "id");
            return id != null && OwnerPartRef.Root.Descendants(ANs, "graphicData")
                    .Count(item => item.Child(Cx, "chart").Attribute(OfficeXmlNamespaces.Relationships, "id") == id) == 1;
        }

        private string? ExtendedTitle {
            get {
                OfficeXmlNode text = ExtendedChart.Child(Cx, "title").Child(Cx, "tx");
                OfficeXmlNode data = text.Child(Cx, "txData");
                if (data.Exists) return data.Child(Cx, "v").InnerText;
                return text.Exists ? text.InnerText : null;
            }
            set {
                var part = ChartPartRef;
                if (!HasSingleExtendedFrame() || part.Document?.HasExclusiveChartWorkbook(part.Name, null) != true)
                    throw new NotSupportedException("A ChartEx title requires a chart part owned by one frame.");
                OfficeXmlNode chart = ExtendedChart;
                OfficeXmlNode old = chart.Child(Cx, "title");
                if (old.Exists) old.Remove();
                if (value != null) {
                    OfficeXmlNode title = chart.InsertBefore(chart.CreateElement(Cx, "title", "cx"), chart.FirstChild);
                    title.SetAttribute("pos", "t");
                    title.SetAttribute("align", "ctr");
                    title.SetAttribute("overlay", "0");
                    OfficeXmlNode node = title;
                    foreach (string name in new[] { "tx", "txData", "v" })
                        node = node.Append(node.CreateElement(Cx, name, "cx"));
                    node.SetInnerText(value);
                }
                MarkChartEdited();
            }
        }

        internal static void ValidateExtendedData(OfficeChartType kind, OfficeChartData data) {
            if (data.Series.Count == 0 || data.Categories.Count == 0)
                throw new ArgumentException("ChartEx requires categories and at least one series.", nameof(data));
            if (data.Series.Any(series => (series.ChartType ?? kind) != kind || series.AxisGroup != OfficeChartAxisGroup.Primary))
                throw new NotSupportedException("ChartEx does not support mixed layouts or secondary axes.");
        }

        // Histogram data has no category dimension. Keep its unused column verifiable on later edits.
        internal static OfficeChartData WorkbookData(OfficeChartType kind, OfficeChartData data) =>
            kind == OfficeChartType.Histogram ? new OfficeChartData(HistogramLabels(data.Categories.Count), data.Series) : data;

        private static string[] HistogramLabels(int count) =>
            Enumerable.Range(1, count).Select(i => i.ToString(CultureInfo.InvariantCulture)).ToArray();

        internal static byte[] ExtendedMarkup(OfficeChartType kind, OfficeChartData data, string? title, string workbookId, OfficeTheme theme) {
            var source = ExtendedSource(data, workbookId);
            return Encoding.UTF8.GetBytes(OfficeOpenXmlChartExWriter.BuildChartSpace(kind, data.Categories,
                data.Series.Select(item => (item.Name, item.Values)).ToList(), title, source,
                index => data.Series[index].Color?.Resolve(theme).ToRgbHex(), index => data.Series[index].Totals));
        }

        private static OfficeOpenXmlChartExWriter.DataSource ExtendedSource(OfficeChartData data, string workbookId) {
            string last = (data.Categories.Count + 1).ToString(CultureInfo.InvariantCulture);
            string Range(string column) => $"Sheet1!${column}$2:${column}${last}";
            return new OfficeOpenXmlChartExWriter.DataSource(Range("A"),
                index => Range(OfficeOpenXmlChartWriter.ColumnLetter(index + 2)),
                index => "Sheet1!$" + OfficeOpenXmlChartWriter.ColumnLetter(index + 2) + "$1", workbookId);
        }

        private const string UnsafeExtendedEdit = "Editing requires an exclusive, single-table workbook with matching ChartEx formulas and caches.";

        private bool TryGetExtendedEdit(out OfficeChartSnapshot current, out IOfficeChartEmbeddedPackage workbook, out byte[] original) {
            original = Array.Empty<byte>();
            workbook = null!;
            if (!TryReadExtended(out current)) return false;
            if (ExtendedChart.Child(Cx, "title").Child(Cx, "tx").Child(Cx, "txData").Child(Cx, "f").Exists)
                return false;
            foreach (var axis in ExtendedChildren(ExtendedChart.Child(Cx, "plotArea"), "axis")) {
                if (axis.Child(Cx, "title").Child(Cx, "tx").Child(Cx, "txData").Child(Cx, "f").Exists) return false;
            }
            if (!HasSingleExtendedFrame()) return false;
            IOfficeChartPart part = SharedChartPart;
            var packages = part.EmbeddedPackages(2);
            if (packages.Count != 1 || !PowerPointDocument.IsSafeChartWorkbookPart(part, packages[0])) return false;
            workbook = packages[0];
            var chart = ChartPartRef;
            if (!chart.TryGetRelationship(workbook.RelationshipId, out var link) ||
                chart.Document?.HasExclusiveChartWorkbook(chart.Name, link.TargetPart.Name) != true) return false;
            var binding = ExtendedSource(current.Data, workbook.RelationshipId);
            var sources = ExtendedChildren(ChartSpaceNode.Child(Cx, "chartData"), "data").ToArray();
            var series = ExtendedChildren(ExtendedRegion, "series").Where(item => item.Child(Cx, "dataId").Exists).ToArray();
            if (sources.Length != current.Data.Series.Count || series.Length != sources.Length) return false;
            bool histogram = current.ChartType == OfficeChartType.Histogram;
            for (int i = 0; i < sources.Length; i++) {
                string key = i.ToString(CultureInfo.InvariantCulture);
                var category = sources[i].Child(Cx, "strDim");
                var values = sources[i].Child(Cx, "numDim");
                if (sources[i].Attribute("id") != key || series[i].Child(Cx, "dataId").Attribute("val") != key ||
                    series[i].Child(Cx, "tx").Child(Cx, "txData").Child(Cx, "f").InnerText != binding.NameFormula!(i) ||
                    sources[i].Children().ToList().Count != (histogram ? 1 : 2) ||
                    !histogram && (category.Attribute("type") != "cat" || category.Child(Cx, "f").InnerText != binding.CategoriesFormula) ||
                    values.Attribute("type") is not ("val" or "size") || values.Child(Cx, "f").InnerText != binding.ValuesFormula(i)) return false;
            }
            using Stream stream = workbook.OpenRead();
            original = OfficeOpenXmlChartWorkbookSecurity.ReadAndValidate(stream);
            return PowerPointChartWorkbookEditor.ContainsOnlyChartTable(original, current.Data);
        }

        private PowerPointChart UpdateExtendedData(OfficeChartData data) {
            if (!TryGetExtendedEdit(out var current, out var workbook, out var original))
                throw new NotSupportedException(UnsafeExtendedEdit);
            ValidateExtendedData(current.ChartType, data);
            if (data.Series.Count != current.Data.Series.Count)
                throw new NotSupportedException("Changing the number of ChartEx series may invalidate the native layout.");
            OfficeOpenXmlChartWriter.ValidateSharedChartData(data, current.ChartType);
            byte[] bytes = PowerPointChartWorkbookEditor.Update(original, WorkbookData(current.ChartType, data));
            byte[] markup = ExtendedMarkup(current.ChartType, data, Title, workbook.RelationshipId, ColorTheme);
            // Keep the title, formatting, axes and series identities. Only the data and name caches
            // belong to this edit. Refuse layouts that do not use our one-table worksheet binding.
            using var input = new MemoryStream(ChartSpaceNode.OuterXml(), writable: false);
            var document = PowerPointXmlReader.LoadPackagePartXml(input, LoadOptions.PreserveWhitespace);
            XNamespace cx = Cx;
            var replacement = XElement.Parse(Encoding.UTF8.GetString(markup));
            var existing = document.Root!.Element(cx + "chartData")!;
            var sources = existing.Elements(cx + "data").ToArray();
            var series = document.Root.Element(cx + "chart")!.Element(cx + "plotArea")!.Element(cx + "plotAreaRegion")!
                .Elements(cx + "series").Where(s => s.Element(cx + "dataId") != null).ToArray();
            var updated = replacement.Element(cx + "chartData")!.Elements(cx + "data").ToArray();
            var layouts = replacement.Descendants(cx + "series").Where(s => s.Element(cx + "dataId") != null).Select(s => s.Element(cx + "layoutPr")?.Element(cx + "subtotals")).ToArray();
            var names = replacement.Descendants(cx + "txData").Where(t => t.Parent?.Parent?.Name == cx + "series").ToArray();
            for (int i = 0; i < series.Length; i++) {
                var name = series[i].Element(cx + "tx")!.Element(cx + "txData")!;
                sources[i].ReplaceWith(updated[i]);
                name.ReplaceWith(names[i]);
                if (current.ChartType != OfficeChartType.Waterfall) continue;
                XElement? layout = series[i].Element(cx + "layoutPr");
                if (data.Series[i].Totals == null) {
                    // Totals of values that no longer exist are left out.
                    layout?.Element(cx + "subtotals")?.Elements(cx + "idx").Where(item =>
                        int.TryParse((string?)item.Attribute("val"), NumberStyles.None, CultureInfo.InvariantCulture, out int point) && point >= data.Series[i].Values.Count).Remove();
                    continue;
                }
                layout?.Element(cx + "subtotals")?.Remove();
                if (layouts[i] == null) continue;
                if (layout == null) series[i].Element(cx + "dataId")!.AddAfterSelf(layout = new XElement(cx + "layoutPr"));
                layout.Add(layouts[i]);
            }
            byte[] chartBytes = Encoding.UTF8.GetBytes(document.Root.ToString(SaveOptions.DisableFormatting));
            workbook.Replace(bytes);
            try {
                ChartPartRef.ReplaceBytes(chartBytes);
            } catch {
                workbook.Replace(original);
                throw;
            }
            return this;
        }

        private static IEnumerable<OfficeXmlNode> ExtendedChildren(OfficeXmlNode parent, string name) =>
            parent.Children().ToList().Where(node => node.Is(Cx, name));

        private bool TryReadExtended(out OfficeChartSnapshot snapshot) {
            snapshot = null!;
            OfficeXmlNode region = ExtendedRegion;
            var layers = ExtendedChildren(region, "series").ToList();
            OfficeChartType? kind = OfficeOpenXmlChartExWriter.ParseType(layers);
            if (kind == null) return false;
            var sources = new Dictionary<string, OfficeXmlNode>();
            foreach (OfficeXmlNode node in ExtendedChildren(ChartSpaceNode.Child(Cx, "chartData"), "data")) {
                if (node.Attribute("id") is not string id || sources.ContainsKey(id)) return false;
                sources.Add(id, node);
            }
            string[]? categories = null;
            var series = new List<OfficeSeries>();
            int remaining = PowerPointUtils.MaximumSharedChartPoints;
            foreach (OfficeXmlNode item in layers) {
                string? layout = item.Attribute("layoutId");
                if (layout == "paretoLine" && kind == OfficeChartType.Pareto) continue;
                if (layout != OfficeOpenXmlChartExWriter.Layout(kind.Value) ||
                    item.Child(Cx, "dataId").Attribute("val") is not string id ||
                    !sources.TryGetValue(id, out OfficeXmlNode source)) return false;
                string[]? numbers = ReadLevel(source.Child(Cx, "numDim"), remaining);
                if (numbers == null) return false;
                string[]? labels = kind == OfficeChartType.Histogram
                    ? HistogramLabels(numbers.Length)
                    : ReadLevel(source.Child(Cx, "strDim"), remaining);
                if (labels == null || labels.Length != numbers.Length || categories != null && !categories.SequenceEqual(labels)) return false;
                categories = labels;
                remaining -= numbers.Length;
                double[] values = new double[numbers.Length];
                for (int i = 0; i < numbers.Length; i++)
                    if (!double.TryParse(numbers[i], NumberStyles.Float, CultureInfo.InvariantCulture, out values[i]) ||
                        double.IsInfinity(values[i]) || double.IsNaN(values[i])) return false;
                string name = item.Child(Cx, "tx").Child(Cx, "txData").Child(Cx, "v").InnerText;
                series.Add(new OfficeSeries(name, values) {
                    Totals = kind != OfficeChartType.Waterfall ? null : ExtendedChildren(item.Child(Cx, "layoutPr").Child(Cx, "subtotals"), "idx")
                        .Select(point => point.IntVal()).OfType<int>().Where(point => point >= 0 && point < values.Length).ToArray()
                });
            }
            if (categories == null) return false;
            snapshot = new OfficeChartSnapshot(kind.Value, new OfficeChartData(categories, series)) {
                Name = Name ?? string.Empty, Title = Title, Width = Width, Height = Height
            };
            return true;
        }

        private static string[]? ReadLevel(OfficeXmlNode dimension, int remaining) {
            OfficeXmlNode level = dimension.Child(Cx, "lvl");
            if (level.IsNone || ExtendedChildren(dimension, "lvl").Skip(1).Any() ||
                !int.TryParse(level.Attribute("ptCount"), NumberStyles.None, CultureInfo.InvariantCulture, out int count) ||
                count <= 0 || count > remaining) return null;
            var result = new string[count];
            int i = 0;
            foreach (OfficeXmlNode point in ExtendedChildren(level, "pt")) {
                if (i == count || point.Attribute("idx") != i.ToString(CultureInfo.InvariantCulture)) return null;
                result[i++] = point.InnerText;
            }
            return i == count ? result : null;
        }
    }
}
