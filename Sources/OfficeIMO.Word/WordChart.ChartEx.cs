using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Charts Office 2016 added (funnel, waterfall, box and whisker, treemap, sunburst, histogram and Pareto), which live
    /// in a ChartEx part with an embedded workbook. Word shows them through a markup-compatibility choice; older readers
    /// take the empty fallback.
    /// </summary>
    public partial class WordChart {
        private const string ChartExPrefix = "cx";

        /// <summary>Adds a ChartEx chart to the paragraph <paramref name="addParagraph"/> creates and returns it.</summary>
        internal static WordChart CreateChartEx(WordDocument document, Func<WordParagraph> addParagraph, OfficeChartType kind,
            OfficeChartData data, string? title, OfficeLength width, OfficeLength height, bool roundedCorners) {
            ValidateChartExData(kind, data);
            if (roundedCorners)
                throw new NotSupportedException("A " + kind + " chart cannot have rounded corners: the Office 2016 chart format has no such setting.");
            // Everything that can reject the data runs before the document changes.
            if (title != null) {
                try {
                    System.Xml.XmlConvert.VerifyXmlChars(title);
                } catch (System.Xml.XmlException exception) {
                    throw new ArgumentException("The chart title contains a character XML can't hold.", nameof(title), exception);
                }
            }
            byte[] workbook = OfficeOpenXmlChartWriter.BuildWorkbook(data, kind);
            WordParagraph paragraph = addParagraph();
            WordPartView owner = WordPackageView.PartContaining(document, paragraph.ParagraphNode)
                ?? throw new InvalidOperationException("The paragraph is not part of a document story.");
            OfficeOpcEditablePackage package = owner.Package.OwnedPackage;
            string partName = package.NumberedPartName("/word/charts/chartEx", ".xml");
            string workbookName = package.NumberedPartName("/word/embeddings/Microsoft_Excel_Worksheet", ".xlsx");
            package.CreateBinaryPart(workbookName, OfficeOpenXmlChartWriter.SharedWorkbookContentType, workbook);
            package.CreateBinaryPart(partName, OfficeOpenXmlChartExWriter.ContentType, Array.Empty<byte>());
            string workbookId = package.AddRelationship(partName, OfficeOpcRelationshipTypes.Package, workbookName);
            byte[] markup = ChartExMarkup(document, kind, data, title, workbookId);
            package.ReplacePart(partName, markup, markup.Length);
            // Word refuses to open a document whose ChartEx part has no style and color parts.
            AddChartExStylePart(package, partName, "/word/charts/style", "application/vnd.ms-office.chartstyle+xml",
                OfficeOpcRelationshipTypes.ChartStyle, "chart-style-251.xml");
            AddChartExStylePart(package, partName, "/word/charts/colors", "application/vnd.ms-office.chartcolorstyle+xml",
                "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle", "chart-colors-10.xml");
            string chartId = package.AddRelationship(owner.PartName, OfficeOpenXmlChartExWriter.RelationshipType, partName);
            document._ownedModel?.MarkChanged();

            var chart = new WordChart(document, paragraph, default(OfficeXmlNode));
            OfficeXmlNode paragraphNode = ParagraphNode(paragraph);
            OfficeXmlNode run = paragraphNode.CreateElement(OfficeXmlNamespaces.WordprocessingML, "r");
            OfficeXmlNode alternate = run.AppendNew(NsMc, "AlternateContent");
            alternate.DeclareNamespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            OfficeXmlNode choice = alternate.AppendNew(NsMc, "Choice");
            string requiredPrefix = kind == OfficeChartType.Funnel ? "cx2" : "cx1";
            choice.DeclareNamespace(requiredPrefix, OfficeOpenXmlChartExWriter.RequiredNamespace(kind));
            choice.SetAttribute("Requires", requiredPrefix);
            choice.Append(chart.CreateChartDrawing(choice, chartId, width, height, chartEx: true));
            alternate.AppendNew(NsMc, "Fallback");
            run = paragraphNode.Append(run);
            paragraph.MarkInlineEdit(run);
            chart.DrawingNode = run.Child(NsMc, "AlternateContent").Child(NsMc, "Choice")
                .Child(OfficeXmlNamespaces.WordprocessingML, "drawing");
            return chart;
        }

        private static void AddChartExStylePart(OfficeOpcEditablePackage package, string chartPart, string name, string contentType,
            string relationshipType, string resource) {
            string partName = package.NumberedPartName(name, ".xml");
            using Stream stream = typeof(WordChart).Assembly.GetManifestResourceStream("OfficeIMO.Word.Charts." + resource)
                ?? throw new InvalidOperationException("The chart style resource " + resource + " is missing from the assembly.");
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            package.CreateBinaryPart(partName, contentType, buffer.ToArray());
            package.AddRelationship(chartPart, relationshipType, partName);
        }

        /// <summary>Whether a <c>w:drawing</c> shows a ChartEx chart: its frame's graphic data is a <c>cx:chart</c> reference.</summary>
        internal static bool IsChartExDrawing(OfficeXmlNode drawing) {
            OfficeXmlNode graphicData = SelectedChild(SelectedChild(DrawingFrame(drawing), NsA, "graphic"), NsA, "graphicData");
            return graphicData.Attribute("uri") == OfficeOpenXmlChartExWriter.Namespace &&
                !graphicData.Child(OfficeOpenXmlChartExWriter.Namespace, "chart").IsNone;
        }

        /// <summary>Whether the chart is an Office 2016 ChartEx chart, which the classic chart members don't edit.</summary>
        internal bool IsChartEx => ChartExPart != null;

        /// <summary>The ChartEx part this chart's drawing shows, or null for a classic chart.</summary>
        private WordPartView? ChartExPart => FindChartExPart(DrawingNode);

        /// <summary>Whether a <c>w:drawing</c> shows an Office 2016 chart that image, PDF and HTML export draw.</summary>
        internal static bool IsDrawnChartEx(OfficeXmlNode drawing) {
            if (FindChartExPart(drawing) is not { } part || !OfficeOpenXmlChartExReader.IsDrawnType(part.Root)) return false;
            OfficeXmlNode choice = drawing.Parent;
            return !choice.Is(NsMc, "Choice") || WordAlternateContentResolver.SelectBranch(choice.Parent).Node == choice.Node;
        }

        /// <summary>Whether the Office 2016 chart of a <c>w:drawing</c> can be drawn, read from its package alone.</summary>
        internal static bool CanProject(OfficeXmlNode drawing) => new WordChart(null!, null!, drawing).TryGetOfficeSnapshot(out _);

        internal static WordPartView? FindChartExPart(OfficeXmlNode drawing) {
            if (drawing.Tree == null) return null;
            OfficeXmlNode graphicData = SelectedChild(SelectedChild(DrawingFrame(drawing), NsA, "graphic"), NsA, "graphicData");
            if (graphicData.Attribute("uri") != OfficeOpenXmlChartExWriter.Namespace) return null;
            string? id = graphicData.Child(OfficeOpenXmlChartExWriter.Namespace, "chart").Attribute(NsR, "id");
            WordPartView? owner = WordPackageView.OwnedPartContaining(drawing);
            if (id == null || owner == null ||
                owner.PartRelationshipType(id) != OfficeOpenXmlChartExWriter.RelationshipType) return null;
            return owner.GetPartById(id);
        }

        /// <summary>Rewrites a ChartEx chart and its embedded workbook from new data.</summary>
        private bool TryReplaceChartExData(OfficeChartType kind, OfficeChartData data) {
            WordPartView? part = ChartExPart;
            if (part == null) return false;
            if (!OfficeOpenXmlChartExWriter.IsChartExKind(kind))
                throw new NotSupportedException("A ChartEx chart can only take data for another ChartEx chart type.");
            ValidateChartExData(kind, data);
            string? title = ChartExTitle(part);
            if (kind == OfficeChartType.Waterfall) data = KeepTotals(part, data);
            byte[] workbook = OfficeOpenXmlChartWriter.BuildWorkbook(data, kind);
            string? workbookId = part.Relationships.Where(relationship =>
                relationship.Type == OfficeOpcRelationshipTypes.Package).Select(relationship => relationship.Id).FirstOrDefault();
            if (workbookId != null) {
                (part.GetPartById(workbookId) ?? throw new InvalidOperationException("The chart's embedded workbook is missing."))
                    .ReplaceContent(workbook);
            } else {
                OfficeOpcEditablePackage package = part.Package.OwnedPackage;
                string workbookName = package.NumberedPartName("/word/embeddings/Microsoft_Excel_Worksheet", ".xlsx");
                package.CreateBinaryPart(workbookName, OfficeOpenXmlChartWriter.SharedWorkbookContentType, workbook);
                workbookId = package.AddRelationship(part.PartName, OfficeOpcRelationshipTypes.Package, workbookName);
            }
            part.ReplaceContent(ChartExMarkup(_document, kind, data, title, workbookId));
            _document._ownedModel?.MarkChanged();
            return true;
        }

        // A series that names no totals keeps those of the chart whose values still exist.
        private static OfficeChartData KeepTotals(WordPartView part, OfficeChartData data) {
            string cx = OfficeOpenXmlChartExWriter.Namespace;
            int[][] stored = part.Root.Child(cx, "chart").Child(cx, "plotArea").Child(cx, "plotAreaRegion").Children().ToList()
                .Where(series => series.Is(cx, "series") && series.Attribute("layoutId") == "waterfall" && series.Attribute("hidden") is not ("1" or "true"))
                .Select(series => series.Child(cx, "layoutPr").Child(cx, "subtotals").Children().ToList().Where(item => item.Is(cx, "idx"))
                    .Select(item => int.TryParse(item.Attribute("val"), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int point) ? point : -1)
                    .Where(point => point >= 0).ToArray()).ToArray();
            return new OfficeChartData(data.Categories, data.Series.Select((series, index) => series.Totals != null || index >= stored.Length ? series
                : series with { Totals = stored[index].Where(point => point < series.Values.Count).ToArray() }));
        }

        private static string? ChartExTitle(WordPartView part) {
            OfficeXmlNode title = part.Root.Child(OfficeOpenXmlChartExWriter.Namespace, "chart")
                .Child(OfficeOpenXmlChartExWriter.Namespace, "title");
            OfficeXmlNode text = title.Child(OfficeOpenXmlChartExWriter.Namespace, "tx");
            // A title linked to a cell keeps its formula in cx:f; its text is the cached cx:v.
            OfficeXmlNode data = text.Child(OfficeOpenXmlChartExWriter.Namespace, "txData");
            if (data.Exists) {
                OfficeXmlNode value = data.Child(OfficeOpenXmlChartExWriter.Namespace, "v");
                if (value.IsNone)
                    throw new NotSupportedException("Replacing a chart workbook requires a cached value for a formula-linked title; the existing chart and workbook are preserved.");
                return value.InnerText;
            }
            OfficeXmlNode rich = text.Child(OfficeOpenXmlChartExWriter.Namespace, "rich");
            if (rich.IsNone) return null;
            return string.Join("\n", rich.Children(OfficeXmlNamespaces.DrawingML, "p").ToList().Select(paragraph =>
                string.Concat(paragraph.Descendants(OfficeXmlNamespaces.DrawingML, "t").Select(run => run.InnerText))));
        }

        private static byte[] ChartExMarkup(WordDocument document, OfficeChartType kind, OfficeChartData data, string? title, string workbookId) {
            int lastRow = data.Categories.Count + 1;
            var source = new OfficeOpenXmlChartExWriter.DataSource(
                "Sheet1!$A$2:$A$" + lastRow.ToString(System.Globalization.CultureInfo.InvariantCulture),
                index => {
                    string column = OfficeOpenXmlChartWriter.ColumnLetter(index + 2);
                    return "Sheet1!$" + column + "$2:$" + column + "$" + lastRow.ToString(System.Globalization.CultureInfo.InvariantCulture);
                },
                index => "Sheet1!$" + OfficeOpenXmlChartWriter.ColumnLetter(index + 2) + "$1",
                workbookId);
            string markup = OfficeOpenXmlChartExWriter.BuildChartSpace(kind, data.Categories,
                data.Series.Select(series => (series.Name, series.Values)).ToList(), title, source,
                index => data.Series[index].Color is OfficeColor color ? color.Resolve(document.EffectiveCreationTheme).ToRgbHex() : null, index => data.Series[index].Totals);
            return Encoding.UTF8.GetBytes(markup);
        }

        // A ChartEx chart has one layout for all its series and no secondary axes.
        private static void ValidateChartExData(OfficeChartType kind, OfficeChartData data) {
            ArgumentNullException.ThrowIfNull(data);
            OfficeOpenXmlChartWriter.ValidateSharedChartData(data, kind);
            if (data.Categories.Count == 0)
                throw new ArgumentException("A " + kind + " chart needs at least one category.", nameof(data));
            if (data.Series.Count == 0)
                throw new ArgumentException("A " + kind + " chart needs at least one series.", nameof(data));
            if (data.Series.Any(series => series.ChartType.HasValue && series.ChartType.Value != kind ||
                    series.AxisGroup != OfficeIMO.OfficeChartAxisGroup.Primary))
                throw new NotSupportedException("A " + kind + " chart cannot combine series of other chart types or secondary axes.");
        }
    }
}
