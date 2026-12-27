using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// The chart members that reach the package: finding, adding and saving the chart part and its embedded workbook.
    /// </summary>
    public partial class WordChart {
        /// <summary>The chart part as the shared chart reader and writer take it, or null.</summary>
        private IOfficeChartPart? SharedChartPart => OwnedChartPart;

        /// <summary>The chart's <c>w:drawing</c>.</summary>
        internal OfficeXmlNode DrawingElement => DrawingNode;

        /// <summary>The chart part's <c>c:chartSpace</c>, or none, as the converters read it.</summary>
        internal OfficeXmlNode ChartSpaceRoot => ChartSpaceNode;

        /// <summary>The chart part's name, or null when the chart has no part.</summary>
        internal string? ChartPartName => OwnedChartPart?.PartName;

        /// <summary>The chart part in OfficeIMO's own package.</summary>
        private WordOwnedChartPart? OwnedChartPart => DrawingNode.Tree != null
            ? WordOwnedChartPart.Resolve(_document, DrawingNode, ChartReferenceId(DrawingNode))
            : null;

        /// <summary>The chart part's <c>c:chartSpace</c>, or none.</summary>
        private OfficeXmlNode ChartSpaceNode => OwnedChartPart?.ChartSpace ?? default;

        /// <summary>Marks the chart part edited so it is written on save.</summary>
        private void SaveChartSpace() => OwnedChartPart?.MarkEdited();

        /// <summary>The document theme's color scheme, which scheme colors in the chart resolve through, or none.</summary>
        private OfficeXmlNode ThemeColorScheme => OwnedChartPart?.ThemeColorScheme ?? default;

        /// <summary>The document theme's font scheme, or none.</summary>
        private OfficeXmlNode ThemeFontScheme => OwnedChartPart?.HostFontScheme ?? default;

        /// <summary>Whether the document settings map theme color slots to other slots.</summary>
        private bool DocumentRemapsThemeColors() {
            WordPackageView? package = _document != null ? WordPackageView.For(_document) : WordPackageView.OwnedPartContaining(DrawingNode)?.Package;
            OfficeXmlNode map = package?.Main?.FirstPart(WordPackageView.SettingsRelationshipType)?
                .RootNamed(WordXml.W, "settings").Child(WordXml.W, "clrSchemeMapping") ?? default;
            if (map.IsNone) return false;
            foreach ((string slot, string expected) in new[] {
                         ("bg1", "light1"), ("t1", "dark1"), ("bg2", "light2"), ("t2", "dark2"), ("accent1", "accent1"),
                         ("accent2", "accent2"), ("accent3", "accent3"), ("accent4", "accent4"), ("accent5", "accent5"),
                         ("accent6", "accent6"), ("hyperlink", "hyperlink"), ("followedHyperlink", "followedHyperlink") }) {
                if (map.Attribute(WordXml.W, slot) != expected) return true;
            }
            return false;
        }

        /// <summary>Reads the drawing's package geometry.</summary>
        private bool TryReadDrawingLayout(out WordDrawingLayoutInfo snapshot) =>
            WordDrawingLayoutReader.TryRead(DrawingNode, out snapshot);

        /// <summary>Sets the drawing's extent.</summary>
        private void SetDrawingExtent(long widthEmus, long? heightEmus) => WordDrawingLayoutReader.SetExtent(DrawingNode, widthEmus, heightEmus);

        /// <summary>The paragraph's own element, for building and inserting runs.</summary>
        private static OfficeXmlNode ParagraphNode(WordParagraph paragraph) => paragraph.ParagraphNode;

        /// <summary>
        /// Adds an empty chart part under the story part that holds <paramref name="paragraph"/> and returns its relationship
        /// id and new <c>c:chartSpace</c>.
        /// </summary>
        private (string RelationshipId, OfficeXmlNode ChartSpace) AddChartPart(WordParagraph paragraph) {
            WordPartView ownerPart = WordPackageView.PartContaining(_document, paragraph.ParagraphNode)
                ?? throw new InvalidOperationException("The paragraph is not part of a document story.");
            SeedOwnedAxisIds(_document);
            (string id, WordOwnedChartPart created) = WordOwnedChartPart.Create(_document, ownerPart);
            return (id, created.ChartSpace);
        }

        /// <summary>Replaces the chart part's root with a new, empty one, as the shared chart writer fills a fresh root.</summary>
        private void ReplaceChartSpaceRoot() =>
            (OwnedChartPart ?? throw new InvalidOperationException("The chart has no native drawing part.")).ResetChartSpace();

        /// <summary>Adds an embedded workbook package to the chart part and returns its relationship id.</summary>
        private string AddEmbeddedWorkbook() =>
            (OwnedChartPart ?? throw new InvalidOperationException("The chart has no native drawing part."))
                .AddEmbeddedPackage(OfficeOpenXmlChartWriter.SharedWorkbookContentType, ".xlsx");

        /// <summary>Replaces the bytes of the embedded package <paramref name="relationshipId"/> names.</summary>
        private void WriteEmbeddedPackage(string relationshipId, byte[] data) =>
            (OwnedChartPart ?? throw new InvalidOperationException("The chart has no native drawing part."))
                .WriteEmbeddedPackage(relationshipId, data);

        /// <summary>Raises the shared chart writer's axis id seed above the charts of the document, once per document.</summary>
        private static void SeedOwnedAxisIds(WordDocument document) {
            if (document._ownedAxisIdsSeeded) return;
            document._ownedAxisIdsSeeded = true;
            WordPartView? main = WordPackageView.For(document).Main;
            if (main == null) return;
            RaiseAxisIdSeedAbove(main.Parts(OfficeOpcRelationshipTypes.Chart)
                .Select(part => part.RootNamed(NsC, "chartSpace")));
        }

        private static void RaiseAxisIdSeedAbove(IEnumerable<OfficeXmlNode> chartSpaces) {
            uint max = 0U;
            foreach (OfficeXmlNode space in chartSpaces) {
                OfficeXmlNode chart = space.Child(NsC, "chart");
                if (chart.IsNone) continue;
                OfficeXmlNode plot = chart.Child(NsC, "plotArea");
                if (plot.IsNone) continue;
                // Axis ids sit in the plot area's chart groups and axes. An id that isn't an unsigned number can't collide
                // with one this library allocates.
                for (OfficeXmlNode holder = plot.FirstChild; !holder.IsNone; holder = holder.NextSibling) {
                    if (holder.NamespaceId != NsC || !IsChartGroup(holder) && !IsAxis(holder)) continue;
                    foreach (OfficeXmlNode axis in holder.Children(NsC, "axId")) {
                        if (uint.TryParse(axis.Val(), System.Globalization.NumberStyles.AllowLeadingWhite | System.Globalization.NumberStyles.AllowTrailingWhite,
                                System.Globalization.CultureInfo.InvariantCulture, out uint value) && value > max) max = value;
                    }
                }
            }
            OfficeOpenXmlChartWriter.AdvanceAxisSeed(max);
        }
    }
}
