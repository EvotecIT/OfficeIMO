using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using WordDrawing = DocumentFormat.OpenXml.Wordprocessing.Drawing;

namespace OfficeIMO.Word {
    /// <summary>
    /// The chart members that still reach the Open XML SDK package: finding, adding and saving the chart part. Chart markup
    /// itself is read and written through <see cref="OfficeXmlNode"/>.
    /// </summary>
    public partial class WordChart {
        internal WordChart(WordDocument document, WordParagraph paragraph, WordDrawing drawing)
            : this(document, paragraph, OfficeXmlNode.FromSdk(drawing)) {
        }

        /// <summary>The chart part the drawing references, or null when it has none or the reference is broken.</summary>
        internal ChartPart? ChartPart {
            get {
                BindSdkDrawing();
                if (DrawingNode.SdkElement is not OpenXmlElement drawing) return null;
                string? id = ChartReferenceId(DrawingNode);
                if (string.IsNullOrWhiteSpace(id)) return null;
                try {
                    return WordPartOwnership.Resolve(_document, drawing).GetPartById(id!) as ChartPart;
                } catch (ArgumentOutOfRangeException) {
                    return null;
                } catch (InvalidOperationException) {
                    return null;
                } catch (OpenXmlPackageException) {
                    return null;
                }
            }
        }

        /// <summary>The chart's drawing as the converters still take it.</summary>
        internal WordDrawing? Drawing {
            get {
                BindSdkDrawing();
                return DrawingNode.SdkElement as WordDrawing;
            }
        }

        /// <summary>
        /// Moves a chart read from OfficeIMO's own package onto the SDK package, for the authoring steps that still write
        /// parts through it. Positions in the owned tree map one to one onto the SDK tree built from it.
        /// </summary>
        private void BindSdkDrawing() {
            if (_drawingNode.Tree is not { } tree) return;
            int node = _drawingNode.Node;
            _document.OpenSdkPackage(null);
            if (_document.FindSdkWordNodeMap(tree) is not { } elements || node < 0 || node >= elements.Length
                || elements[node] is not OpenXmlElement drawing) {
                throw new InvalidOperationException("The chart is no longer part of the document.");
            }
            _drawingNode = OfficeXmlNode.FromSdk(drawing);
            OfficeXmlNode space = ChartSpaceNode;
            _chartNode = space.IsNone ? default : space.Child(NsC, "chart");
        }

        /// <summary>The chart part as the shared chart reader and writer take it, or null.</summary>
        private IOfficeChartPart? SharedChartPart => DrawingNode.Tree != null
            ? OwnedChartPart
            : ChartPart is { } part ? new OfficeSdkChartPart(part) : null;

        /// <summary>The chart's <c>w:drawing</c>.</summary>
        internal OfficeXmlNode DrawingElement => DrawingNode;

        /// <summary>The chart part's <c>c:chartSpace</c>, or none, as the converters read it.</summary>
        internal OfficeXmlNode ChartSpaceRoot => ChartSpaceNode;

        /// <summary>The chart part's name, or null when the chart has no part.</summary>
        internal string? ChartPartName => DrawingNode.Tree != null ? OwnedChartPart?.PartName : ChartPart?.Uri?.ToString();

        /// <summary>The chart part in OfficeIMO's own package, while the owned layer holds the document.</summary>
        private WordOwnedChartPart? OwnedChartPart => WordOwnedChartPart.Resolve(_document, DrawingNode, ChartReferenceId(DrawingNode));

        /// <summary>The chart part's <c>c:chartSpace</c>, or none.</summary>
        private OfficeXmlNode ChartSpaceNode => DrawingNode.Tree != null
            ? OwnedChartPart?.ChartSpace ?? default
            : OfficeXmlNode.FromSdk(ChartPart?.ChartSpace);

        /// <summary>Writes the chart space to its part now, as edits through the SDK's loaded tree are otherwise held.</summary>
        private void SaveChartSpace() {
            if (DrawingNode.Tree != null) OwnedChartPart?.MarkEdited();
            else ChartPart?.ChartSpace?.Save();
        }

        /// <summary>The document theme's color scheme, which scheme colors in the chart resolve through, or none.</summary>
        private OfficeXmlNode ThemeColorScheme => DrawingNode.Tree != null
            ? OwnedChartPart?.ThemeColorScheme ?? default
            : OfficeXmlNode.FromSdk(_document.MainDocumentPartRoot.ThemePart?.Theme?.ThemeElements?.ColorScheme);

        /// <summary>The document theme's font scheme, or none.</summary>
        private OfficeXmlNode ThemeFontScheme => DrawingNode.Tree != null
            ? OwnedChartPart?.HostFontScheme ?? default
            : OfficeXmlNode.FromSdk(_document.MainDocumentPartRoot.ThemePart?.Theme?.ThemeElements?.FontScheme);

        /// <summary>Whether the document settings map theme color slots to other slots.</summary>
        private bool DocumentRemapsThemeColors() {
            if (DrawingNode.Tree != null) {
                OfficeXmlNode map = WordPackageView.For(_document).Main?.FirstPart(WordPackageView.SettingsRelationshipType)?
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
            var mapping = _document.MainDocumentPartRoot.DocumentSettingsPart?.Settings?
                .GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.ColorSchemeMapping>();
            return mapping != null && (
                mapping.Background1?.Value != DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.Light1 ||
                mapping.Text1?.Value != DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.Dark1 ||
                mapping.Background2?.Value != DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.Light2 ||
                mapping.Text2?.Value != DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.Dark2 ||
                mapping.Accent1?.Value != DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.Accent1 ||
                mapping.Accent2?.Value != DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.Accent2 ||
                mapping.Accent3?.Value != DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.Accent3 ||
                mapping.Accent4?.Value != DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.Accent4 ||
                mapping.Accent5?.Value != DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.Accent5 ||
                mapping.Accent6?.Value != DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.Accent6 ||
                mapping.Hyperlink?.Value != DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.Hyperlink ||
                mapping.FollowedHyperlink?.Value != DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.FollowedHyperlink);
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
            OfficeXmlNode paragraphNode = paragraph.ParagraphNode;
            if (paragraphNode.Tree != null) {
                WordPartView ownerPart = WordPackageView.PartContaining(_document, paragraphNode)
                    ?? throw new InvalidOperationException("The paragraph is not part of a document story.");
                SeedOwnedAxisIds(_document);
                (string id, WordOwnedChartPart created) = WordOwnedChartPart.Create(_document, ownerPart);
                return (id, created.ChartSpace);
            }
            OpenXmlPart owner = WordPartOwnership.Resolve(_document, paragraph._paragraph);
            ChartPart part = owner.AddNewPart<ChartPart>();
            SetNewChartSpace(part);
            return (owner.GetIdOfPart(part), OfficeXmlNode.FromSdk(part.ChartSpace));
        }

        /// <summary>Gives the chart part a new, empty <c>c:chartSpace</c> declaring the chart, drawing and relationship namespaces.</summary>
        private static void SetNewChartSpace(ChartPart part) {
            var space = new C.ChartSpace();
            space.AddNamespaceDeclaration("c", "http://schemas.openxmlformats.org/drawingml/2006/chart");
            space.AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main");
            space.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            part.ChartSpace = space;
        }

        /// <summary>Replaces the chart part's root with a new, empty one, as the shared chart writer fills a fresh root.</summary>
        private void ReplaceChartSpaceRoot() {
            if (DrawingNode.Tree != null) {
                (OwnedChartPart ?? throw new InvalidOperationException("The chart has no native drawing part.")).ResetChartSpace();
                return;
            }
            SetNewChartSpace(ChartPart ?? throw new InvalidOperationException("The chart has no native drawing part."));
        }

        /// <summary>Adds an embedded workbook package to the chart part and returns its relationship id.</summary>
        private string AddEmbeddedWorkbook() {
            if (DrawingNode.Tree != null) {
                return (OwnedChartPart ?? throw new InvalidOperationException("The chart has no native drawing part."))
                    .AddEmbeddedPackage(OfficeOpenXmlChartWriter.SharedWorkbookContentType, ".xlsx");
            }
            ChartPart part = ChartPart ?? throw new InvalidOperationException("The chart has no native drawing part.");
            return part.GetIdOfPart(part.AddEmbeddedPackagePart(OfficeOpenXmlChartWriter.SharedWorkbookContentType));
        }

        /// <summary>Replaces the bytes of the embedded package <paramref name="relationshipId"/> names.</summary>
        private void WriteEmbeddedPackage(string relationshipId, byte[] data) {
            if (DrawingNode.Tree != null) {
                (OwnedChartPart ?? throw new InvalidOperationException("The chart has no native drawing part."))
                    .WriteEmbeddedPackage(relationshipId, data);
                return;
            }
            var package = (EmbeddedPackagePart)(ChartPart ?? throw new InvalidOperationException("The chart has no native drawing part."))
                .GetPartById(relationshipId);
            using var stream = new MemoryStream(data, writable: false);
            package.FeedData(stream);
        }

        /// <summary>
        /// Raises the shared axis id seed above every axis id in the document's charts, so charts added later don't reuse
        /// one. Axis ids in extension markup are not chart axes and are skipped.
        /// </summary>
        internal static void InitializeAxisIdSeed(WordprocessingDocument document) =>
            RaiseAxisIdSeedAbove((document.MainDocumentPart?.ChartParts ?? Enumerable.Empty<ChartPart>())
                .Select(part => OfficeXmlNode.FromSdk(part.ChartSpace)));

        /// <summary>Raises the axis id seed above the charts of a document read without the SDK, once per document.</summary>
        private static void SeedOwnedAxisIds(WordDocument document) {
            if (document._ownedAxisIdsSeeded) return;
            document._ownedAxisIdsSeeded = true;
            WordPartView? main = WordPackageView.For(document).Main;
            if (main == null) return;
            RaiseAxisIdSeedAbove(main.Parts(WordOwnedChartPart.ChartRelationshipType)
                .Select(part => part.RootNamed(NsC, "chartSpace")));
        }

        private static void RaiseAxisIdSeedAbove(IEnumerable<OfficeXmlNode> chartSpaces) {
            uint max = (uint)System.Threading.Volatile.Read(ref _axisIdSeed);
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
            RaiseAxisIdSeed(max);
        }
    }
}
