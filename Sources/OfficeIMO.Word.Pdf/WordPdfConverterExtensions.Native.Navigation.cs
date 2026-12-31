using System.Text.RegularExpressions;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private sealed partial class NativeStyleReferences {
        private readonly List<(OfficeXmlNode Paragraph, string Title, int Level, int Mark)> _outline = new();

        /// <summary>The outline entries and link targets that stand where their text is laid out, whatever story it is in.</summary>
        internal PdfCore.PdfPageMarkNavigation Navigation { get; } = new();

        // By whether the bookmark is in a header or footer.
        private readonly Dictionary<string, bool> _linkTargets = new(StringComparer.Ordinal);

        /// <summary>
        /// The names of the bookmarks that become link targets this way. PDF/UA-2 takes only targets inside tagged content, which headers
        /// and footers are not.
        /// </summary>
        internal IEnumerable<string> GetLinkTargets(WordPdfExportOptions? options) =>
            _linkTargets.Where(target => !target.Value || options?.PdfOptions.ComplianceProfile != PdfCore.PdfComplianceProfile.PdfUa2).Select(target => target.Key);

        private void ReadNavigation(WordDocument document, CancellationToken cancellationToken) {
            ReadLinkTargets(document, cancellationToken);
            foreach (OfficeXmlNode paragraph in document.BodyNode().ModelDescendants("p")) {
                cancellationToken.ThrowIfCancellationRequested();
                // Word lists the headings of table cells in a table of contents, but gives them no PDF bookmark.
                if (paragraph.Ancestor(WordXml.W, "tc").Exists) continue;
                WordParagraph view = document.ParagraphView(paragraph);
                if (GetNativeOutlineLevel(view) is not (> 0 and int level)) continue;
                List<RunPiece> pieces = ReadRuns(document, paragraph);
                string title = Regex.Replace(AppendNativeTextWithEquation(string.Concat(pieces.Select(piece => piece.Text)), view), "\\s+", " ").Trim();
                if (title.Length == 0) continue;
                int mark = AddNavigationMark();
                foreach (RunPiece piece in pieces.Where(piece => !piece.IsBreak)) AddMark(piece.Run, GetMark(mark));
                _outline.Add((paragraph, title, level, 2 * mark));
            }
        }

        // The flow places the bookmarks of its own paragraphs. The others need a mark when a link asks for them.
        private void ReadLinkTargets(WordDocument document, CancellationToken cancellationToken) {
            List<OfficeXmlNode> roots = GetNativeLinkRoots(document);
            var wanted = new HashSet<string>(roots.SelectMany(root => root.ModelDescendants("hyperlink")).Select(link => link.WAttr("anchor"))
                .OfType<string>().Where(name => !string.IsNullOrWhiteSpace(name)), StringComparer.Ordinal);
            if (wanted.Count == 0) return;
            var shownStories = new HashSet<OfficeXmlNode>(document.Sections.SelectMany(EnumerateNativeActiveRunningStories).Select(story => story.Node()));
            foreach (OfficeXmlNode root in roots) {
                bool running = root.IsW("hdr") || root.IsW("ftr");
                if (running && !shownStories.Contains(root)) continue;
                foreach (OfficeXmlNode bookmark in root.ModelDescendants("bookmarkStart")) {
                    cancellationToken.ThrowIfCancellationRequested();
                    // Word keeps the first bookmark of a name.
                    if (bookmark.WAttr("name") is not { } name || !wanted.Remove(name)) continue;
                    if (!running && bookmark.Parent.IsW("p") &&
                        !bookmark.Ancestors().Any(ancestor => ancestor.IsW("tc") || ancestor.IsW("txbxContent"))) continue;
                    Navigation.AddDestination(2 * GetBookmarkMark(document, bookmark, cancellationToken), name);
                    _linkTargets.Add(name, running);
                }
            }
        }

        private int AddNavigationMark() {
            _texts.Add((string.Empty, Array.Empty<TextPart>(), _texts.Count));
            return _texts.Count - 1;
        }

        /// <summary>Fills the outline. The entry of a numbered heading starts with its number.</summary>
        internal void CompleteNavigation(WordDocument document, IReadOnlyDictionary<WordParagraph, WordDocumentTraversal.ResolvedListMarker> markers,
            WordPdfExportOptions? options) {
            foreach ((OfficeXmlNode paragraph, string title, int level, int mark) in _outline) {
                bool numbered = markers.TryGetValue(document.ParagraphView(paragraph), out WordDocumentTraversal.ResolvedListMarker marker) &&
                    marker.Info.Ordered && !string.IsNullOrWhiteSpace(marker.Marker);
                Navigation.AddOutlineEntry(mark, numbered ? marker.Marker.Trim() + " " + title : title, level);
            }
            if (options != null) Navigation.MissingDestination = name => AddNativeExportWarning(options, "native-bookmark-target-unprojected", "hyperlink",
                GetNativeUnprojectedTargetMessage(name));
        }
    }

    /// <summary>The stories that can hold links and their targets.</summary>
    private static List<OfficeXmlNode> GetNativeLinkRoots(WordDocument document) {
        var roots = new List<OfficeXmlNode>();
        if (document.DocumentNode().Exists) roots.Add(document.DocumentNode());
        roots.AddRange(document.HeaderFooterRootNodes());
        if (document.FootnotesNode().Exists) roots.Add(document.FootnotesNode());
        if (document.EndnotesNode().Exists) roots.Add(document.EndnotesNode());
        return roots;
    }

    private static string GetNativeUnprojectedTargetMessage(string name) => "Internal link target '" + name +
        "' exists in the Word document but its source story or bookmark position is not projected as a PDF destination. The visible link text is retained without navigation.";

    /// <summary>
    /// The outline level of a paragraph from 1 to 9, or 0 for body text. A built-in heading keeps its level whatever the paragraph sets.
    /// Otherwise the paragraph's own level counts first, then the nearest one of its style and the styles that is based on.
    /// </summary>
    private static int GetNativeOutlineLevel(WordParagraph paragraph) {
        if (GetHeadingLevel(paragraph) is > 0 and int heading) return heading;
        int? level = WordXml.ParseInt32(paragraph.ParagraphPropertiesNode().WChild("outlineLvl").WVal());
        IReadOnlyList<OfficeXmlNode> chain = GetNativeParagraphStyleChain(paragraph._document, WordRunFormatting.GetParagraphStyleId(paragraph));
        for (int index = chain.Count - 1; index >= 0; index--) {
            // The identifiers of built-in styles are localized, their names are not.
            bool own = index == chain.Count - 1;
            if ((own || level == null) && ReadBuiltInLevel(chain[index]) is { } builtIn) return builtIn;
            level ??= WordXml.ParseInt32(chain[index].WChild("pPr").WChild("outlineLvl").WVal());
        }
        return level is >= 0 and <= 8 ? level.Value + 1 : 0;

        static int? ReadBuiltInLevel(OfficeXmlNode style) =>
            style.WChild("name").WVal() is { Length: 9 } name && name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) && name[8] is >= '1' and <= '9'
                ? name[8] - '0' : null;
    }
}
