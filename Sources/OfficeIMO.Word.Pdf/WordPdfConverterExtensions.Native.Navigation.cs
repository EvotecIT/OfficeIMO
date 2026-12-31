using System.Text.RegularExpressions;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private sealed partial class NativeStyleReferences {
        private readonly List<(OfficeXmlNode Paragraph, int Level)> _outline = new();
        // The text of the paragraphs that the outline and the generated tables of contents list, and the mark where it stands. Word
        // leaves deleted text out of a table of contents, also when it shows the changes.
        private readonly Dictionary<OfficeXmlNode, (string Title, string KeptTitle, int Mark)> _listed = new();
        // By the content control of the table of contents.
        private readonly Dictionary<OfficeXmlNode, IReadOnlyList<WordTableOfContents.ListedParagraph>> _contents = new();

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
            foreach (OfficeXmlNode control in document.BodyNode().ModelDescendants("sdt")) {
                cancellationToken.ThrowIfCancellationRequested();
                if (WordTableOfContents.WrapGalleryControl(document, control) is { } contents && !ShowsNativeStoredEntries(contents))
                    _contents[control] = contents.ReadListedParagraphs().Where(listed => listed.Field.IsNone || !IsInsideNativeRemovedRevision(listed.Field)).ToArray();
            }
            var inContents = new HashSet<OfficeXmlNode>(_contents.Values.SelectMany(listed => listed).Select(listed => listed.Paragraph));
            foreach (OfficeXmlNode paragraph in document.BodyNode().ModelDescendants("p")) {
                cancellationToken.ThrowIfCancellationRequested();
                WordParagraph view = document.ParagraphView(paragraph);
                // Word lists the headings of table cells in a table of contents, but gives them no PDF bookmark.
                int level = paragraph.Ancestor(WordXml.W, "tc").Exists ? 0 : GetNativeOutlineLevel(view);
                if (level == 0 && !inContents.Contains(paragraph)) continue;
                List<RunPiece> pieces = ReadRuns(document, paragraph);
                string title = ReadTitle(pieces);
                List<RunPiece> kept = pieces.Where(piece => !IsInsideNativeRemovedRevision(piece.Run)).ToList();
                string keptTitle = kept.Count == pieces.Count ? title : kept.Any(piece => !piece.IsBreak) ? ReadTitle(kept) : string.Empty;
                int mark = AddNavigationMark();
                foreach (RunPiece piece in pieces.Where(piece => !piece.IsBreak)) AddMark(piece.Run, GetMark(mark));
                if (pieces.All(piece => piece.IsBreak)) AddMark(paragraph, GetMark(mark));
                _listed[paragraph] = (title, keptTitle, 2 * mark);
                if (level > 0 && title.Length > 0) _outline.Add((paragraph, level));

                string ReadTitle(List<RunPiece> parts) =>
                    Regex.Replace(AppendNativeTextWithEquation(string.Concat(parts.Select(piece => piece.FieldState ?? piece.Text)), view), "\\s+", " ").Trim();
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
            foreach ((OfficeXmlNode paragraph, int level) in _outline)
                Navigation.AddOutlineEntry(_listed[paragraph].Mark, GetTitle(document, paragraph, markers), level);
            if (options != null) Navigation.MissingDestination = name => AddNativeExportWarning(options, "native-bookmark-target-unprojected", "hyperlink",
                GetNativeUnprojectedTargetMessage(name));
        }

        private string GetTitle(WordDocument document, OfficeXmlNode paragraph, IReadOnlyDictionary<WordParagraph, WordDocumentTraversal.ResolvedListMarker> markers) =>
            GetNumber(document, paragraph, markers, out _) is { } number ? number + " " + _listed[paragraph].Title : _listed[paragraph].Title;

        // Null for a heading without a number or without text of its own.
        private string? GetNumber(WordDocument document, OfficeXmlNode paragraph, IReadOnlyDictionary<WordParagraph, WordDocumentTraversal.ResolvedListMarker> markers,
            out bool hasTab) {
            hasTab = false;
            if (_listed[paragraph].Title.Length == 0 || !markers.TryGetValue(document.ParagraphView(paragraph), out WordDocumentTraversal.ResolvedListMarker marker) ||
                !marker.Info.Ordered || string.IsNullOrWhiteSpace(marker.Marker)) return null;
            hasTab = marker.Info.LevelSuffix is not (WordListLevelSuffix.Space or WordListLevelSuffix.Nothing);
            return marker.Marker.Trim();
        }

        /// <summary>
        /// The entries of each table of contents that shows no stored ones, by its content control. A heading that the flow places
        /// has a target there; the others get one at their mark.
        /// </summary>
        internal Dictionary<OfficeXmlNode, IReadOnlyList<NativeTableOfContentsEntry>> GetContentsEntries(WordDocument document,
            IReadOnlyDictionary<WordParagraph, WordDocumentTraversal.ResolvedListMarker> markers, IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations,
            IEnumerable<string> bookmarkNames) {
            var result = new Dictionary<OfficeXmlNode, IReadOnlyList<NativeTableOfContentsEntry>>();
            var used = new HashSet<string>(headingDestinations.Values.Concat(bookmarkNames), StringComparer.Ordinal);
            var suffixes = new Dictionary<string, int>(StringComparer.Ordinal);
            var marked = new Dictionary<OfficeXmlNode, string>();
            foreach (KeyValuePair<OfficeXmlNode, IReadOnlyList<WordTableOfContents.ListedParagraph>> contents in _contents) {
                var entries = new List<NativeTableOfContentsEntry>();
                foreach (WordTableOfContents.ListedParagraph listed in contents.Value) {
                    if (!_listed.TryGetValue(listed.Paragraph, out (string Title, string KeptTitle, int Mark) target)) continue;
                    string text = listed.FieldText ?? target.KeptTitle;
                    if (string.IsNullOrWhiteSpace(text)) continue;
                    string? number = null;
                    if (listed.FieldText == null && GetNumber(document, listed.Paragraph, markers, out bool hasTab) is { } own) {
                        text = own + " " + text;
                        if (hasTab) number = own;
                    }
                    // The flow does not place a heading whose text is all hidden, which can still hold a TC field.
                    string? destination = null;
                    if ((target.Title.Length == 0 || !headingDestinations.TryGetValue(listed.Paragraph, out destination)) && !marked.TryGetValue(listed.Paragraph, out destination)) {
                        destination = CreateNativeHeadingDestinationName(target.Title.Length > 0 ? target.Title : text, used.Count + 1, used, suffixes);
                        used.Add(destination);
                        marked.Add(listed.Paragraph, destination);
                        Navigation.AddDestination(target.Mark, destination);
                    }
                    entries.Add(new NativeTableOfContentsEntry(text, listed.Level, destination!, number, listed.HidesPageNumber));
                }
                result.Add(contents.Key, entries);
            }
            return result;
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

    /// <summary>The outline level of a paragraph from 1 to 9, or 0 for body text.</summary>
    private static int GetNativeOutlineLevel(WordParagraph paragraph) => WordOutlineLevel.Get(paragraph.ParagraphPropertiesNode(),
        GetHeadingLevel(paragraph), GetNativeParagraphStyleChain(paragraph._document, WordRunFormatting.GetParagraphStyleId(paragraph)));
}
