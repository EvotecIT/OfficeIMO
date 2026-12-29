using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;

namespace OfficeIMO.Word {
    /// <summary>Represents a bookmark within a Word document.</summary>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed class WordBookmark : WordElement {
        private readonly WordDocument _document;
        private readonly OfficeXmlNode _paragraph;
        private readonly OfficeXmlNode _start;
        private WordParagraph? _authoringParagraph;

        /// <summary>Gets the paragraph containing the bookmark.</summary>
        public WordParagraph Paragraph => _authoringParagraph ?? WordParagraph.Wrap(_document, _document.ReadRetainedNode(_paragraph));

        private OfficeXmlNode Start => _document.ReadRetainedNode(_start);

        // A disposed document keeps its bookmarks readable, but an edit would change nothing it can save.
        private OfficeXmlNode EditStart => _document.IsDisposed ? throw new ObjectDisposedException(nameof(WordDocument)) : Start;

        private OfficeXmlNode FindEnd(OfficeXmlNode start) {
            if (start.IsNone) return default;
            string? id = start.WAttr("id");
            OfficeXmlNode local = FindIn(_document.ReadRetainedNode(_paragraph));
            if (local.Exists) return local;
            OfficeXmlNode root = start;
            while (root.Parent.Exists) root = root.Parent;
            return FindIn(root);

            OfficeXmlNode FindIn(OfficeXmlNode scope) {
                foreach (OfficeXmlNode node in scope.DescendantElements(excludeUnknownContent: true)) {
                    if (node.Is(WordXml.W, "bookmarkEnd") && node.IsModelElement() && node.WAttr("id") == id) return node;
                }
                return default;
            }
        }

        /// <summary>Gets or sets the bookmark name.</summary>
        public string? Name {
            get => Start.WAttr("name");
            set => EditStart.SetAttribute(WordXml.W, "name", value);
        }

        /// <summary>Gets or sets the bookmark identifier.</summary>
        public int Id {
            get => int.TryParse(Start.WAttr("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) ? id : 0;
            set {
                EditStart.SetAttribute(WordXml.W, "id", value.ToString(CultureInfo.InvariantCulture));
                _document.ObserveBookmarkId(value);
            }
        }

        /// <summary>
        /// Gets or sets the text the bookmark spans. Paragraph breaks are returned as <c>\n</c>.
        /// Setting the text replaces the bookmarked content and keeps the bookmark around the new text,
        /// so REF and cross-reference fields show it after their next update.
        /// </summary>
        /// <remarks>Setting the text follows <see cref="WordRange.Replace(string)"/>.</remarks>
        public string Text {
            get => GetRange().Text;
            set => GetRange().Replace(value ?? string.Empty);
        }

        /// <summary>Returns the range between the bookmark's start and end.</summary>
        /// <returns>The bookmarked range; empty when the bookmark marks a position rather than text.</returns>
        public WordRange GetRange() {
            OfficeXmlNode start = Start;
            if (start.Parent.IsNone) throw new InvalidOperationException("The bookmark was removed from the document.");
            return WordRange.FromBookmark(_document, start, FindEnd(start));
        }

        internal WordBookmark(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode bookmarkStart) {
            _document = document;
            _paragraph = document.TrackRetainedNode(paragraph);
            _start = document.TrackRetainedNode(bookmarkStart);
        }

        /// <summary>Removes the bookmark from the document.</summary>
        public void Remove() {
            OfficeXmlNode start = Start;
            OfficeXmlNode end = FindEnd(start);
            if (end.Parent.Exists) end.RemoveKeepingLeadingMarkup();
            if (start.Parent.Exists) start.RemoveKeepingLeadingMarkup();
        }

        /// <summary>
        /// Adds a bookmark around the content of the specified paragraph or run, so that references to the bookmark show its
        /// text. Without content the bookmark is empty and marks the position only.
        /// </summary>
        /// <param name="paragraph">Paragraph or run to bookmark.</param>
        /// <param name="bookmarkName">Name of the bookmark.</param>
        /// <returns>The created bookmark.</returns>
        public static WordBookmark AddBookmark(WordParagraph paragraph, string bookmarkName) => Add(paragraph, bookmarkName, aroundContent: true);

        /// <summary>Adds an empty bookmark after the paragraph's content or after the run, for converters that mark a position.</summary>
        internal static WordBookmark AddPosition(WordParagraph paragraph, string bookmarkName) => Add(paragraph, bookmarkName, aroundContent: false);

        private static WordBookmark Add(WordParagraph paragraph, string bookmarkName, bool aroundContent) {
            const int W = WordXml.W;
            WordDocument document = paragraph._document;
            string id = document.GetNextBookmarkId().ToString(CultureInfo.InvariantCulture);
            OfficeXmlNode container = paragraph.ParagraphNode;
            OfficeXmlNode run = paragraph.InlineRunNode;
            OfficeXmlNode start = container.CreateElement(W, "bookmarkStart");
            OfficeXmlNode end = container.CreateElement(W, "bookmarkEnd");
            start.SetAttribute(W, "name", bookmarkName);
            start.SetAttribute(W, "id", id);
            end.SetAttribute(W, "id", id);

            paragraph.MarkInlineEdit(container);
            if (run.Exists && !(aroundContent && !paragraph.StandsForRun)) {
                if (aroundContent && HasContent(run)) {
                    start = run.Parent.InsertBefore(start, run);
                    run.InsertAfterSelf(end);
                } else {
                    run.InsertAfterSelf(start).InsertAfterSelf(end);
                }
            } else {
                // The handle stands for the whole paragraph.
                OfficeXmlNode first = aroundContent && container.DescendantElements(excludeUnknownContent: true).Any(node => node.IsW("r") ? HasContent(node) : node.Is(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Math, "oMath"))
                    ? container.Elements().First(child => !child.IsW("pPr")) : default;
                if (first.Exists) start = container.InsertBefore(start, first);
                else WordParagraph.InsertBeforeTerminalExtension(container, start);
                WordParagraph.InsertBeforeTerminalExtension(container, end);
            }

            paragraph.RememberBookmark(start);
            return new WordBookmark(document, container, start) { _authoringParagraph = paragraph };
        }

        private static bool HasContent(OfficeXmlNode run) =>
            run.Elements().Any(child => !(child.IsW("rPr") || child.IsW("fldChar") || child.IsW("instrText")));

        internal static void Collect(IEnumerable<WordParagraph> paragraphs, List<WordBookmark> bookmarks) {
            var visited = new HashSet<OfficeXmlNode>();
            foreach (WordParagraph paragraph in paragraphs) {
                OfficeXmlNode block = paragraph.ParagraphNode;
                if (!visited.Add(block)) continue;
                foreach (OfficeXmlNode marker in block.DescendantElements(excludeUnknownContent: true)) {
                    if (marker.Is(WordXml.W, "bookmarkStart") && marker.IsModelElement())
                        bookmarks.Add(new WordBookmark(paragraph._document, block, marker));
                }
            }
        }
    }
}
