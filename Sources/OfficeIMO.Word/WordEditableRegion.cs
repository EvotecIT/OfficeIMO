using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// A part of the document that stays editable while the document is restricted to read-only or comments
    /// (<c>w:permStart</c> and <c>w:permEnd</c>). The region is open either to everyone or to one named editor.
    /// </summary>
    /// <remarks>Add a region with <see cref="WordRange.AddEditableRegion(string?)"/> and list them with <see cref="WordDocument.EditableRegions"/>.</remarks>
    public sealed class WordEditableRegion {
        private const int W = WordXml.W;
        internal const string Everyone = "everyone";
        private readonly WordDocument _document;
        private readonly OfficeXmlNode _start;

        internal WordEditableRegion(WordDocument document, OfficeXmlNode start) {
            _document = document;
            _start = document.TrackRetainedNode(start);
        }

        private OfficeXmlNode Start => _document.ReadRetainedNode(_start);

        /// <summary>Gets the region identifier that pairs its start and end markers.</summary>
        public string? Id => Start.WAttr("id");

        /// <summary>Gets the user allowed to edit the region, such as <c>DOMAIN\user</c> or an e-mail address.</summary>
        public string? Editor => Start.WAttr("ed");

        /// <summary>
        /// Gets the group allowed to edit the region as stored in the document, for example <c>everyone</c>, <c>editors</c> or <c>owners</c>.
        /// </summary>
        public string? EditorGroup => Start.WAttr("edGrp");

        /// <summary>Gets whether everyone can edit the region.</summary>
        public bool IsEditableByEveryone => string.Equals(EditorGroup, Everyone, StringComparison.Ordinal);

        /// <summary>Gets the visible text of the region. Paragraph breaks are returned as <c>\n</c>.</summary>
        public string Text => GetRange().Text;

        /// <summary>Returns the range the region covers.</summary>
        /// <returns>The region's range.</returns>
        public WordRange GetRange() {
            OfficeXmlNode start = Start;
            if (start.Parent.IsNone) throw new InvalidOperationException("The editable region was removed from the document.");
            return WordRange.FromBookmark(_document, start, FindEnd(start));
        }

        /// <summary>Removes the region markers. The text stays in the document.</summary>
        public void Remove() {
            if (_document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
            OfficeXmlNode start = Start;
            if (start.Parent.IsNone) return;
            OfficeXmlNode end = FindEnd(start);
            if (_document._ownedModel is { } model) {
                WordOwnedEdits.PrepareBodyEdit(model);
                model.MarkChanged();
            }
            if (end.Parent.Exists) end.RemoveKeepingLeadingMarkup();
            start.RemoveKeepingLeadingMarkup();
        }

        private static OfficeXmlNode FindEnd(OfficeXmlNode start) {
            string? id = start.WAttr("id");
            OfficeXmlNode root = start;
            while (root.Parent.Exists) root = root.Parent;
            foreach (OfficeXmlNode node in root.DescendantElements(excludeUnknownContent: true)) {
                if (node.Is(W, "permEnd") && node.IsModelElement() && node.WAttr("id") == id) return node;
            }
            return default;
        }

        internal static List<WordEditableRegion> Collect(WordDocument document, IEnumerable<OfficeXmlNode> roots) {
            var regions = new List<WordEditableRegion>();
            foreach (OfficeXmlNode root in roots) {
                if (root.IsNone) continue;
                foreach (OfficeXmlNode node in root.DescendantElements(excludeUnknownContent: true)) {
                    if (node.Is(W, "permStart") && node.IsModelElement()) regions.Add(new WordEditableRegion(document, node));
                }
            }
            return regions;
        }

        internal static string NextId(IEnumerable<OfficeXmlNode> roots) {
            long last = 0;
            foreach (OfficeXmlNode root in roots) {
                if (root.IsNone) continue;
                foreach (OfficeXmlNode node in root.DescendantElements()) {
                    if (node.NamespaceId != W || node.LocalName is not ("permStart" or "permEnd")) continue;
                    if (long.TryParse(node.WAttr("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long id) && id > last) last = id;
                }
            }
            return (last + 1).ToString(CultureInfo.InvariantCulture);
        }
    }
}
