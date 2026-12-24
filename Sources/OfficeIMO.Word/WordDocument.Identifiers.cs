using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        // Identifier counters are seeded by one scan and advanced on each allocation, so adding items one at a time
        // stays linear. Paths that can bring in identifiers from outside (merging, templates, legacy import, saving)
        // drop the counters, and the next allocation scans again.
        private int? _lastBookmarkId;
        internal WordCommentIdentityState? CommentIdentities { get; set; }
        internal WordDocumentMerge.DestinationIdentifiers? MergeIdentifiers { get; set; }

        /// <summary>Reserves an unused bookmark identifier across the document stories.</summary>
        internal int GetNextBookmarkId() {
            if (_lastBookmarkId is not int last) {
                last = 0;
                foreach (OfficeXmlNode root in EnumerateBookmarkStoryRoots()) {
                    // Reserve IDs in unprojected markup as well as in the active document model.
                    foreach (OfficeXmlNode element in root.DescendantElements()) {
                        if (element.NamespaceId != WordXml.W || element.LocalName is not ("bookmarkStart" or "bookmarkEnd")) continue;
                        if (int.TryParse(element.WAttr("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) && id > last)
                            last = id;
                    }
                }
            }
            if (last == int.MaxValue) throw new InvalidOperationException("The document has exhausted the available bookmark identifier range.");
            _lastBookmarkId = ++last;
            return last;
        }

        internal IEnumerable<OfficeXmlNode> EnumerateBookmarkStoryRoots() {
            if (WordPackageView.For(this).Main is not { } main) yield break;
            yield return main.Root.Child(WordXml.W, "body");
            foreach (string relationship in new[] {
                WordPackageView.HeaderRelationshipType, WordPackageView.FooterRelationshipType,
                WordPackageView.FootnotesRelationshipType, WordPackageView.EndnotesRelationshipType,
                WordPackageView.CommentsRelationshipType
            }) {
                foreach (WordPartView part in main.Parts(relationship)) yield return part.Root;
            }
        }

        /// <summary>Records a bookmark identifier written without <see cref="GetNextBookmarkId"/>.</summary>
        internal void ObserveBookmarkId(int id) {
            if (_lastBookmarkId is int last && id > last) _lastBookmarkId = id;
        }

        /// <summary>Forgets cached bookmark, comment and drawing identifiers; the next allocation rescans the package.</summary>
        /// <param name="afterMerge">Whether a merge brought the content in: its drawings took their identifiers from
        /// <see cref="WordDrawingIdAllocator"/>, and <see cref="MergeIdentifiers"/> follows the stories by itself.</param>
        internal void InvalidateIdentifierState(bool afterMerge = false) {
            _lastBookmarkId = null;
            CommentIdentities = null;
            if (afterMerge) return;
            MergeIdentifiers = null;
            if (_ownedModel is { } model) WordDrawingIdAllocator.Invalidate(model);
        }
    }
}
