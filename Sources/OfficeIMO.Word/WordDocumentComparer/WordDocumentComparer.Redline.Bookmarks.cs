using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Bookmarks inside deleted or moved-from source content. Word keeps them, so fields and links in the redline that
    // point at deleted text (a deleted table of contents, a cross-reference) still find their target and keep their
    // stored results instead of showing an error when Word updates them.
    public static partial class WordDocumentComparer {
        private static readonly ConditionalWeakTable<OfficeXmlTree, CarriedBookmarks> CarriedBookmarkState = new();

        /// <summary>
        /// Keeps a source bookmark marker copied into a deleted copy, under a new id, unless the target part already
        /// defines a bookmark of that name. Returns false when the marker is to be dropped.
        /// </summary>
        private static bool CarryDeletedBookmark(OfficeXmlNode marker, WordPartView? sourcePart, WordPartView? targetPart) {
            if (sourcePart == null || targetPart == null || targetPart.Root.Tree is not { } tree ||
                marker.Attribute(W, "id") is not { Length: > 0 } sourceId) {
                return false;
            }

            CarriedBookmarks state = CarriedBookmarkState.GetValue(tree, _ => new CarriedBookmarks(targetPart.Root));
            string key = sourcePart.PartName + "\u001f" + sourceId;
            if (!state.Ids.TryGetValue(key, out string? id)) {
                // Findings don't come in document order, so an end can arrive before its start: its name is the start's.
                string? name = marker.Is(W, "bookmarkStart") ? marker.Attribute(W, "name") : SourceBookmarkName(sourcePart, sourceId);
                id = name != null && state.Names.Add(name) ? (state.NextId++).ToString(System.Globalization.CultureInfo.InvariantCulture) : null;
                state.Ids[key] = id;
                if (id != null) state.Carried[id] = (sourcePart, sourceId, name!);
            }

            if (id == null) return false;
            marker.SetAttribute(W, "id", id);
            return true;
        }

        // A bookmark inside an inserted shape would disappear on rejection. Let
        // the restored paragraph write its markers once, using the existing id.
        private static void ReleaseBoxBookmarks(OfficeXmlNode source, OfficeXmlNode boxParagraph) {
            if (!source.Child(W, "bookmarkStart").Exists || !boxParagraph.Child(W, "bookmarkStart").Exists ||
                WordPackageView.OwnedPartContaining(source) is not { } sourcePart ||
                WordPackageView.OwnedPartContaining(boxParagraph) is not { } targetPart ||
                targetPart.Root.Tree is not { } tree) return;

            var state = CarriedBookmarkState.GetValue(tree, _ => new CarriedBookmarks(targetPart.Root));
            foreach (var start in boxParagraph.Children(W, "bookmarkStart").ToList()) {
                if (start.Attribute(W, "name") is not { } name || start.Attribute(W, "id") is not { } id) continue;
                var original = ChildrenW(source, "bookmarkStart").FirstOrDefault(marker => marker.Attribute(W, "name") == name);
                var end = ChildrenW(boxParagraph, "bookmarkEnd").FirstOrDefault(marker => marker.Attribute(W, "id") == id);
                if (!end.Exists || original.Attribute(W, "id") is not { } sourceId) continue;
                state.Ids[sourcePart.PartName + "\u001f" + sourceId] = id;
                state.Carried[id] = (sourcePart, sourceId, name);
                start.RemoveKeepingLeadingMarkup();
                end.RemoveKeepingLeadingMarkup();
            }
        }

        private static string? SourceBookmarkName(WordPartView sourcePart, string sourceId) =>
            sourcePart.Root.DescendantElements(excludeUnknownContent: false)
                .FirstOrDefault(element => element.Is(W, "bookmarkStart") && element.Attribute(W, "id") == sourceId)
                .Attribute(W, "name");

        /// <summary>
        /// Copies the bookmark markers of a source paragraph rewritten by the word diff into the target paragraph: starts
        /// before its content, ends after it. Bookmarks the target part already defines are left out.
        /// </summary>
        private static void CarryParagraphBookmarks(OfficeXmlNode sourceParagraph, OfficeXmlNode targetParagraph) {
            if (sourceParagraph.Tree is not { } sourceTree || ReferenceEquals(sourceTree, targetParagraph.Tree)) return;
            List<OfficeXmlNode> markers = sourceParagraph.Children().ToList()
                .Where(child => child.Is(W, "bookmarkStart") || child.Is(W, "bookmarkEnd")).ToList();
            if (markers.Count == 0) return;

            WordPartView? sourcePart = WordPackageView.OwnedPartContaining(sourceParagraph);
            WordPartView? targetPart = WordPackageView.OwnedPartContaining(targetParagraph);
            OfficeXmlNode firstContent = targetParagraph.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr"));
            foreach (OfficeXmlNode marker in markers) {
                OfficeXmlNode copy = ImportWordDiffElement(targetParagraph, marker);
                if (!CarryDeletedBookmark(copy, sourcePart, targetPart)) continue;
                if (copy.Is(W, "bookmarkStart")) targetParagraph.InsertBefore(copy, firstContent);
                else targetParagraph.Append(copy);
            }
        }

        /// <summary>
        /// Completes carried bookmarks whose other half sits in a source paragraph the redline kept as it was, at the start
        /// or end of the paragraph it was matched with, then removes the markers whose other half has no place.
        /// </summary>
        private static void RemoveUnpairedCarriedBookmarks(WordPartView? part, Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph) {
            if (part == null || part.Root.IsNone || part.Root.Tree is not { } tree ||
                !CarriedBookmarkState.TryGetValue(tree, out CarriedBookmarks? state)) {
                return;
            }

            CarriedBookmarkState.Remove(tree);
            var starts = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
            var ends = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
            foreach (OfficeXmlNode marker in part.Root.DescendantElements(excludeUnknownContent: false).ToList()) {
                if (marker.NamespaceId != W || marker.LocalName is not ("bookmarkStart" or "bookmarkEnd") ||
                    marker.Attribute(W, "id") is not { } id || !state.Carried.ContainsKey(id)) {
                    continue;
                }
                (marker.LocalName == "bookmarkStart" ? starts : ends)[id] = marker;
            }

            foreach (KeyValuePair<string, OfficeXmlNode> start in starts) {
                if (!ends.ContainsKey(start.Key) && !PlaceMissingHalf(start.Key, "bookmarkEnd")) start.Value.Remove();
            }
            foreach (KeyValuePair<string, OfficeXmlNode> end in ends) {
                if (!starts.ContainsKey(end.Key) && !PlaceMissingHalf(end.Key, "bookmarkStart")) end.Value.Remove();
            }

            bool PlaceMissingHalf(string id, string kind) {
                (WordPartView sourcePart, string sourceId, string name) = state.Carried[id];
                OfficeXmlNode sourceMarker = sourcePart.Root.DescendantElements(excludeUnknownContent: false)
                    .FirstOrDefault(element => element.Is(W, kind) && element.Attribute(W, "id") == sourceId);
                OfficeXmlNode sourceParagraph = sourceMarker.Parent;
                if (!sourceParagraph.Is(W, "p")) return false;
                OfficeXmlNode targetParagraph = targetForSourceParagraph(sourceParagraph);
                if (!targetParagraph.Is(W, "p") || !targetParagraph.IsInside(part.Root)) return false;
                OfficeXmlNode marker = targetParagraph.CreateElement(W, kind);
                marker.SetAttribute(W, "id", id);
                if (kind == "bookmarkStart") {
                    marker.SetAttribute(W, "name", name);
                    targetParagraph.InsertBefore(marker, targetParagraph.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr")));
                } else {
                    targetParagraph.Append(marker);
                }
                return true;
            }
        }

        private sealed class CarriedBookmarks {
            internal CarriedBookmarks(OfficeXmlNode root) {
                int maxId = -1;
                foreach (OfficeXmlNode marker in root.DescendantElements(excludeUnknownContent: false)) {
                    if (marker.NamespaceId != W || marker.LocalName is not ("bookmarkStart" or "bookmarkEnd")) continue;
                    if (marker.LocalName == "bookmarkStart" && marker.Attribute(W, "name") is { } name) Names.Add(name);
                    if (int.TryParse(marker.Attribute(W, "id"), System.Globalization.NumberStyles.Integer,
                            System.Globalization.CultureInfo.InvariantCulture, out int id) && id > maxId) {
                        maxId = id;
                    }
                }
                NextId = maxId + 1;
            }

            internal HashSet<string> Names { get; } = new(StringComparer.Ordinal);
            internal Dictionary<string, string?> Ids { get; } = new(StringComparer.Ordinal);
            // The carried ids, with the source bookmark each stands for.
            internal Dictionary<string, (WordPartView SourcePart, string SourceId, string Name)> Carried { get; } = new(StringComparer.Ordinal);
            internal int NextId { get; set; }
        }
    }
}
