using AngleSharp.Dom;
using System.Globalization;
using System.Runtime.CompilerServices;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        // Elements whose id is a Word bookmark name, and links whose target is a Word bookmark. The converter's own
        // ids (notes, comments, headings) and its links to them are not in these tables.
        private static readonly ConditionalWeakTable<IElement, object> BookmarkElements = new();
        private static readonly ConditionalWeakTable<IElement, object> BookmarkLinks = new();
        private static readonly object BookmarkMarker = new();

        private static void MarkBookmarkElement(IElement element) => BookmarkElements.GetValue(element, _ => BookmarkMarker);

        private static void MarkBookmarkLink(IElement link) => BookmarkLinks.GetValue(link, _ => BookmarkMarker);

        private static bool IsBookmarkElement(IElement element) => BookmarkElements.TryGetValue(element, out _);

        /// <summary>
        /// Settles the ids that Word bookmarks gave the page. Word's hidden bookmarks (named with a leading underscore,
        /// such as <c>_GoBack</c> or an unused <c>_Toc</c>) are dropped unless a link or field targets them. A bookmark
        /// whose name another element already uses as its id is renamed, its Word name kept in
        /// <c>data-word-bookmark</c>, and the links to the bookmark follow it.
        /// </summary>
        private static void ResolveBookmarkIds(IDocument htmlDoc, WordDocument document) {
            IElement? root = htmlDoc.DocumentElement;
            if (root == null) return;
            IElement[] bookmarks = root.QuerySelectorAll("[id]").Where(IsBookmarkElement).ToArray();
            if (bookmarks.Length == 0) return;

            IElement[] links = root.QuerySelectorAll("a[href^='#']").ToArray();
            var ids = new HashSet<string>(root.QuerySelectorAll("[id]").Select(_ => _.GetAttribute("id")!), StringComparer.Ordinal);
            var linked = new HashSet<string>(links.Select(_ => ResolveFragmentTarget(_.GetAttribute("href")!.Substring(1), ids)), StringComparer.Ordinal);
            HashSet<string>? fieldTargets = null;
            foreach (IElement bookmark in bookmarks) {
                string id = bookmark.GetAttribute("id")!;
                if (!id.StartsWith("_", StringComparison.Ordinal) || linked.Contains(id)) continue;
                fieldTargets ??= CollectFieldBookmarkTargets(document);
                if (!fieldTargets.Contains(id)) ClearBookmarkId(bookmark);
            }

            var used = new HashSet<string>(StringComparer.Ordinal);
            var owners = new Dictionary<string, List<IElement>>(StringComparer.Ordinal);
            foreach (IElement element in root.QuerySelectorAll("[id]")) {
                string id = element.GetAttribute("id")!;
                used.Add(id);
                if (!owners.TryGetValue(id, out List<IElement>? list)) owners[id] = list = new List<IElement>();
                list.Add(element);
            }
            // The id each bookmark link reaches, settled before any bookmark is renamed.
            var bookmarkLinkTargets = links.Where(link => BookmarkLinks.TryGetValue(link, out _))
                .Select(link => (Link: link, Target: ResolveFragmentTarget(link.GetAttribute("href")!.Substring(1), used)))
                .ToArray();

            foreach (KeyValuePair<string, List<IElement>> owner in owners) {
                if (owner.Value.Count < 2) continue;
                List<IElement> clashing = owner.Value.Where(IsBookmarkElement).ToList();
                if (clashing.Count == 0) continue;
                bool sharedWithConverter = clashing.Count < owner.Value.Count;
                // The same bookmark written twice keeps one element; a converter id keeps its name. Of nested elements,
                // such as a figure and its content paragraph, the innermost keeps it, as HTML import reads it there.
                IElement keeper = clashing.First(element => !clashing.Any(other => other != element && element.Contains(other)));
                foreach (IElement repeat in clashing) {
                    if (repeat != keeper) ClearBookmarkId(repeat);
                }
                if (!sharedWithConverter) continue;

                string renamed;
                int suffix = 1;
                do {
                    renamed = owner.Key + "-bookmark" + (suffix == 1 ? string.Empty : suffix.ToString(CultureInfo.InvariantCulture));
                    suffix++;
                } while (!used.Add(renamed));
                SetOutputAttribute(htmlDoc, keeper, "id", renamed, "Bookmark:id");
                SetOutputAttribute(htmlDoc, keeper, HtmlWordRoundTripMarkers.BookmarkNameAttribute, owner.Key, "Bookmark:name");
                foreach ((IElement link, string target) in bookmarkLinkTargets) {
                    if (target == owner.Key) SetOutputAttribute(htmlDoc, link, "href", "#" + renamed, "Bookmark:href");
                }
            }
        }

        /// <summary>
        /// The id a same-page link reaches, as a browser resolves it: the fragment as written when an element has
        /// that id, otherwise the percent-decoded fragment.
        /// </summary>
        private static string ResolveFragmentTarget(string fragment, HashSet<string> ids) =>
            fragment.IndexOf('%') < 0 || ids.Contains(fragment) ? fragment : Uri.UnescapeDataString(fragment);

        /// <summary>Removes a bookmark's id, and the empty anchor that only carried it.</summary>
        private static void ClearBookmarkId(IElement element) {
            if (element.LocalName == "span" && element.Attributes.Length == 1 && element.ChildNodes.Length == 0) {
                element.Remove();
            } else {
                element.RemoveAttribute("id");
            }
        }

        /// <summary>
        /// Every bookmark name a field instruction mentions (REF, PAGEREF, NOTEREF, HYPERLINK \l and others), in the
        /// body, headers, footers, notes and comments. A complex field's instruction is read whole, as Word may split
        /// it across several <c>w:instrText</c> runs.
        /// </summary>
        private static HashSet<string> CollectFieldBookmarkTargets(WordDocument document) {
            var targets = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode story in document.EnumerateBookmarkStoryRoots()) {
                if (story.IsNone) continue;
                // One instruction per open complex field; nested fields collect their own.
                var instructions = new Stack<System.Text.StringBuilder>();
                foreach (OfficeXmlNode element in story.DescendantElements()) {
                    if (element.IsW("fldSimple")) {
                        AddInstructionTargets(targets, element.WAttr("instr"));
                    } else if (element.IsW("fldChar")) {
                        string? type = element.WAttr("fldCharType");
                        if (type == "begin") {
                            instructions.Push(new System.Text.StringBuilder());
                        } else if (type == "end" && instructions.Count > 0) {
                            AddInstructionTargets(targets, instructions.Pop().ToString());
                        }
                    } else if (element.IsW("instrText")) {
                        if (instructions.Count > 0) instructions.Peek().Append(element.InnerText);
                        else AddInstructionTargets(targets, element.InnerText);
                    }
                }
                // A field left open at the end of its story still names its targets.
                while (instructions.Count > 0) AddInstructionTargets(targets, instructions.Pop().ToString());
            }
            return targets;
        }

        private static void AddInstructionTargets(HashSet<string> targets, string? instruction) {
            if (string.IsNullOrEmpty(instruction)) return;
            // A switch may follow its argument without a space, as in "REF _Ref1\* MERGEFORMAT".
            foreach (string token in instruction!.Split(new[] { ' ', '\t', '"', '\\' }, StringSplitOptions.RemoveEmptyEntries)) {
                targets.Add(token);
            }
        }

        private void AppendAdditionalBookmarkAnchors(IElement parent, WordParagraph paragraph, WordHtmlExportOptions options) {
            var emitted = new HashSet<string>(StringComparer.Ordinal);
            for (IElement? container = parent; container != null; container = container.ParentElement) {
                string? primary = container.GetAttribute("id");
                if (primary != null) emitted.Add(primary);
            }
            foreach (OfficeXmlNode bookmark in paragraph.Node().ModelDescendants("bookmarkStart")) {
                string? name = bookmark.WAttr("name");
                if (string.IsNullOrWhiteSpace(name) || !emitted.Add(name!)) continue;
                string[] parts = name!.Split(new[] { ':' }, 2);
                if (parts.Length == 2 && IsStructuralTag(parts[0])) continue;
                IElement anchor = CreateOutputElement(parent.Owner!, "span");
                SetOutputAttribute(anchor, "id", name, "Bookmark:id");
                MarkBookmarkElement(anchor);
                parent.AppendChild(anchor);
                AddExportDiagnostic(options, "bookmark-position-projected",
                    "An additional or nested Word bookmark targets its containing HTML paragraph; its text remains in the static projection.",
                    OfficeConversionLossKind.Approximation);
            }
        }

        private void ApplyBookmarkId(IElement element, WordParagraph paragraph) {
            if (!TryGetHtmlBookmarkName(paragraph, out var name)) {
                return;
            }

            SetOutputAttribute(element, "id", name, "Bookmark:id");
            MarkBookmarkElement(element);
        }

        private bool TryGetHtmlBookmarkName(WordParagraph paragraph, out string name) {
            name = string.Empty;
            if (!paragraph.IsBookmark || paragraph.Bookmark == null) {
                return false;
            }

            name = paragraph.Bookmark.Name ?? string.Empty;
            if (string.IsNullOrWhiteSpace(name)) {
                return false;
            }

            var parts = name.Split(new[] { ':' }, 2);
            if (parts.Length == 2 && IsStructuralTag(parts[0])) {
                return false;
            }

            return true;
        }
    }
}
