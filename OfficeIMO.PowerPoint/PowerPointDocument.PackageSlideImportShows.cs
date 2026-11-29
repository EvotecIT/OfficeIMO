using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private sealed record ImportedPackageShow(OfficeXmlNode Node, IReadOnlyList<PowerPointSlide> Slides);

    private sealed class PackageSlideImportShows {
        private const int p = OfficeXmlNamespaces.PresentationML;
        private const int a = OfficeXmlNamespaces.DrawingML;
        private const int r = OfficeXmlNamespaces.Relationships;
        private readonly Dictionary<uint, ImportedPackageShow?> _available = new();
        private readonly HashSet<uint> _selected = new();
        private readonly bool _includeLinkedSlides;
        private readonly OfficeXmlNode _sourceList;

        internal bool HasActions { get; private set; }

        internal PackageSlideImportShows(PowerPointPartRef presentation,
            IReadOnlyDictionary<string, PowerPointSlide> slides, bool includeLinkedSlides) {
            _includeLinkedSlides = includeLinkedSlides;
            _sourceList = presentation.Root.Child(p, "custShowLst");
            if (!includeLinkedSlides || _sourceList.IsNone) return;
            var relationships = presentation.RelatedPartsById(PowerPointPartRef.SlideRelationshipType)
                .ToDictionary(link => link.Key, link => link.Value.Name, StringComparer.Ordinal);
            foreach (OfficeXmlNode show in KnownCustomShowChildren(_sourceList, "custShow")) {
                if (show.UInt32Attribute("id") is not uint id) continue;
                if (_available.ContainsKey(id)) {
                    _available[id] = null;
                    continue;
                }
                var members = new List<PowerPointSlide>();
                OfficeXmlNode list = KnownCustomShowChild(show, "sldLst");
                foreach (OfficeXmlNode entry in KnownCustomShowChildren(list, "sld")) {
                    if (entry.Attribute(r, "id") is not { } relationship ||
                        !relationships.TryGetValue(relationship, out string? name) ||
                        !slides.TryGetValue(PartIdentity(name), out PowerPointSlide? slide)) {
                        members.Clear();
                        break;
                    }
                    members.Add(slide);
                }
                _available.Add(id, members.Count == 0 || string.IsNullOrEmpty(show.Attribute("name"))
                    ? null : new ImportedPackageShow(show, members));
            }
        }

        internal IEnumerable<PowerPointSlide> SelectDependencies(OfficeXmlNode root) {
            foreach (OfficeXmlNode action in ImportShowActions(root)) {
                HasActions = true;
                if (!_includeLinkedSlides || !TryParseCustomShowAction(action.Attribute("action"), out uint id, out _) ||
                    !_available.TryGetValue(id, out ImportedPackageShow? show) || show == null || !_selected.Add(id)) continue;
                foreach (PowerPointSlide slide in show.Slides) yield return slide;
            }
        }

        internal bool DiscardsRelatedSlide(OfficeXmlNode root, string relationshipId) {
            var removed = new HashSet<int>();
            foreach (OfficeXmlNode action in ImportShowActions(root)) {
                if (action.Attribute(r, "id") != relationshipId) continue;
                if (!TryParseCustomShowAction(action.Attribute("action"), out uint id, out _) ||
                    !_available.TryGetValue(id, out ImportedPackageShow? show) || show == null) {
                    removed.Add(action.Node);
                }
            }
            return removed.Count > 0 && !PowerPointPartRef.ReferencesRelationship(root, relationshipId, removed);
        }

        internal List<OfficeXmlTree> PlanShows(OfficeXmlNode target, IReadOnlyDictionary<string, string> importedSlides,
            Dictionary<uint, uint> mapped) {
            var copies = new List<OfficeXmlTree>();
            if (_selected.Count == 0) return copies;
            List<OfficeXmlNode> existing = KnownCustomShowChildren(target.Child(p, "custShowLst"), "custShow").ToList();
            var usedIds = new HashSet<uint>(existing.Select(node => node.UInt32Attribute("id")).OfType<uint>());
            var usedNames = new HashSet<string>(existing.Select(node => node.Attribute("name")).OfType<string>(),
                StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode original in KnownCustomShowChildren(_sourceList, "custShow")) {
                if (original.UInt32Attribute("id") is not uint sourceId || !_selected.Contains(sourceId)) continue;
                ImportedPackageShow show = _available[sourceId]!;
                byte[] bytes = original.OuterXmlPreservingMarkup();
                OfficeXmlTree clone = OfficeXmlTree.Parse(bytes, bytes.Length, target.Tree!.Namespaces);
                var root = new OfficeXmlNode(clone, clone.Root);
                uint id = AllocateCustomShowId(sourceId, usedIds);
                root.SetUInt32Attribute("id", id);
                root.SetAttribute("name", AllocateCustomShowName(original.Attribute("name")!, usedNames));
                int index = 0;
                foreach (OfficeXmlNode entry in KnownCustomShowChildren(KnownCustomShowChild(root, "sldLst"), "sld")) {
                    entry.SetAttribute(r, "id", importedSlides[PartIdentity(show.Slides[index++].PackagePartName!)]);
                }
                mapped.Add(sourceId, id);
                copies.Add(clone);
            }
            return copies;
        }

        internal static CopiedSlidePart RewriteActions(CopiedSlidePart part, OfficeXmlNamespaces.Table namespaces,
            IReadOnlyDictionary<uint, uint> mapped, string? notesOwner) {
            if (!IsOpenXmlDrawingPart(part.ContentType)) return part;
            OfficeXmlTree tree = OfficeXmlTree.Parse(part.Bytes, part.Bytes.Length, namespaces);
            var root = new OfficeXmlNode(tree, tree.Root);
            List<OfficeXmlNode> actions = ImportShowActions(root).ToList();
            if (actions.Count == 0) return part;
            var removedLinks = new HashSet<string>(StringComparer.Ordinal);
            var removedSounds = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode action in actions) {
                if (TryParseCustomShowAction(action.Attribute("action"), out uint sourceId, out string suffix) &&
                    mapped.TryGetValue(sourceId, out uint targetId)) {
                    action.SetAttribute("action", PowerPointCustomShowAction.Prefix + targetId.ToString(CultureInfo.InvariantCulture) + suffix);
                    continue;
                }
                if (action.Attribute(r, "id") is { Length: > 0 } relationship) removedLinks.Add(relationship);
                foreach (OfficeXmlNode sound in action.Children(a, "snd")) {
                    if (sound.Attribute(r, "embed") is { Length: > 0 } id) removedSounds.Add(id);
                }
                action.Remove();
            }

            RemoveDrawingIndentation(tree);
            return part with {
                Bytes = tree.WriteFragment(tree.Root),
                Relationships = part.Relationships.Where(link => {
                    bool actionLink = removedLinks.Contains(link.Id) &&
                        (link.External || link.Type == HyperlinkRelationshipType ||
                         link.Type == PowerPointPartRef.SlideRelationshipType && link.Target != notesOwner);
                    bool soundLink = removedSounds.Contains(link.Id) && IsMediaReferenceType(link.Type);
                    return !actionLink && !soundLink || PowerPointPartRef.ReferencesRelationship(root, link.Id);
                }).ToArray()
            };
        }
    }

    private static IEnumerable<OfficeXmlNode> ImportShowScopes(PowerPointPartRef slide, PowerPointPartRef layout, bool willCopyLayout) {
        var pending = new Queue<PowerPointPartRef>();
        var found = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
        pending.Enqueue(slide);
        if (willCopyLayout) pending.Enqueue(layout.RelatedPart(SlideMasterRelationshipType));

        while (pending.Count > 0) {
            PowerPointPartRef part = pending.Dequeue();
            if (part.IsNone || part.ContentType == null || !IsOpenXmlDrawingPart(part.ContentType) || !found.Add(PartIdentity(part.Name))) continue;
            yield return part.Root;
            foreach (PowerPointRelationship relationship in part.InternalRelationships()) {
                string type = OfficeXmlNamespaces.NormalizeRelationshipType(relationship.Type);
                if (type is SlideMasterRelationshipType or PowerPointPartRef.SlideRelationshipType ||
                    type == SlideLayoutRelationshipType && part.Kind == PowerPointPartKind.Slide) continue;
                pending.Enqueue(relationship.TargetPart);
            }
        }
    }

    private static void RewriteCopiedShowActions(List<CopiedSlidePart> copies, IReadOnlyDictionary<uint, uint> mapped,
        OfficeXmlNamespaces.Table namespaces) {
        var notesOwners = new Dictionary<string, string>(OfficeAsciiIgnoreCaseComparer.Instance);
        foreach (CopiedSlidePart copy in copies) {
            if (copy.ContentType != SlideContentType) continue;
            foreach (CopiedPartRelationship link in copy.Relationships) {
                if (!link.External && link.Type == NotesSlideRelationshipType) notesOwners[PartIdentity(link.Target)] = copy.Name;
            }
        }
        var referencedMedia = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
        for (int index = 0; index < copies.Count; index++) {
            CopiedSlidePart copy = copies[index];
            notesOwners.TryGetValue(PartIdentity(copy.Name), out string? notesOwner);
            copies[index] = copy = PackageSlideImportShows.RewriteActions(copy, namespaces, mapped, notesOwner);
            foreach (CopiedPartRelationship link in copy.Relationships) {
                if (!link.External && IsMediaReferenceType(link.Type)) referencedMedia.Add(PartIdentity(link.Target));
            }
        }
        copies.RemoveAll(copy => copy.Name.StartsWith("/media/mediadata", StringComparison.Ordinal) &&
            !referencedMedia.Contains(PartIdentity(copy.Name)));
    }

    // Rewriting a drawing writes element-only content without indentation, while text and producer markup retain
    // their original whitespace. Parts that don't need their actions rewritten keep their original bytes.
    private static void RemoveDrawingIndentation(OfficeXmlTree tree) {
        var pending = new Stack<(OfficeXmlNode Node, bool PreserveSpace)>();
        pending.Push((new OfficeXmlNode(tree, tree.Root), false));
        while (pending.Count > 0) {
            (OfficeXmlNode node, bool preserveSpace) = pending.Pop();
            if (node.IsExtensionMarkup() || node.NamespaceId is not
                (OfficeXmlNamespaces.PresentationML or OfficeXmlNamespaces.DrawingML or OfficeXmlNamespaces.Chart)) continue;
            preserveSpace = node.Attribute(OfficeXmlNamespaces.Xml, "space") switch {
                "preserve" => true,
                "default" => false,
                _ => preserveSpace
            };
            if (!preserveSpace && node.FirstChild.Exists) {
                for (int child = tree.FirstChildOf(node.Node); child != OfficeXmlTree.NoNode;) {
                    int next = tree.NextSiblingOf(child);
                    if (tree.KindOf(child) == OfficeXmlTreeNodeKind.Text && string.IsNullOrWhiteSpace(tree.GetText(child))) tree.Remove(child);
                    child = next;
                }
            }
            foreach (OfficeXmlNode child in node.Children()) pending.Push((child, preserveSpace));
        }
    }

    private static bool IsOpenXmlDrawingPart(string contentType) =>
        contentType is SlideContentType or NotesSlideContentType or PowerPointPackageModel.SlideLayoutContentType or
        PowerPointPackageModel.SlideMasterContentType or AuthoredChartContentType;

    private static IEnumerable<OfficeXmlNode> ImportShowActions(OfficeXmlNode root) {
        foreach (string localName in SlideActionMarkup.Names) {
            foreach (OfficeXmlNode action in root.ContentDescendants(OfficeXmlNamespaces.DrawingML, localName)) {
                if (PowerPointCustomShowAction.IsCustomShowAction(action.Attribute("action"))) yield return action;
            }
        }
    }
}
