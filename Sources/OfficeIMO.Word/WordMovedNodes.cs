using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Where detached content went when it was attached in another tree: a paragraph created before it had a document, a
    /// paragraph created in the body's tree and added to a header, or a table built in the body's tree and inserted in a
    /// header. The tree copies the content, so wrappers that still point at the detached elements follow them to the copy.
    /// </summary>
    internal sealed class WordMovedNodes {
        // Source trees are held weakly: a tree, and the package behind it, stays alive only while a wrapper still
        // points into it, such as the paragraph of a document of its own that was added here and then dropped.
        private readonly ConditionalWeakTable<OfficeXmlTree, Dictionary<int, Destination>> _trees = new();

        /// <summary>The document and tree a moved element went to, and the element there.</summary>
        internal readonly struct Destination {
            internal Destination(WordDocument document, OfficeXmlTree tree, int node) {
                Document = document;
                Tree = tree;
                Node = node;
            }

            internal WordDocument Document { get; }
            internal OfficeXmlTree Tree { get; }
            internal int Node { get; }
        }

        /// <summary>
        /// Inserts <paramref name="content"/>, detached in another tree, under <paramref name="parent"/> before
        /// <paramref name="reference"/>, and records where each of its elements went for wrappers of
        /// <paramref name="source"/> and <paramref name="target"/> to follow. Content of the same tree is inserted as it is.
        /// </summary>
        internal static OfficeXmlNode Insert(WordDocument source, WordDocument target, OfficeXmlNode parent, OfficeXmlNode content,
            OfficeXmlNode reference) {
            Dictionary<string, string>? relationships = CarryRelationships(content, parent);
            OfficeXmlNode inserted = parent.InsertBefore(content, reference);
            if (relationships != null) RewriteRelationshipIds(inserted, relationships);
            if (content.Tree is { } from && inserted.Tree is { } to && !ReferenceEquals(from, to)) {
                Dictionary<int, Destination> map = (source._movedNodes ??= new WordMovedNodes()).For(from);
                if (!ReferenceEquals(source, target)) {
                    ConditionalWeakTable<OfficeXmlTree, Dictionary<int, Destination>> trees = (target._movedNodes ??= new WordMovedNodes())._trees;
                    trees.Remove(from);
                    trees.Add(from, map);
                }
                Record(map, target, from, content.Node, to, inserted.Node);
                target.CarryPropertyFields(source, from, map);
                // Tables whose grid follows their cell widths keep doing so in the copy, nested ones included.
                WordTable.CopyGridNormalizationState(content, inserted);
                // The destination caches whether its body holds a field or content control; the copy can add one.
                if (target._ownedModel is { } model && ReferenceEquals(to, model.Document) &&
                    WordDocument.ContainsFieldOrContentControl(inserted)) {
                    model.NoteBodyFieldAdded();
                }
            }
            return inserted;
        }

        /// <summary>
        /// Adds to the part that will hold the copy the relationships <paramref name="content"/> refers to in the part it
        /// was built in: links and other external targets, images, and any other part, which is copied with the parts it
        /// depends on when it comes from another package. Returns the new id of each relationship id, or null when the
        /// content stays in its part.
        /// </summary>
        private static Dictionary<string, string>? CarryRelationships(OfficeXmlNode content, OfficeXmlNode parent) {
            if (content.Tree is not { } tree || ReferenceEquals(tree, parent.Tree)) return null;
            WordPartView? from = WordPackageView.OwnedPartContaining(content);
            WordPartView? to = WordPackageView.OwnedPartContaining(parent);
            if (from == null || to == null) return null;
            OfficeOpcEditablePackage package = to.Package.OwnedPackage;
            bool samePackage = ReferenceEquals(from.Package.OwnedPackage, package);
            if (samePackage && string.Equals(from.PartName, to.PartName, StringComparison.OrdinalIgnoreCase)) return null;

            // The relationships are gathered and the parts to copy checked first, so content that can't be carried
            // leaves the destination as it was.
            string relationshipNamespace = OfficeXmlNamespaces.KnownUri(WordXml.R)!;
            var relationships = new List<WordPartRelationship>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode element in content.DescendantElements().Prepend(content)) {
                foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                    if (attribute.NamespaceUri != relationshipNamespace || attribute.Value.Length == 0 || !seen.Add(attribute.Value)) continue;
                    WordPartRelationship relationship = from.Relationships.FirstOrDefault(candidate => candidate.Id == attribute.Value);
                    if (relationship.Target != null) relationships.Add(relationship);
                }
            }
            if (relationships.Count == 0) return null;
            WordPackagePartCopier? copier = samePackage ? null : new WordPackagePartCopier(from.Package.OwnedPackage, package);
            foreach (WordPartRelationship relationship in relationships) {
                if (CopiedPart(relationship) is { } part) copier!.Validate(part.PartName);
            }

            Dictionary<string, string>? carried = null;
            foreach (WordPartRelationship relationship in relationships) {
                string? id;
                if (relationship.Type == WordPackageView.HyperlinkRelationshipType) {
                    id = to.AddHyperlinkRelationship(relationship.Target!, relationship.IsExternal);
                } else if (relationship.IsExternal) {
                    id = to.AddExternalRelationship(relationship.Type, relationship.Target!);
                } else if (relationship.Type == WordPackageView.ImageRelationshipType &&
                           from.GetPartById(relationship.Id) is { ContentType: string contentType } image) {
                    id = to.CopyImagePart(image, contentType);
                } else if (samePackage) {
                    // The part stays where it is; the copy's part refers to it as the original's did.
                    id = package.AddRelationship(to.PartName, relationship.Type, relationship.Target!,
                        id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
                } else if (CopiedPart(relationship) is { } part) {
                    // A chart, diagram or embedded object from another package: the copy takes its own parts along.
                    string copied = copier!.Copy(part.PartName);
                    copier.CopyDiagramDrawing(relationship.Type, copied, from.PartName, to.PartName);
                    id = to.AddPartRelationship(relationship.Type, copied);
                } else {
                    id = null;
                }
                if (id != null) (carried ??= new Dictionary<string, string>(StringComparer.Ordinal)).Add(relationship.Id, id);
            }
            return carried;

            // The source part a relationship from another package brings along as a copy, other than links and images.
            WordPartView? CopiedPart(WordPartRelationship relationship) =>
                samePackage || relationship.IsExternal || relationship.Type == WordPackageView.HyperlinkRelationshipType ||
                relationship.Type == WordPackageView.ImageRelationshipType && from.GetPartById(relationship.Id)?.ContentType != null
                    ? null : from.GetPartById(relationship.Id);
        }

        private static void RewriteRelationshipIds(OfficeXmlNode copy, Dictionary<string, string> relationships) {
            string relationshipNamespace = OfficeXmlNamespaces.KnownUri(WordXml.R)!;
            foreach (OfficeXmlNode element in copy.DescendantElements().Prepend(copy).ToList()) {
                foreach (OfficeXmlAttribute attribute in element.Attributes().ToList()) {
                    if (attribute.NamespaceUri == relationshipNamespace && relationships.TryGetValue(attribute.Value, out string? id)) {
                        element.SetAttribute(WordXml.R, attribute.LocalName, id);
                    }
                }
            }
        }

        private Dictionary<int, Destination> For(OfficeXmlTree tree) => _trees.GetValue(tree, _ => new Dictionary<int, Destination>());

        // The copy has the element and text nodes of the source in the same order.
        private static void Record(Dictionary<int, Destination> map, WordDocument document, OfficeXmlTree source, int sourceRoot,
            OfficeXmlTree target, int targetRoot) {
            var pending = new Stack<(int Source, int Target)>();
            pending.Push((sourceRoot, targetRoot));
            while (pending.Count > 0) {
                (int from, int to) = pending.Pop();
                map[from] = new Destination(document, target, to);
                int copy = target.FirstChildOf(to);
                for (int child = source.FirstChildOf(from); child != OfficeXmlTree.NoNode && copy != OfficeXmlTree.NoNode;
                    child = source.NextSiblingOf(child), copy = target.NextSiblingOf(copy)) {
                    if (source.KindOf(child) == OfficeXmlTreeNodeKind.Element) pending.Push((child, copy));
                }
            }
        }

        /// <summary>Where <paramref name="node"/> of <paramref name="tree"/> went, when it was moved.</summary>
        internal bool TryFollow(OfficeXmlTree tree, int node, out Destination destination) {
            destination = default;
            return node != OfficeXmlTree.NoNode && _trees.TryGetValue(tree, out Dictionary<int, Destination>? map) &&
                map.TryGetValue(node, out destination);
        }

        /// <summary>
        /// The element a retained handle stands for now, following every move it went through, and the document that
        /// holds it.
        /// </summary>
        internal static OfficeXmlNode Follow(ref WordDocument document, OfficeXmlNode node) {
            while (node.Tree is { } tree && document._movedNodes is { } moves && moves.TryFollow(tree, node.Node, out Destination next)) {
                node = new OfficeXmlNode(next.Tree, next.Node);
                document = next.Document;
            }
            return node;
        }

        /// <summary>The element a node of <paramref name="tree"/> moved to, or NoNode when it didn't move.</summary>
        internal int Map(OfficeXmlTree tree, int node) =>
            TryFollow(tree, node, out Destination moved) ? moved.Node : OfficeXmlTree.NoNode;

        /// <summary>The element a handle into <paramref name="tree"/> moved to, or the handle unchanged.</summary>
        internal OfficeXmlNode Map(OfficeXmlTree tree, OfficeXmlNode node) =>
            ReferenceEquals(node.Tree, tree) && TryFollow(tree, node.Node, out Destination moved)
                ? new OfficeXmlNode(moved.Tree, moved.Node) : node;
    }
}
