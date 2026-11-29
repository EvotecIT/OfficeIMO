using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

internal static partial class WordDocumentSplit {
    /// <summary>Edits a split copy's parts and retires parts that lose their last relationship.</summary>
    private sealed class SplitPackage : IDisposable {
        internal const string CommentsExtendedRelationshipType = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";
        internal const string CommentsIdsRelationshipType = "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds";
        internal const string CommentsExtensibleRelationshipType = "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible";
        internal const string PeopleRelationshipType = "http://schemas.microsoft.com/office/2011/relationships/people";

        private const string StandardRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
        private readonly OfficeOpcEditablePackage _package;

        internal SplitPackage(Stream stream) {
            _package = OfficeOpcEditablePackage.Open(stream, leaveOpen: true, poolTrees: true);
            try {
                MainPart = FindPartFrom(null, OfficeOpcPackage.OfficeDocumentRelationshipType)
                    ?? throw new InvalidOperationException("The document has no main document part.");
                Document = RootOf(MainPart);
                Body = Document.WChild("body");
                if (Body.IsNone) throw new InvalidOperationException("The document has no body.");
            } catch {
                _package.Dispose();
                throw;
            }
        }

        internal string MainPart { get; }
        internal OfficeXmlNode Document { get; }
        internal OfficeXmlNode Body { get; }

        internal string? FindPart(string type) => FindPartFrom(MainPart, type);

        private string? FindPartFrom(string? source, string type) {
            foreach (var relationship in Relationships(source)) {
                if (relationship.Type == type && relationship.Target != null) return relationship.Target;
            }
            return null;
        }

        internal OfficeXmlNode RootOf(string? part) {
            if (part == null || !_package.PartExists(part)) return default;
            OfficeXmlTree tree = _package.GetXml(part);
            return new OfficeXmlNode(tree, tree.Root);
        }

        internal IEnumerable<(OfficeXmlNode Element, string Type, string? Target)> Relationships(string? source) {
            string name = OfficeOpcPartNames.GetRelationshipsPartName(source);
            if (!_package.PartExists(name)) yield break;
            OfficeXmlNode root = RootOf(name);
            string? parent = OfficeOpcPartNames.GetRelationshipSourceDirectory(name);
            foreach (OfficeXmlNode relationship in root.Elements(OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (relationship.Attribute("Type") is not string type) continue;
                bool external = string.Equals(relationship.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
                string? target = external ? null : OfficeOpcPartNames.ResolveRelationshipTargetFrom(parent, relationship.Attribute("Target"));
                yield return (relationship, OfficeXmlNamespaces.NormalizeRelationshipType(type),
                    target == null ? null : _package.GetPartName(target));
            }
        }

        internal IEnumerable<string> StoryPartNames() {
            foreach (var relationship in Relationships(MainPart)) {
                if (relationship.Target != null && relationship.Type is WordPackageView.HeaderRelationshipType
                    or WordPackageView.FooterRelationshipType or WordPackageView.FootnotesRelationshipType
                    or WordPackageView.EndnotesRelationshipType) {
                    yield return relationship.Target;
                }
            }
        }

        internal static bool IsRemovableRelationship(string type) => type is
            StandardRelationship + "header" or StandardRelationship + "footer" or StandardRelationship + "image" or
            StandardRelationship + "chart" or StandardRelationship + "package" or StandardRelationship + "oleObject" or
            StandardRelationship + "control" or StandardRelationship + "diagramData" or StandardRelationship + "diagramLayout" or
            StandardRelationship + "diagramQuickStyle" or StandardRelationship + "diagramColors" or StandardRelationship + "aFChunk" or
            StandardRelationship + "hyperlink" or "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" or
            "http://schemas.microsoft.com/office/2014/relationships/chartEx";

        internal void RemoveTargetRelationship(string source, string target) {
            foreach (var relationship in Relationships(source).Where(pair => pair.Target == target).ToList())
                relationship.Element.Remove();
        }

        internal HashSet<string> ReachableParts() {
            var parts = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            var pending = new Queue<string?>();
            pending.Enqueue(null);
            while (pending.Count != 0) {
                foreach (var relationship in Relationships(pending.Dequeue())) {
                    if (relationship.Target is string target && parts.Add(target)) pending.Enqueue(target);
                }
            }
            return parts;
        }

        internal void RemoveUnreachableParts(HashSet<string> originallyReachable) {
            originallyReachable.ExceptWith(ReachableParts());
            foreach (string part in originallyReachable) {
                _package.DeletePart(part);
                _package.DeletePart(OfficeOpcPartNames.GetRelationshipsPartName(part));
            }
        }

        internal void Save(Stream destination) => _package.Save(destination);

        public void Dispose() => _package.Dispose();
    }
}
