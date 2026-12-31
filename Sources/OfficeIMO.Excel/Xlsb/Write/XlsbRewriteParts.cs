using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Adds, replaces and removes related parts while a loaded XLSB package is rewritten, and keeps its relationships and
    /// content types in step. A part the workbook was loaded with goes back under its own name; a part that nothing refers
    /// to any more is deleted.
    /// </summary>
    internal sealed class XlsbRewriteParts {
        private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
        private static readonly HashSet<string> ThemeChildTypes = new(StringComparer.Ordinal) { OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image" };
        private const string ContentTypesPart = "[Content_Types].xml";

        private readonly Func<string, byte[]?> _readSource;
        private readonly IDictionary<string, byte[]> _replacements;
        private readonly ISet<string> _deletions;
        private readonly XlsbWorkbook _source;
        private readonly XlsbProjectionPreservationGuard _guard;
        private readonly Dictionary<string, string> _sourceNames = new Dictionary<string, string>(StringComparer.Ordinal);
        private readonly Dictionary<string, string> _contentTypes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _released = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        internal XlsbRewriteParts(ExcelDocument document, XlsbWorkbook source, IEnumerable<string> names, Func<string, byte[]?> readSource,
            IDictionary<string, byte[]> replacements, ISet<string> deletions) {
            _source = source;
            _guard = document.NativeXlsbPreservation;
            _readSource = readSource;
            _replacements = replacements;
            _deletions = deletions;
            Names = new XlsbPartNameAllocator(names.Concat(replacements.Keys));
            foreach (KeyValuePair<string, string> mapping in source.ProjectionPartUris) {
                if (source.RelatedParts.ContainsKey(mapping.Key)) _sourceNames[mapping.Value] = mapping.Key;
            }
        }

        internal XlsbPartNameAllocator Names { get; }

        /// <summary>Collects new parts for <paramref name="owner"/>, whose relationships except <paramref name="removed"/> keep their ids.</summary>
        internal XlsbWorksheetPackageParts Open(string owner, IEnumerable<string> usedIds, ICollection<string> removed) =>
            new XlsbWorksheetPackageParts(owner, Names, usedIds.Where(id => !removed.Contains(id))) { Source = this };

        /// <summary>Collects new parts for an <paramref name="owner"/> that keeps the relationships it has now, except <paramref name="removed"/>.</summary>
        internal XlsbWorksheetPackageParts Open(string owner, ICollection<string> removed) => Open(owner, RelationshipIds(owner), removed);

        /// <summary>The name of the source part that <paramref name="part"/> was projected from.</summary>
        internal bool TryGetSourceName(ExcelPartRef part, out string name) => _sourceNames.TryGetValue(part.Name, out name!);

        internal XlsbWorkbook Workbook => _source;

        /// <summary>The content of a part as it was loaded, or null when there is none.</summary>
        internal byte[]? ReadSource(string name) => _readSource(name);

        internal bool IsUnedited(ExcelPartRef part) => _guard.MatchesCapturedGraph(part);

        /// <summary>The bytes to write for a part that goes back under its source name, or null when it was edited.</summary>
        internal byte[]? UneditedContent(ExcelPartRef part, string sourceName) =>
            _guard.MatchesCaptured(part) && _source.RelatedParts.TryGetValue(sourceName, out XlsbProjectedPart? original) ? original.Bytes : null;

        /// <summary>Whether <paramref name="parts"/> are the parts <paramref name="source"/> names, all unedited.</summary>
        internal bool Keeps(IEnumerable<ExcelPartRef> parts, IReadOnlyCollection<(string Id, string PartName)> source) {
            var names = new HashSet<string>(source.Select(static part => part.PartName), StringComparer.OrdinalIgnoreCase);
            int kept = 0;
            foreach (ExcelPartRef part in parts) {
                if (!TryGetSourceName(part, out string name) || !names.Contains(name) || !_guard.MatchesCapturedGraph(part)) return false;
                kept++;
            }
            return kept == source.Count;
        }

        /// <summary>Writes the people behind threaded comments when that list changed.</summary>
        internal void RewritePeople(ExcelDocument document, string workbookPart) {
            ExcelPartRef[] people = ExcelPartRef.Workbook(document).PartsOfKind(ExcelPartKind.WorkbookPeople).ToArray();
            if (Keeps(people, _source.PersonParts)) return;
            string[] removed = _source.PersonParts.Select(static part => part.Id).ToArray();
            XlsbWorksheetPackageParts parts = Open(workbookPart, removed);
            foreach (ExcelPartRef part in people) XlsbThreadedCommentParts.AppendPeople(parts, part, relationshipId: null);
            Commit(parts, removed);
        }

        /// <summary>Writes the theme and the VBA project when they were edited, added or removed.</summary>
        internal void RewriteThemeAndMacros(ExcelDocument document, string workbookPart, byte[]? vbaProject) {
            RewriteSingle(document, workbookPart, ExcelPartKind.Theme, _source.ThemePartName, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "theme",
                static parts => new XlsbPartGraphCopier(parts, ThemeChildTypes, new HashSet<string>(), "theme", string.Empty));
            RewriteSingle(document, workbookPart, ExcelPartKind.VbaProject, _source.VbaProjectPartName, XlsbWorkbookRelatedPartWriter.VbaProjectRelationshipType,
                parts => new XlsbPartGraphCopier(parts, XlsbWorkbookRelatedPartWriter.ChildTypes, new HashSet<string>(), "VBA project", string.Empty, asStored: true) { RootContent = vbaProject });
        }

        private void RewriteSingle(ExcelDocument document, string workbookPart, ExcelPartKind kind, string? sourceName, string relationshipType,
            Func<XlsbWorksheetPackageParts, XlsbPartGraphCopier> createCopier) {
            ExcelPartRef part = ExcelPartRef.Workbook(document).FirstPartOfKind(kind);
            // Without a theme in the file, the document has the default one, which is written once it was edited.
            if (part.IsNone ? sourceName == null : _guard.MatchesCapturedGraph(part)) return;
            string[] removed = sourceName == null ? Array.Empty<string>() : Targets(workbookPart, Current(XlsbWorksheetPackageParts.RelationshipPartName(workbookPart)))
                .Where(item => string.Equals(item.Target, sourceName, StringComparison.OrdinalIgnoreCase)).Select(static item => item.Id).ToArray();
            XlsbWorksheetPackageParts parts = Open(workbookPart, removed);
            if (part.Exists) parts.AddRelationship(relationshipType, createCopier(parts).Copy(part), removed.FirstOrDefault());
            Commit(parts, removed);
        }

        /// <summary>
        /// Drops an optional part that lists cells or rows by position, such as the calculation chain, once it no longer
        /// matches them. Excel makes a new one.
        /// </summary>
        internal void RemovePositionList(string owner, string relationshipType) {
            string[] removed = Read(XlsbWorksheetPackageParts.RelationshipPartName(owner))?.Root!.Elements()
                .Where(element => ((string?)element.Attribute("Type") ?? string.Empty).EndsWith("/" + relationshipType, StringComparison.Ordinal))
                .Select(static element => (string?)element.Attribute("Id") ?? string.Empty).ToArray() ?? Array.Empty<string>();
            if (removed.Length != 0) Commit(Open(owner, removed), removed);
        }

        private IEnumerable<string> RelationshipIds(string owner) =>
            Read(XlsbWorksheetPackageParts.RelationshipPartName(owner))?.Root!.Elements().Select(static element => (string?)element.Attribute("Id") ?? string.Empty)
                ?? Enumerable.Empty<string>();

        internal IEnumerable<string> RelationshipTypes(string owner) =>
            Read(XlsbWorksheetPackageParts.RelationshipPartName(owner))?.Root!.Elements().Select(static element => (string?)element.Attribute("Type") ?? string.Empty)
                ?? Enumerable.Empty<string>();

        /// <summary>Writes the parts and relationships collected for one owner and drops its <paramref name="removed"/> relationships.</summary>
        internal void Commit(XlsbWorksheetPackageParts parts, ICollection<string> removed) {
            foreach (XlsbGeneratedPart part in parts.Parts) {
                _replacements[part.PartName] = part.Content;
                _contentTypes[part.PartName] = part.ContentType;
                string relationships = XlsbWorksheetPackageParts.RelationshipPartName(part.PartName);
                ReleaseTargets(part.PartName, relationships, static _ => true);
                if (part.Relationships.Count != 0) {
                    _replacements[relationships] = XlsbWorksheetPackageParts.CreateRelationshipPart(part.Relationships);
                    _deletions.Remove(relationships);
                } else if (_readSource(relationships) != null) {
                    _deletions.Add(relationships);
                }
            }
            if (parts.Relationships.Count == 0 && removed.Count == 0) return;
            string owner = XlsbWorksheetPackageParts.RelationshipPartName(parts.WorksheetPartName);
            ReleaseTargets(parts.WorksheetPartName, owner, removed.Contains);
            XDocument document = Read(owner) ?? new XDocument(new XElement(Relationships + "Relationships"));
            // A rewritten part under its own name and relationship id leaves the relationship as it is.
            var unchanged = new HashSet<string>(document.Root!.Elements().Select(element => (Id: (string?)element.Attribute("Id") ?? string.Empty, Element: element))
                .Where(item => removed.Contains(item.Id) && (string?)item.Element.Attribute("TargetMode") != "External" && parts.Relationships.Any(relationship =>
                    !relationship.IsExternal && relationship.Id == item.Id && relationship.Type == (string?)item.Element.Attribute("Type")
                    && string.Equals(XlsbPackagePartReader.ResolveTarget(parts.WorksheetPartName, relationship.Target),
                        XlsbPackagePartReader.ResolveTarget(parts.WorksheetPartName, (string)item.Element.Attribute("Target")!), StringComparison.OrdinalIgnoreCase)))
                .Select(static item => item.Id), StringComparer.Ordinal);
            if (unchanged.Count == parts.Relationships.Count && unchanged.Count == removed.Count) return;
            document.Root.Elements().Where(element => (string?)element.Attribute("Id") is string id && removed.Contains(id) && !unchanged.Contains(id)).Remove();
            foreach (XlsbPackageRelationship relationship in parts.Relationships.Where(relationship => !unchanged.Contains(relationship.Id))) {
                document.Root.Add(new XElement(Relationships + "Relationship", new XAttribute("Id", relationship.Id),
                    new XAttribute("Type", relationship.Type), new XAttribute("Target", relationship.Target),
                    relationship.IsExternal ? new XAttribute("TargetMode", "External") : null));
            }
            if (document.Root.HasElements) {
                _replacements[owner] = Write(document);
                _deletions.Remove(owner);
            } else {
                _replacements.Remove(owner);
                _deletions.Add(owner);
            }
        }

        /// <summary>Lets go of the parts that only the removed part <paramref name="owner"/> refers to. Parts that others use stay.</summary>
        internal void Release(string owner) => ReleaseTargets(owner, XlsbWorksheetPackageParts.RelationshipPartName(owner), static _ => true);

        /// <summary>Deletes the parts that lost their last reference and declares the types of the new ones.</summary>
        internal void Complete() {
            string[] unreachable = FindUnreachable();
            if (_contentTypes.Count == 0 && unreachable.Length == 0) return;
            foreach (string name in unreachable) {
                foreach (string part in new[] { name, XlsbWorksheetPackageParts.RelationshipPartName(name) }) {
                    _replacements.Remove(part);
                    if (_readSource(part) != null) _deletions.Add(part);
                }
                _contentTypes.Remove(name);
            }
            XDocument types = Read(ContentTypesPart) ?? throw new InvalidDataException("The XLSB package has no content types.");
            var named = new HashSet<string>(unreachable.Concat(_contentTypes.Keys), StringComparer.OrdinalIgnoreCase);
            types.Root!.Elements(ContentTypes + "Override")
                .Where(element => named.Contains(((string?)element.Attribute("PartName") ?? string.Empty).TrimStart('/'))).Remove();
            foreach (KeyValuePair<string, string> type in _contentTypes) {
                types.Root.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", "/" + type.Key), new XAttribute("ContentType", type.Value)));
            }
            _replacements[ContentTypesPart] = Write(types);
        }

        // Remembers what a changed relationship part pointed to, as the only parts that can become unreachable.
        private void ReleaseTargets(string owner, string relationships, Func<string, bool> removed) {
            foreach ((string id, string target) in Targets(owner, _readSource(relationships))) {
                if (removed(id)) _released.Add(target);
            }
        }

        private string[] FindUnreachable() {
            if (_released.Count == 0) return Array.Empty<string>();
            HashSet<string> candidates = Reach(_released, _readSource);
            HashSet<string> used = Reach(Targets(string.Empty, Current("_rels/.rels")).Select(static item => item.Target), Current);
            return candidates.Where(name => !used.Contains(name)).ToArray();
        }

        private static HashSet<string> Reach(IEnumerable<string> from, Func<string, byte[]?> read) {
            var reached = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var pending = new Queue<string>(from);
            while (pending.Count != 0) {
                string part = pending.Dequeue();
                if (!reached.Add(part)) continue;
                foreach ((_, string target) in Targets(part, read(XlsbWorksheetPackageParts.RelationshipPartName(part)))) pending.Enqueue(target);
            }
            return reached;
        }

        private static IEnumerable<(string Id, string Target)> Targets(string owner, byte[]? relationships) {
            if (relationships == null) yield break;
            using var input = new MemoryStream(relationships, writable: false);
            foreach (XElement element in XDocument.Load(input).Root!.Elements()) {
                if ((string?)element.Attribute("TargetMode") == "External" || (string?)element.Attribute("Target") is not string target
                    || Package.XlsbPackageRelationship.IsPlace(target)) continue;
                yield return ((string?)element.Attribute("Id") ?? string.Empty, XlsbPackagePartReader.ResolveTarget(owner, target));
            }
        }

        private byte[]? Current(string name) =>
            _replacements.TryGetValue(name, out byte[]? replacement) ? replacement : _deletions.Contains(name) ? null : _readSource(name);

        private XDocument? Read(string name) {
            if (Current(name) is not { } bytes) return null;
            using var input = new MemoryStream(bytes, writable: false);
            return XDocument.Load(input);
        }

        private static byte[] Write(XDocument document) {
            using var output = new MemoryStream();
            document.Save(output);
            return output.ToArray();
        }
    }
}
