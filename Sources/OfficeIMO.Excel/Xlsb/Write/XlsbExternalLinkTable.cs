using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>The links to other workbooks, DDE topics and OLE objects that a save writes, as formulas refer to them.</summary>
    internal sealed class XlsbExternalLinkTable {
        private readonly List<Link> _links = new List<Link>();

        private XlsbExternalLinkTable() { }

        /// <summary>The links that the save writes, in the order of their numbers.</summary>
        internal IEnumerable<Link> Written => _links.Where(static link => link.Position >= 0);

        /// <summary>Encodes the links of <paramref name="document"/>. A link that can't be written is reported and left out.</summary>
        /// <param name="document">The workbook being written.</param>
        /// <param name="source">The XLSB workbook it was loaded from, whose unedited links stay as they are.</param>
        internal static XlsbExternalLinkTable Create(ExcelDocument document, XlsbWorkbook? source = null) {
            var table = new XlsbExternalLinkTable();
            int position = 0;
            foreach ((int _, ExcelPartRef part) in document.ExternalLinkParts()) {
                XlsbExternalLink? original = part.IsNone ? null : source?.ExternalLinks.Find(link =>
                    source.ProjectionPartUris.TryGetValue(link.PartName, out string? name) && name == part.Name);
                var link = new Link(part, original);
                table._links.Add(link);
                if (original != null && document.NativeXlsbPreservation.MatchesCaptured(part)) {
                    link.SheetNames = original.SheetNames;
                    link.Names = original.Names;
                    link.Position = position++;
                    continue;
                }
                if (!XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.ExternalLink, null, link.Encode)) {
                    link.Content = null;
                    if (link.Source == null) continue;
                    // The loaded link stays as it was, and formulas can still use it.
                    link.SheetNames = link.Source.SheetNames;
                    link.Names = link.Source.Names;
                }
                link.Position = position++;
            }
            return table;
        }

        /// <summary>Whether a number in a formula still stands for the loaded link, with its sheets and names where they were.</summary>
        internal bool IsUnmoved(int number, XlsbExternalLink source) => number <= _links.Count && _links[number - 1] is var link
            && link.Source == source && link.SheetPositions == null && link.NamePositions == null;

        /// <summary>What became of a loaded link, or null for a removed one.</summary>
        internal Link? Find(XlsbExternalLink? source) => source == null ? null : _links.Find(link => link.Source == source);

        /// <summary>Resolves <c>[1]Sheet1</c> or <c>[1]First:Last</c>.</summary>
        internal bool TryFindSheets(string qualifier, out Link? link, out int first, out int last, out string? reason) {
            first = last = -1;
            if (!TrySplit(qualifier, out link, out string sheets, out reason)) return false;
            if (XlsbExternalLinkCodec.TryFindSheets(sheets, link!.SheetNames, out first, out last)) return true;
            reason = $"The formula refers to '{qualifier}', a sheet that the link to the other workbook does not list.";
            return false;
        }

        /// <summary>Resolves <c>[1]</c>.</summary>
        internal bool TryFindWorkbook(string qualifier, out Link? link, out string? reason) {
            if (!TrySplit(qualifier, out link, out string sheets, out reason)) return false;
            if (sheets.Length != 0) reason = $"The formula refers to a table behind '{qualifier}', but only the workbook can stand in front of its name.";
            else if (link!.IsWorkbook) return true;
            else reason = $"The formula refers to a table of '{qualifier}', which is not a link to another workbook.";
            return false;
        }

        /// <summary>Resolves a name behind <c>[1]</c> or <c>[1]Sheet1</c> to its one-based position in the link.</summary>
        internal bool TryFindName(string qualifier, string name, out Link? link, out uint index, out string? reason) {
            index = 0;
            if (!TrySplit(qualifier, out link, out string sheet, out reason)) return false;
            int scope = sheet.Length == 0 ? -1 : SheetNameLookup.IndexOf(link!.SheetNames, sheet);
            for (int position = 0; position < link!.Names.Count; position++) {
                if (link.Names[position].Sheet != scope || !string.Equals(link.Names[position].Name, name, StringComparison.OrdinalIgnoreCase)) continue;
                index = (uint)position + 1U;
                return true;
            }
            reason = $"The formula refers to '{qualifier}!{name}', a name that the link to the other workbook does not list.";
            return false;
        }

        private bool TrySplit(string qualifier, out Link? link, out string sheets, out string? reason) {
            link = null;
            reason = null;
            string text = ExcelReference.NormalizeQualifierForComparison(qualifier);
            int close = text.IndexOf(']');
            sheets = text.Substring(close + 1);
            // Without a closing bracket nothing names a link, and the reason below says so.
            if (close > 1 && int.TryParse(text.Substring(1, close - 1), NumberStyles.None, CultureInfo.InvariantCulture, out int number) && number >= 1 && number <= _links.Count) link = _links[number - 1];
            if (link is { Position: >= 0 }) return true;
            reason = link == null ? $"The formula refers to '{qualifier}', which is not a link of this workbook." : "The formula refers to another workbook whose link the save leaves out.";
            return false;
        }

        /// <summary>Adds the link parts and returns the workbook relationship of each written link, in order.</summary>
        internal IReadOnlyList<string> AppendParts(XlsbWorksheetPackageParts parts) => Written.Select(link => {
            string name = parts.Names.Next("xl/externalLinks/externalLink", ".bin");
            return parts.AddRelationship(XlsbExternalLinkCodec.RelationshipType, link.AddPart(parts, name));
        }).ToArray();

        /// <summary>Writes the changed and new links of a loaded workbook and removes the parts of deleted ones.</summary>
        /// <returns>The workbook relationship of each new link.</returns>
        internal IReadOnlyDictionary<Link, string> RewriteParts(XlsbRewriteParts package, XlsbWorkbook source, string workbookPart) {
            var added = new Dictionary<Link, string>();
            string[] removed = Removed(source).Select(static link => link.RelationshipId).ToArray();
            Link[] changed = Written.Where(static link => link.Content != null).ToArray();
            if (changed.Length == 0 && removed.Length == 0) return added;
            XlsbWorksheetPackageParts parts = package.Open(workbookPart, removed);
            foreach (Link link in changed) {
                string name = link.AddPart(parts, link.Source?.PartName ?? parts.Names.Next("xl/externalLinks/externalLink", ".bin"));
                if (link.Source == null) added.Add(link, parts.AddRelationship(XlsbExternalLinkCodec.RelationshipType, name));
            }
            package.Commit(parts, removed);
            return added;
        }

        /// <summary>The links of the loaded workbook that the document no longer has.</summary>
        internal IEnumerable<XlsbExternalLink> Removed(XlsbWorkbook source) => source.ExternalLinks.Where(link => !_links.Any(kept => kept.Source == link));

        internal sealed class Link {
            private readonly ExcelPartRef _part;

            internal Link(ExcelPartRef part, XlsbExternalLink? source) {
                _part = part;
                Source = source;
            }

            /// <summary>The link of the loaded workbook that this one was projected from.</summary>
            internal XlsbExternalLink? Source { get; private set; }

            /// <summary>Zero-based position among the written links, or -1 for one that is left out.</summary>
            internal int Position { get; set; } = -1;

            /// <summary>The new part, or null when the loaded one stays.</summary>
            internal byte[]? Content { get; set; }

            internal IReadOnlyList<string> SheetNames { get; set; } = Array.Empty<string>();

            internal IReadOnlyList<(string Name, int Sheet)> Names { get; set; } = Array.Empty<(string, int)>();

            /// <summary>Whether the link is one to a workbook, rather than to a DDE topic or an OLE object.</summary>
            internal bool IsWorkbook => _part.Exists && _part.Root.FirstChild is { Exists: true } link && link.LocalName == "externalBook";

            /// <summary>Where the sheets of the loaded link are now, or -1 for a removed one; null while all are where they were.</summary>
            internal int[]? SheetPositions { get; private set; }

            /// <summary>The same for the names of the loaded link.</summary>
            internal int[]? NamePositions { get; private set; }

            internal int MapSheet(int loaded) => SheetPositions == null || loaded < 0 ? loaded : loaded < SheetPositions.Length ? SheetPositions[loaded] : -1;

            internal void Encode() {
                OfficeXmlNode root = _part.Exists ? _part.Root : default;
                if (root.IsNone) throw new NotSupportedException("An external reference of the workbook has no link part.");
                Content = XlsbExternalLinkCodec.Write(root);
                OfficeXmlNode link = root.FirstChild;
                SheetNames = XlsbExternalLinkCodec.SheetNames(link);
                Names = XlsbExternalLinkCodec.Names(link);
                if (_part.Parts.Any()) throw new NotSupportedException("Native XLSB generation does not support an external link with parts of its own.");
                string? target = link.Attribute(OfficeXmlNamespaces.Relationships, "id");
                if (target != null && _part.GetExternalRelationship(target) == null) throw new NotSupportedException("An external link has no target.");
                if (Source == null) return;
                // Formulas refer to the sheets and names by position.
                int[]? sheets = Moves(Source.SheetNames.Select(name => SheetNameLookup.IndexOf(SheetNames, name)));
                List<(string Name, string? Sheet)> names = Names.Select(name => (name.Name, SheetName(SheetNames, name.Sheet))).ToList();
                int[]? positions = Moves(Source.Names.Select(name => names.IndexOf((name.Name, SheetName(Source.SheetNames, name.Sheet)))));
                // A link to another file in the place of a removed one is a new link.
                if ((sheets != null || positions != null) && target != null && !Source.Relationships.Any(relationship => relationship.Id == target
                    && relationship.Target == ExcelPartRef.TargetText(_part.GetExternalRelationship(target)!.Value.Target))) {
                    Source = null;
                    return;
                }
                SheetPositions = sheets;
                NamePositions = positions;

                static string? SheetName(IReadOnlyList<string> sheets, int index) => index >= 0 && index < sheets.Count ? sheets[index] : null;
                static int[]? Moves(IEnumerable<int> positions) => positions.ToArray() is var moved && moved.Where(static (position, index) => position != index).Any() ? moved : null;
            }

            internal string AddPart(XlsbWorksheetPackageParts parts, string name) {
                var part = new XlsbGeneratedPart(name, XlsbExternalLinkCodec.ContentType, Content!);
                foreach (var (id, type, target) in _part.ExternalRelationships()) {
                    part.Relationships.Add(new XlsbPackageRelationship(id, OfficeXmlNamespaces.NormalizeRelationshipType(type), ExcelPartRef.TargetText(target), isExternal: true));
                }
                parts.AddPart(part);
                return name;
            }
        }
    }

    /// <summary>Lets formulas refer to other workbooks through the external-sheet table of the workbook being written.</summary>
    internal sealed class XlsbExternalReferences {
        private readonly XlsbExternalLinkTable _links;
        private readonly Func<XlsbExternalLinkTable.Link, int, int, ushort> _refer;

        /// <param name="links">The links that the save writes.</param>
        /// <param name="refer">Finds or adds the table entry for a link and its first and last sheet, or -2 twice for the whole workbook.</param>
        internal XlsbExternalReferences(XlsbExternalLinkTable links, Func<XlsbExternalLinkTable.Link, int, int, ushort> refer) {
            _links = links;
            _refer = refer;
        }

        internal bool TryGetSheets(string qualifier, out ushort entry, out bool spansSheets, out string? reason) {
            entry = 0;
            spansSheets = false;
            if (!_links.TryFindSheets(qualifier, out XlsbExternalLinkTable.Link? link, out int first, out int last, out reason)) return false;
            entry = _refer(link!, first, last);
            spansSheets = first != last;
            return true;
        }

        internal bool TryGetWorkbook(string qualifier, out ushort entry, out string? reason) {
            entry = 0;
            if (!_links.TryFindWorkbook(qualifier, out XlsbExternalLinkTable.Link? link, out reason)) return false;
            entry = _refer(link!, -2, -2);
            return true;
        }

        internal bool TryGetName(string qualifier, string name, out ushort entry, out uint index, out string? reason) {
            entry = 0;
            if (!_links.TryFindName(qualifier, name, out XlsbExternalLinkTable.Link? link, out index, out reason)) return false;
            entry = _refer(link!, -2, -2);
            return true;
        }
    }
}
