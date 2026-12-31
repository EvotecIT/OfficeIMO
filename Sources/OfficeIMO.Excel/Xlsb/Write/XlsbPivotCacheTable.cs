using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>The pivot caches that a save writes, for the pivot tables that show them.</summary>
    internal sealed class XlsbPivotCacheTable {
        internal const string ElementName = "pivotCaches";
        private const int BrtBeginPivotCacheIDs = 384, BrtEndPivotCacheIDs = 385, BrtBeginPivotCacheID = 386, BrtEndPivotCacheID = 387;
        // Records that stand before PIVOTCACHEIDS: sheets, function groups, external references, names, calculation, OLE size and custom views.
        private static readonly int[] Preceding = { 144, 666, 354, 39, 157, 549, 397 };
        private static readonly string[] FilterControls = { "/slicerCache", "/timelineCacheDefinition", "/timelineCache" };

        private readonly List<Cache> _caches = new List<Cache>();

        private XlsbPivotCacheTable() { }

        /// <summary>The bytes of the encoded parts.</summary>
        internal long Size => _caches.Sum(static cache => cache.Parts.Sum(static part => part.Content.LongLength));

        /// <summary>
        /// Whether a pivot cache of <paramref name="document"/> takes its data from the table or the defined name <paramref name="name"/>.
        /// A name that belongs to a sheet counts only where the cache names that sheet too.
        /// </summary>
        internal static bool IsSource(ExcelDocument document, string name, params string[] sheets) => ExcelPartRef.Workbook(document).Parts.Any(item => {
            if (item.Part.Kind != ExcelPartKind.PivotCacheDefinition) return false;
            OfficeXmlNode source = XlsbWorksheetMarkup.Parse(ReadMarkup(item.Part)).Child(OfficeXmlNamespaces.SpreadsheetML, "cacheSource")
                .Child(OfficeXmlNamespaces.SpreadsheetML, "worksheetSource");
            bool Has(string attribute, string value) => source.Attribute(attribute) is string text && string.Equals(ExcelSanitizer.DecodeXString(text), value, StringComparison.OrdinalIgnoreCase);
            return Has("name", name) && (sheets.Length == 0 || sheets.Any(sheet => Has("sheet", sheet)));
        });

        private sealed class Cache {
            internal Cache(ExcelPartRef part, string partName, uint id, IReadOnlyList<XlsbGeneratedPart> parts, bool isNew) {
                Part = part;
                PartName = partName;
                Id = id;
                Parts = parts;
                IsNew = isNew;
            }

            internal ExcelPartRef Part { get; }
            internal string PartName { get; }
            internal uint Id { get; }
            /// <summary>The definition and its records; empty when the loaded parts stay.</summary>
            internal IReadOnlyList<XlsbGeneratedPart> Parts { get; }
            internal bool IsNew { get; }
        }

        /// <summary>Encodes the caches of <paramref name="document"/>. One that can't be written is reported and left out, or stays as it was loaded.</summary>
        internal static XlsbPivotCacheTable Create(ExcelDocument document, XlsbPartNameAllocator names, long maximumBytes, CancellationToken cancellationToken,
            XlsbRewriteParts? source = null, XlsbWorkbook? sourceWorkbook = null) {
            var table = new XlsbPivotCacheTable();
            ExcelPartRef workbook = ExcelPartRef.Workbook(document);
            OfficeXmlNode entries = XlsbWorkbookMarkup.Child(workbook.Root, ElementName);
            var unread = new HashSet<uint>((sourceWorkbook?.PivotCacheIds ?? new()).Select(static item => item.Id).Except((sourceWorkbook?.PivotCaches ?? new()).Select(static cache => cache.Id)));
            foreach (var (relationshipId, part) in workbook.Parts) {
                if (part.Kind != ExcelPartKind.PivotCacheDefinition) continue;
                string? sourceName = source != null && source.TryGetSourceName(part, out string found) ? found : null;
                uint id = 0;
                IReadOnlyList<XlsbGeneratedPart> parts = Array.Empty<XlsbGeneratedPart>();
                bool written = XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.PivotTable, null, () => {
                    id = entries.Children(OfficeXmlNamespaces.SpreadsheetML, "pivotCache").ToList()
                        .Where(entry => entry.Attribute(OfficeXmlNamespaces.Relationships, "id") == relationshipId).Select(static entry => entry.UInt32Attribute("cacheId")).FirstOrDefault()
                        ?? throw new NotSupportedException("Native XLSB generation does not support a pivot cache that only slicers use.");
                    if (sourceName != null && source!.IsUnedited(part)) return;
                    if (sourceName == null && unread.Contains(id)) {
                        throw new NotSupportedException($"Native XLSB rewriting cannot add a pivot cache with the number {id}, which a cache that could not be read already has.");
                    }
                    parts = Encode(part, document.DateSystem, names, Math.Max(1, maximumBytes - table.Size), source, sourceName, sourceWorkbook, cancellationToken);
                });
                if (written || sourceName != null) table._caches.Add(new Cache(part, sourceName ?? parts[0].PartName, id, parts, sourceName == null));
            }
            return table;
        }

        private static IReadOnlyList<XlsbGeneratedPart> Encode(ExcelPartRef part, ExcelDateSystem dates, XlsbPartNameAllocator names, long maximumBytes,
            XlsbRewriteParts? source, string? sourceName, XlsbWorkbook? sourceWorkbook, CancellationToken cancellationToken) {
            if (sourceName != null) RequireComplete(sourceWorkbook!, sourceName);
            byte[] markup = ReadMarkup(part);
            string name = sourceName ?? names.Next("xl/pivotCache/pivotCacheDefinition", ".bin");
            var definition = new XlsbGeneratedPart(name, XlsbPivotCacheCodec.DefinitionContentType, XlsbPivotCacheCodec.WriteDefinition(markup, dates, maximumBytes));
            var parts = new List<XlsbGeneratedPart> { definition };
            foreach (var (id, child) in part.Parts) {
                if (child.Kind != ExcelPartKind.PivotCacheRecords || parts.Count != 1) throw new NotSupportedException("Native XLSB generation supports no parts of a pivot cache besides its records.");
                string recordsName = source != null && source.TryGetSourceName(child, out string found) ? found : names.Next("xl/pivotCache/pivotCacheRecords", ".bin");
                using var records = new MemoryStream(ReadMarkup(child), writable: false);
                parts.Add(new XlsbGeneratedPart(recordsName, XlsbPivotCacheCodec.RecordsContentType, XlsbPivotCacheCodec.WriteRecords(records, markup, Math.Max(1, maximumBytes - definition.Content.LongLength), cancellationToken)));
                definition.Relationships.Add(new XlsbPackageRelationship(id, XlsbPivotCacheCodec.RecordsRelationshipType,
                    XlsbWorksheetPackageParts.RelativeTarget(name, recordsName), isExternal: false));
            }
            foreach (var (id, type, target) in part.ExternalRelationships()) {
                definition.Relationships.Add(new XlsbPackageRelationship(id, OfficeXmlNamespaces.NormalizeRelationshipType(type), ExcelPartRef.TargetText(target), isExternal: true));
            }
            string? recordsId = XlsbWorksheetMarkup.Parse(markup).Attribute(OfficeXmlNamespaces.Relationships, "id");
            if (recordsId != null && !definition.Relationships.Exists(relationship => relationship.Id == recordsId)) throw new NotSupportedException("A pivot cache names records that the workbook does not have.");
            return parts;
        }

        /// <summary>The markup of a pivot, slicer or timeline part with edits that are not in the package yet.</summary>
        internal static byte[] ReadMarkup(ExcelPartRef part) {
            if (part.ReadLoadedPivotRootForSave() is not { } root) return part.ReadAllBytes();
            using var output = new MemoryStream();
            root.Write(output);
            return output.ToArray();
        }

        private static void RequireComplete(XlsbWorkbook source, string partName) {
            if (source.PartiallyDecodedParts.Contains(partName)) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.PivotTable, null, $"Native XLSB rewriting cannot keep the settings of newer Excel versions in the changed pivot part '{partName}'.");
            }
        }

        #region Workbook

        /// <summary>Adds the cache parts to a new package and returns the records that list them.</summary>
        internal IReadOnlyList<XlsbGeneratedRecord> AppendParts(XlsbWorksheetPackageParts parts) {
            var entries = new List<(uint Id, string RelationshipId)>();
            foreach (Cache cache in _caches) {
                foreach (XlsbGeneratedPart part in cache.Parts) parts.AddPart(part);
                entries.Add((cache.Id, parts.AddRelationship(XlsbPivotCacheCodec.DefinitionRelationshipType, cache.PartName)));
            }
            return entries.Count == 0 ? Array.Empty<XlsbGeneratedRecord>() : Collection(entries).ToArray();
        }

        /// <summary>Writes the changed and new caches of a loaded workbook, removes deleted ones, and returns the workbook part that lists them.</summary>
        internal byte[] Rewrite(XlsbRewriteParts package, XlsbWorkbook source, string workbookPart, byte[] workbook, long maximumBytes) {
            var kept = new HashSet<string>(_caches.Select(static cache => cache.PartName), StringComparer.OrdinalIgnoreCase);
            XlsbPivotCache[] removedCaches = source.PivotCaches.Where(cache => !kept.Contains(cache.PartName)).ToArray();
            if (removedCaches.Length != 0 && !XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.PivotTable, null, () => RequireNoFilterControls(package, workbookPart))) removedCaches = Array.Empty<XlsbPivotCache>();
            string[] removed = source.PivotCacheIds.Where(item => removedCaches.Any(cache => cache.Id == item.Id)).Select(static item => item.RelationshipId).ToArray();
            if (removed.Length == 0 && _caches.All(static cache => cache.Parts.Count == 0)) return workbook;
            XlsbWorksheetPackageParts parts = package.Open(workbookPart, removed);
            var added = new List<(uint Id, string RelationshipId)>();
            foreach (Cache cache in _caches) {
                foreach (XlsbGeneratedPart part in cache.Parts) parts.AddPart(part);
                if (cache.IsNew) added.Add((cache.Id, parts.AddRelationship(XlsbPivotCacheCodec.DefinitionRelationshipType, cache.PartName)));
            }
            package.Commit(parts, removed);
            return removed.Length == 0 && added.Count == 0 ? workbook : RewriteList(workbook, source.PivotCacheIds.Where(item => !removed.Contains(item.RelationshipId)).Concat(added).ToArray(), maximumBytes);
        }

        private static byte[] RewriteList(byte[] workbook, IReadOnlyCollection<(uint Id, string RelationshipId)> entries, long maximumBytes) {
            using var input = new MemoryStream(workbook, writable: false);
            List<XlsbRecord> records = XlsbRecordReader.ReadAll(input).Where(static record => record.Type is < BrtBeginPivotCacheIDs or > BrtEndPivotCacheID).ToList();
            int after = records.FindLastIndex(static record => Array.IndexOf(Preceding, record.Type) >= 0);
            if (after < 0) throw new InvalidDataException("The native XLSB workbook has no insertion point for pivot caches.");
            using var output = new ExcelMemoryLimitStream(maximumBytes);
            for (int index = 0; index < records.Count; index++) {
                XlsbRecordWriter.Write(output, records[index].Type, records[index].Data);
                if (index != after || entries.Count == 0) continue;
                foreach (XlsbGeneratedRecord record in Collection(entries)) XlsbRecordWriter.Write(output, record.Type, record.Payload);
            }
            return output.ToArray();
        }

        private static IEnumerable<XlsbGeneratedRecord> Collection(IEnumerable<(uint Id, string RelationshipId)> entries) {
            yield return new XlsbGeneratedRecord(BrtBeginPivotCacheIDs, Array.Empty<byte>());
            foreach ((uint id, string relationshipId) in entries) {
                using var payload = new MemoryStream();
                XlsbPayloadWriter.WriteUInt32(payload, id);
                XlsbPayloadWriter.WriteWideString(payload, relationshipId);
                yield return new XlsbGeneratedRecord(BrtBeginPivotCacheID, payload.ToArray());
                yield return new XlsbGeneratedRecord(BrtEndPivotCacheID, Array.Empty<byte>());
            }
            yield return new XlsbGeneratedRecord(BrtEndPivotCacheIDs, Array.Empty<byte>());
        }

        // Slicers and timelines that could not be read stay in their native parts and name the pivot tables they filter.
        private static void RequireNoFilterControls(XlsbRewriteParts package, string workbookPart) {
            if (package.Workbook.HasUndecodedFilterControls && package.RelationshipTypes(workbookPart).Any(static type => FilterControls.Any(control => type.EndsWith(control, StringComparison.Ordinal)))) {
                throw new NotSupportedException("Native XLSB rewriting cannot remove a pivot table from a workbook with slicers or timelines that could not be read; save as .xlsx to retain that change.");
            }
        }

        #endregion

        #region Pivot tables

        /// <summary>Whether the worksheet has the pivot tables it was loaded with, all unedited.</summary>
        internal static bool IsUnchanged(ExcelSheet sheet, XlsbSheet source, XlsbRewriteParts package) {
            ExcelPartRef[] tables = ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Pivot).ToArray();
            return tables.Length == source.PivotTables.Count && tables.All(table => package.TryGetSourceName(table, out string name)
                && source.PivotTables.Exists(item => item.PartName == name) && package.IsUnedited(table));
        }

        /// <summary>Whether the save writes a pivot table. A loaded one stays when its changes can't be written.</summary>
        internal bool Writes(ExcelPartRef table, ExcelSheet sheet, XlsbRewriteParts? source) {
            ExcelPartRef[] children = table.Parts.Select(static pair => pair.Part).ToArray();
            if (children.Length != 1 || !_caches.Exists(cache => cache.Part == children[0])) return false;
            if (source?.TryGetSourceName(table, out _) == true) return true;
            // The save itself reports the loss.
            using ExcelBinaryWriteLoss probe = ExcelBinaryWriteLoss.BeginProbe(sheet.Document, xlsb: true);
            try {
                XlsbPivotTableCodec.Write(ReadMarkup(table), sheet);
                return true;
            } catch (NotSupportedException) {
                return false;
            }
        }

        /// <summary>Checks that the pivot tables a loaded worksheet lost can go.</summary>
        internal static void RequireRemovable(ExcelSheet sheet, XlsbSheet source, XlsbRewriteParts package, string workbookPart) {
            var names = new HashSet<string>(ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Pivot).Select(ReadName), StringComparer.OrdinalIgnoreCase);
            if (source.PivotTables.Exists(table => !names.Contains(table.Name))) RequireNoFilterControls(package, workbookPart);
        }

        internal static void Append(XlsbWorksheetFeatureRecords records, XlsbWorksheetFeatureContext context) {
            foreach (var (id, part) in ExcelPartRef.WorksheetForMetadata(context.Sheet).Parts) {
                if (part.Kind != ExcelPartKind.Pivot) continue;
                XlsbWorksheetPackageParts parts = context.Parts ?? throw new NotSupportedException($"Native XLSB generation cannot add the pivot tables of worksheet '{context.Sheet.Name}'.");
                XlsbRewriteParts? source = parts.Source;
                string? sourceName = source != null && source.TryGetSourceName(part, out string found) ? found : null;
                byte[]? content = sourceName == null ? null : source!.UneditedContent(part, sourceName);
                string? cacheName = null;
                string cacheRelationshipId = string.Empty;
                bool written = XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.PivotTable, context.Sheet, () => {
                    foreach (var (childId, child) in part.Parts) {
                        cacheName = context.PivotCaches?._caches.Find(cache => cache.Part == child)?.PartName;
                        cacheRelationshipId = childId;
                    }
                    if (cacheName == null || part.Parts.Count() != 1) {
                        throw new NotSupportedException($"Native XLSB generation cannot write pivot table '{ReadName(part)}' on worksheet '{context.Sheet.Name}' without its pivot cache.");
                    }
                    if (content != null) return;
                    if (sourceName != null) RequireComplete(source!.Workbook, sourceName);
                    content = XlsbPivotTableCodec.Write(ReadMarkup(part), context.Sheet, context);
                });
                if (!written) {
                    // A changed pivot table that can't be written stays as it was loaded.
                    if (sourceName == null || cacheName == null) continue;
                    content = source!.Workbook.RelatedParts[sourceName].Bytes;
                }
                string name = sourceName ?? parts.Names.Next("xl/pivotTables/pivotTable", ".bin");
                var table = new XlsbGeneratedPart(name, XlsbPivotTableCodec.ContentType, content!);
                table.Relationships.Add(new XlsbPackageRelationship(cacheRelationshipId, XlsbPivotCacheCodec.DefinitionRelationshipType,
                    XlsbWorksheetPackageParts.RelativeTarget(name, cacheName!), isExternal: false));
                parts.AddPart(table);
                parts.AddRelationship(XlsbPivotTableCodec.RelationshipType, name, id);
            }
        }

        /// <summary>The name of the pivot table a part defines.</summary>
        internal static string ReadName(ExcelPartRef part) => XlsbFilterControlMarkup.Text(XlsbWorksheetMarkup.Parse(ReadMarkup(part)), "name") ?? string.Empty;

        #endregion
    }
}
