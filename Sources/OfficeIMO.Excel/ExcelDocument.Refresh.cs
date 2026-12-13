using OfficeIMO.Excel.OpenXml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const string RefreshPivotCacheRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "pivotCacheDefinition";

        /// <summary>
        /// Enables or disables workbook refresh-on-open metadata for supported workbook data features.
        /// OfficeIMO writes the metadata request; Excel-compatible applications perform the actual refresh on open.
        /// </summary>
        /// <param name="enabled">Whether refresh-on-open should be enabled.</param>
        /// <param name="pivotTables">Update pivot cache definitions.</param>
        /// <param name="connections">Update workbook connection metadata parts.</param>
        /// <param name="savePivotSourceData">Optional pivot cache source-data setting to apply together with the refresh request.</param>
        /// <returns>Counts of metadata entries updated.</returns>
        public ExcelRefreshOnOpenResult SetRefreshOnOpen(
            bool enabled = true,
            bool pivotTables = true,
            bool connections = true,
            bool? savePivotSourceData = null) {
            var counts = Locking.ExecuteWrite(EnsureLock(), () => {
                if (!pivotTables && !connections) return (PivotCaches: 0, Connections: 0);
                if (IsPackageDeferred && !RequiresDeferredMaterialization && FileOpenAccess != FileAccess.Read) {
                    (int PivotCaches, int Connections) edited = default;
                    TryEditOwnedPackage((package, partName) => {
                        edited = RefreshOwnedPackageParts(package, partName, enabled, pivotTables, connections, savePivotSourceData);
                        return edited.PivotCaches != 0 || edited.Connections != 0;
                    }, preserveCalculationChain: true);
                    return edited;
                }

                var connectionChanges = new List<(ExcelPartRef Part, Action Restore, string Updated)>();
                int connectionCount = 0;
                if (connections) {
                    foreach (ExcelPartRef part in EnumerateWorkbookConnectionParts()) {
                        var (original, restore) = CaptureConnectionRefreshMarkup(part);
                        var (count, markup) = SetConnectionRefreshOptions(original, enabled);
                        if (count != 0) connectionChanges.Add((part, restore, markup!));
                        connectionCount += count;
                    }
                }
                var caches = new List<(ExcelPartRef Part, PivotXml.PivotCacheDefinition Definition)>();
                if (pivotTables) {
                    foreach (ExcelPartRef part in AllWorkbookPartsOfKind(ExcelPartKind.PivotCacheDefinition)) {
                        if (part.ReadPivotXml<PivotXml.PivotCacheDefinition>() is { } definition)
                            caches.Add((part, definition));
                    }
                }
                var rollback = new Stack<Action>(connectionChanges.Count + caches.Count);
                try {
                    foreach (var (_, pivot) in caches) {
                        bool? oldRefresh = pivot.RefreshOnLoad, oldSaveData = pivot.SaveData;
                        string? oldId = pivot.Id;
                        uint? oldCount = pivot.RecordCount;
                        rollback.Push(() => {
                            pivot.RefreshOnLoad = oldRefresh;
                            pivot.SaveData = oldSaveData;
                            pivot.Id = oldId;
                            pivot.RecordCount = oldCount;
                            pivot.Save();
                        });
                        SetPivotRefreshOptions(pivot, enabled, savePivotSourceData);
                        pivot.Save();
                    }
                    foreach (var part in connectionChanges) {
                        rollback.Push(part.Restore);
                        part.Part.FeedMetadata(part.Updated);
                    }
                    // Resolve all edges before committing any removals, after every fallible metadata write.
                    if (savePivotSourceData == false) {
                        var removals = caches.Select(cache => (cache.Part, Records: cache.Part.FirstPartOfKind(ExcelPartKind.PivotCacheRecords)))
                            .Where(pair => pair.Records.Exists).ToArray();
                        foreach (var (cache, records) in removals) cache.DeletePart(records);
                    }
                } catch (Exception failure) {
                    var errors = new List<Exception> { failure };
                    foreach (Action restore in rollback) {
                        try {
                            restore();
                        } catch (Exception rollbackFailure) {
                            errors.Add(rollbackFailure);
                        }
                    }
                    if (errors.Count > 1) throw new AggregateException("Workbook refresh settings could not be restored.", errors);
                    throw;
                }
                if (caches.Count != 0 || connectionCount != 0) MarkPackageDirty();
                return (PivotCaches: caches.Count, Connections: connectionCount);
            });
            return new ExcelRefreshOnOpenResult(enabled, counts.PivotCaches, counts.Connections);
        }

        private static (string Markup, Action Restore) CaptureConnectionRefreshMarkup(ExcelPartRef part) {
            if (part.Kind == ExcelPartKind.Connections && part.IsRootLoaded) {
                string markup = ReadConnectionPartText(part);
                return (markup, () => part.FeedMetadata(markup));
            }

            // Preserve the declaration, BOM, and bytes of metadata read from the package.
            using Stream stream = part.OpenRead();
            byte[] bytes = OfficeStreamReader.ReadAllBytes(stream, MaximumWorkbookConnectionMetadataCharacters * 4L + 4);
            using var original = new MemoryStream(bytes, writable: false);
            return (ReadConnectionPartText(original), () => part.RestoreUnloadedMetadata(bytes));
        }

        private static (int PivotCaches, int Connections) RefreshOwnedPackageParts(OfficeOpcEditablePackage package,
            string owner, bool enabled, bool pivotTables, bool connections, bool? savePivotSourceData) {
            int pivots = 0, connectionCount = 0;
            var seen = new HashSet<string>(StringComparer.Ordinal);
            OfficeXmlTree tree = package.GetRelationships(owner);
            var relationships = new OfficeXmlNode(tree, tree.Root);
            foreach (OfficeXmlNode relationship in relationships.Children(OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                string? id = relationship.Attribute("Id");
                if (id == null || string.Equals(relationship.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                string? part = package.GetRelationshipTarget(owner, id);
                if (part == null || !package.PartExists(part) || !seen.Add(part)) continue;

                string? rawType = relationship.Attribute("Type");
                string? type = rawType == null ? null : OfficeXmlNamespaces.NormalizeRelationshipType(rawType);
                if (pivotTables && type == RefreshPivotCacheRelationship) {
                    using var input = new MemoryStream(package.ReadPartBytes(part), writable: false);
                    PivotXml.PivotCacheDefinition? pivot = PivotXml.Element.Read<PivotXml.PivotCacheDefinition>(input, 0);
                    if (pivot == null) continue;
                    SetPivotRefreshOptions(pivot, enabled, savePivotSourceData);
                    using var output = new MemoryStream();
                    pivot.Write(output);
                    package.ReplacePart(part, output.ToArray(), checked((int)output.Length));
                    if (savePivotSourceData == false)
                        ExcelPackage.DeleteRelatedParts(package, part, ExcelPartKind.PivotCacheRecords);
                    pivots++;
                } else if (connections && (type == WorkbookConnectionRelationshipType
                    || package.GetContentType(part)?.IndexOf("connections", StringComparison.OrdinalIgnoreCase) >= 0)) {
                    if (package.TryGetBinaryLength(part, out long length) && length > MaximumWorkbookConnectionMetadataCharacters * 4L)
                        throw new InvalidDataException($"Workbook connection metadata exceeds {MaximumWorkbookConnectionMetadataCharacters} characters.");
                    using var stream = new MemoryStream(package.ReadPartBytes(part), writable: false);
                    using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
                    string original = reader.ReadToEnd();
                    if (original.Length > MaximumWorkbookConnectionMetadataCharacters)
                        throw new InvalidDataException($"Workbook connection metadata exceeds {MaximumWorkbookConnectionMetadataCharacters} characters.");
                    var (count, markup) = SetConnectionRefreshOptions(original, enabled);
                    if (count != 0) {
                        byte[] bytes = Encoding.UTF8.GetBytes(markup!);
                        package.ReplacePart(part, bytes, bytes.Length);
                        connectionCount += count;
                    }
                }
            }
            return (pivots, connectionCount);
        }

        private static void SetPivotRefreshOptions(PivotXml.PivotCacheDefinition pivot, bool enabled, bool? saveData) {
            pivot.RefreshOnLoad = enabled;
            if (saveData.HasValue) pivot.SaveData = saveData.Value;
            if (saveData == false) {
                pivot.Id = null;
                pivot.RecordCount = null;
            }
        }

        private static (int Count, string? Markup) SetConnectionRefreshOptions(string markup, bool enabled) {
            XDocument document = XDocument.Parse(markup, LoadOptions.PreserveWhitespace);
            XElement? root = document.Root;
            if (root == null || root.Name.LocalName != "connections" || root.Name.NamespaceName is not
                ("http://schemas.openxmlformats.org/spreadsheetml/2006/main" or "http://purl.oclc.org/ooxml/spreadsheetml/main" or ""))
                return (0, null);

            int count = 0;
            foreach (XElement connection in root.Elements(root.Name.Namespace + "connection")) {
                connection.SetAttributeValue("refreshOnLoad", enabled ? "1" : "0");
                count++;
            }
            return (count, count == 0 ? null : document.ToString(SaveOptions.DisableFormatting));
        }
    }
}
