using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb;

internal static partial class XlsbWorkbookReader {
    /// <summary>Decodes the pivot caches that the workbook lists. One that can't be decoded stays in its native parts.</summary>
    private static void ReadPivotCaches(XlsbPackagePartReader parts, string workbookPartName, IReadOnlyDictionary<string, XlsbPackageRelationship> relationships,
        XlsbImportOptions options, XlsbWorkbook workbook, XlsbRecordReadBudget recordBudget) {
        ExcelDateSystem dates = workbook.Uses1904DateSystem ? ExcelDateSystem.NineteenFour : ExcelDateSystem.NineteenHundred;
        foreach ((uint id, string relationshipId) in workbook.PivotCacheIds) {
            string partName = workbookPartName;
            Decode("pivot cache", workbook, () => partName, () => {
                if (!relationships.TryGetValue(relationshipId, out XlsbPackageRelationship? relationship) || relationship.IsExternal || relationship.Type != XlsbPivotCacheCodec.DefinitionRelationshipType) {
                    throw new InvalidDataException($"the relationship '{relationshipId}' is missing or of another type.");
                }
                partName = XlsbPackagePartReader.ResolveTarget(workbookPartName, relationship.Target);
                byte[] native = parts.ReadPart(partName, options.CancellationToken);
                byte[] definition = XlsbPivotCacheCodec.ReadDefinition(ReadRecords(native, options, recordBudget), dates, options, out int skipped);
                IReadOnlyDictionary<string, XlsbPackageRelationship> related = parts.ReadRelationships(partName, options.CancellationToken);
                var cache = new XlsbPivotCache(id, partName, definition);
                XlsbPackageRelationship? records = related.Values.FirstOrDefault(static item => !item.IsExternal);
                byte[]? nativeRecords = null;
                if (records != null) {
                    if (related.Values.Count(static item => !item.IsExternal) != 1 || !records.Type.EndsWith("/pivotCacheRecords", StringComparison.Ordinal)) {
                        throw new InvalidDataException("it has other parts than its records.");
                    }
                    cache.RecordsPartName = XlsbPackagePartReader.ResolveTarget(partName, records.Target);
                    cache.RecordsRelationshipId = records.Id;
                    nativeRecords = parts.ReadPart(cache.RecordsPartName, options.CancellationToken);
                    cache.Records = XlsbPivotCacheCodec.ReadRecords(ReadRecords(nativeRecords, options, recordBudget), definition, options);
                }
                AddRelatedPart(parts, workbook, partName, native, related, options);
                if (nativeRecords != null) AddRelatedPart(parts, workbook, cache.RecordsPartName!, nativeRecords, new Dictionary<string, XlsbPackageRelationship>(), options);
                workbook.PivotCaches.Add(cache);
                ReportSkippedPivotContent(workbook, partName, skipped);
            });
        }
    }

    private static void ReadPivotTables(XlsbPackagePartReader parts, XlsbSheet sheet, XlsbImportOptions options, XlsbWorkbook workbook, XlsbRecordReadBudget recordBudget) {
        foreach (XlsbPackageRelationship relationship in sheet.Relationships.Values) {
            if (relationship.Type != XlsbPivotTableCodec.RelationshipType || relationship.IsExternal) continue;
            string partName = XlsbPackagePartReader.ResolveTarget(sheet.PartName!, relationship.Target);
            Decode("pivot table", workbook, () => partName, () => {
                IReadOnlyDictionary<string, XlsbPackageRelationship> related = parts.ReadRelationships(partName, options.CancellationToken);
                if (related.Count != 1 || related.Values.First() is not { IsExternal: false } link || link.Type != XlsbPivotCacheCodec.DefinitionRelationshipType) {
                    throw new InvalidDataException("it has no single pivot cache.");
                }
                string cacheName = XlsbPackagePartReader.ResolveTarget(partName, link.Target);
                XlsbPivotCache cache = workbook.PivotCaches.Find(item => string.Equals(item.PartName, cacheName, StringComparison.OrdinalIgnoreCase))
                    ?? throw new InvalidDataException("its pivot cache could not be decoded.");
                byte[] native = parts.ReadPart(partName, options.CancellationToken);
                byte[] definition = XlsbPivotTableCodec.Read(ReadRecords(native, options, recordBudget), options, out int skipped);
                OfficeXmlNode root = XlsbWorksheetMarkup.Parse(definition);
                if (root.UInt32Attribute("cacheId") != cache.Id) throw new InvalidDataException("it names another pivot cache than its relationship.");
                AddRelatedPart(parts, workbook, partName, native, related, options);
                sheet.PivotTables.Add(new XlsbPivotTable(relationship.Id, partName, XlsbFilterControlMarkup.Text(root, "name") ?? string.Empty, definition, cache, link.Id));
                ReportSkippedPivotContent(workbook, partName, skipped);
            });
        }
    }

    private static void Decode(string kind, XlsbWorkbook workbook, Func<string> partName, Action decode) {
        try {
            decode();
        } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException or ArgumentException or System.Xml.XmlException) {
            workbook.AddDiagnostic(new XlsbImportDiagnostic("xlsb-pivot-table-preserved", OfficeDiagnosticSeverity.Warning,
                $"Kept {kind} part '{partName()}' native because it could not be decoded: {exception.Message}", partName()));
        }
    }

    private static void ReportSkippedPivotContent(XlsbWorkbook workbook, string partName, int skipped) {
        if (skipped == 0) return;
        workbook.PartiallyDecodedParts.Add(partName);
        workbook.AddDiagnostic(new XlsbImportDiagnostic("xlsb-pivot-table-partial", OfficeDiagnosticSeverity.Warning,
            $"Projected pivot part '{partName}' while keeping {skipped} settings of newer Excel versions in its native part.", partName));
    }

    private static void AddRelatedPart(XlsbPackagePartReader parts, XlsbWorkbook workbook, string partName, byte[] bytes,
        IReadOnlyDictionary<string, XlsbPackageRelationship> relationships, XlsbImportOptions options) {
        if (workbook.RelatedParts.Count >= options.MaxRelatedParts) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxRelatedParts", options.MaxRelatedParts, message: "The XLSB related-part graph exceeds MaxRelatedParts.");
        workbook.RelatedParts[partName] = new XlsbProjectedPart(parts.GetContentType(partName), bytes, relationships);
    }
}
