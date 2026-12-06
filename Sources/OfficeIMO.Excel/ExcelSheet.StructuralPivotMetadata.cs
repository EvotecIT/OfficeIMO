using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private void RemapShiftedPivotSources(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            foreach (ExcelPartRef cachePart in GetWorkbookPivotCacheDefinitionParts()) {
                PivotXml.WorksheetSource? source = cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.CacheSource?.WorksheetSource;
                if (source != null
                    && string.IsNullOrWhiteSpace(source.Id)
                    && string.Equals(source.Sheet, Name, StringComparison.OrdinalIgnoreCase)
                    && source.Reference is string sourceReference
                    && TryRemapShiftedReferenceListRows(
                        sourceReference,
                        firstAffectedRow,
                        rowDelta,
                        lastDeletedRow,
                        out List<string> remappedSources)) {
                    source.Reference = remappedSources.Count == 0 ? "#REF!" : remappedSources[0];
                    uint? recordCount = null;
                    if (remappedSources.Count > 0
                        && ExcelA1.TryParseRange(
                            remappedSources[0],
                            out int firstRow,
                            out _,
                            out int lastRow,
                            out _)) {
                        recordCount = (uint)Math.Max(0, lastRow - firstRow);
                    }

                    InvalidatePivotCacheAfterStructuralEdit(cachePart, recordCount);
                    continue;
                }

                if (string.IsNullOrWhiteSpace(source?.Id)
                    && source?.Name is string sourceName
                    && IsNamedPivotSourceAffected(sourceName, firstAffectedRow)) {
                    InvalidatePivotCacheAfterStructuralEdit(cachePart, recordCount: null);
                    continue;
                }

                bool consolidationChanged = false;
                foreach (PivotXml.RangeSet rangeSet in cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.CacheSource?
                    .Consolidation?.RangeSets?.Elements<PivotXml.RangeSet>() ?? Enumerable.Empty<PivotXml.RangeSet>()) {
                    if (!string.IsNullOrWhiteSpace(rangeSet.Id)
                        || !string.Equals(rangeSet.Sheet, Name, StringComparison.OrdinalIgnoreCase)
                        || rangeSet.Reference is not string reference
                        || !TryRemapShiftedReferenceListRows(
                            reference,
                            firstAffectedRow,
                            rowDelta,
                            lastDeletedRow,
                            out List<string> remappedReferences)) {
                        continue;
                    }

                    rangeSet.Reference = remappedReferences.Count == 0
                        ? "#REF!"
                        : remappedReferences[0];
                    consolidationChanged = true;
                }

                if (consolidationChanged) {
                    InvalidatePivotCacheAfterStructuralEdit(cachePart, recordCount: null);
                }
            }
        }

        private IEnumerable<ExcelPartRef> GetWorkbookPivotCacheDefinitionParts() =>
            ExcelPartRef.WorksheetParts(_excelDocument)
                .SelectMany(sheet => sheet.PartsOfKind(ExcelPartKind.Pivot))
                .Select(pivot => pivot.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition))
                .Where(cache => cache.Exists)
                .Concat(ExcelPartRef.Workbook(_excelDocument).PartsOfKind(ExcelPartKind.PivotCacheDefinition))
                .Distinct();

        private bool IsNamedPivotSourceAffected(string sourceName, int firstAffectedRow) {
            string? tableRange = GetTableRangeWithoutMaterializing(sourceName);
            if (tableRange != null
                && ExcelA1.TryParseRange(tableRange.Replace("$", string.Empty), out _, out _, out int tableLastRow, out _)) {
                return tableLastRow >= firstAffectedRow;
            }

            if (TryResolveDefinedNameRange(
                    sourceName,
                    currentRow: null,
                    out ExcelSheet sourceSheet,
                    out _,
                    out _,
                    out int namedLastRow,
                    out _)) {
                bool isMutatedSheet = ExcelPartRef.WorksheetForMetadata(sourceSheet) == ExcelPartRef.WorksheetForMetadata(this)
                    || string.Equals(sourceSheet.Name, Name, StringComparison.OrdinalIgnoreCase);
                return isMutatedSheet && namedLastRow >= firstAffectedRow;
            }

            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode names = ExcelPartRef.Workbook(_excelDocument).Root.Child(spreadsheet, "definedNames");
            foreach (OfficeXmlNode name in names.Children(spreadsheet, "definedName")) {
                if (string.Equals(name.Attribute("name"), sourceName, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        internal static void InvalidatePivotCacheAfterStructuralEdit(
            ExcelPartRef cachePart,
            uint? recordCount) {
            PivotXml.PivotCacheDefinition? definition = cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>();
            if (definition == null) {
                return;
            }

            definition.RefreshOnLoad = true;
            definition.SaveData = false;
            if (recordCount.HasValue) {
                definition.RecordCount = recordCount.Value;
            } else {
                definition.RecordCount = 0U;
            }

            ExcelPartRef recordsPart = cachePart.FirstPartOfKind(ExcelPartKind.PivotCacheRecords);
            if (recordsPart.Exists) {
                recordsPart.WritePivotXml(new PivotXml.PivotCacheRecords { Count = 0U }.PreserveExtensionPayload(recordsPart.ReadPivotXml<PivotXml.PivotCacheRecords>()));
            }

            definition.Save();
        }
    }
}
