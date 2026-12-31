using System.Text;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>
/// Refuses a rewrite after rows, columns or cells moved while the source holds content that names cells and that the
/// document model doesn't show. The rewrite copies that content, so it would refer to the wrong cells.
/// </summary>
internal static class XlsbMovedCellCheck {
    private const int BrtFRTBegin = 35, BrtFRTEnd = 36, BrtBeginECParam = 267;
    private const string FormControls = "form controls", NewerContent = "content of a newer Excel version";

    // Records about the cells of their own worksheet.
    private static readonly Dictionary<int, string> OwnCellRecords = new() {
        [XlsbCellMetadata.BrtValueMeta] = "pictures or linked data in cells", [422] = "custom views",
        [554] = "ranges published as web pages", [594] = "smart tags", [638] = "embedded objects",
        [1103] = "protected ranges", [1104] = "protected ranges", [1105] = "ignored errors"
    };

    // Records that can also name the cells of other worksheets.
    private static readonly Dictionary<int, string> AnyCellRecords = new() { [643] = FormControls, [2070] = "add-in content" };

    // Collections whose readers deal with the future records inside them, by begin and end record: views, cells, filter, conditional formatting, sort order, ignored errors.
    private static readonly Dictionary<int, int> ReadCollections = new() { [133] = 134, [145] = 146, [161] = 162, [461] = 462, [530] = 531, [648] = 650 };

    // The first records of the known future-record blocks of a worksheet: conditional formatting, validations, sparklines, slicers, timelines,
    // protected ranges, ignored errors and add-in content. The checks here cover the ones that name cells.
    private static readonly HashSet<int> KnownFutureBlocks = new() { 1135, 1054, 1058, 1079, 2087, 1103, 1104, 1169, 2068 };

    // Parts of a worksheet that name no cells, follow the document model, or have a record that is checked.
    private static readonly HashSet<string> KnownParts = new(StringComparer.Ordinal) {
        "hyperlink", "printerSettings", "xlBinaryIndex", "drawing", "comments", "threadedComment", "vmlDrawing", "image", "table", "pivotTable", "queryTable",
        "customProperty", "slicer", "timeline", "oleObject", "package", "control", "activeXControl", "activeXControlBinary"
    };

    /// <summary>Checks the content of one loaded worksheet, whether its own cells moved or those of another one.</summary>
    internal static void CheckWorksheet(ExcelDocument document, ExcelSheet sheet, XlsbSheet source, XlsbWorkbook workbook, XlsbCellTextRuns textRuns, byte[] part, Func<string, byte[]> readPart) {
        if (source.UnreadAnalysis.Contains(XlsbWorksheetAnalysisCodec.Consolidation)) CheckConsolidatedSheets(document, sheet, workbook, part);
        if (!document.HasMovedXlsbCells(sheet: null)) return;
        bool moved = document.HasMovedXlsbCells(sheet);
        var kept = new List<string>();
        // The text of these formulas is unknown, so their references can't follow the cells of any worksheet.
        if (moved ? document.HasMovedUnreadableXlsbFormulas(sheet) : XlsbWorksheetCellExtractor.FindKeptUnreadFormulas(document, sheet, source, textRuns).Count != 0)
            kept.Add("formulas that could not be read");
        AddRecords(kept, part, moved, workbook);
        if (source.HasUnprojectedConditionalFormatting) kept.Add("conditional formatting");
        foreach (var (element, _, _, _, description) in XlsbWorksheetAnalysisCodec.Collections) {
            // A consolidation can take cells of any worksheet.
            if (source.UnreadAnalysis.Contains(element) && (moved || element == XlsbWorksheetAnalysisCodec.Consolidation)) kept.Add(description);
        }
        if (source.HasUndecodedDataValidations) kept.Add("data validations");
        if (source.HasUnprojectedSparklines) kept.Add("sparklines");
        if (source.HasUnreadableTables) kept.Add("tables that could not be read");
        else if (source.Tables.Values.Any(static table => table.HasUnreadFormula)) kept.Add("table formulas that could not be read");
        if (source.HasOtherLegacyDrawing && (moved || HasLinkedControls(source, readPart))) kept.Add(FormControls);
        if (moved) {
            if (source.HasUnprojectedSortState) kept.Add("a sort order");
            if (source.HasUnprojectedProtectedRanges) kept.Add("protected ranges");
            foreach (XlsbPackageRelationship relationship in source.Relationships.Values) {
                string type = Kind(relationship);
                if (type == "tableSingleCells") kept.Add("cells mapped to XML");
                else if (type == "pivotTable" && !source.PivotTables.Exists(table => table.RelationshipId == relationship.Id)) kept.Add("pivot tables that could not be read");
                else if (!KnownParts.Contains(type)) kept.Add($"a '{type}' part");
            }
        }
        if (kept.Count == 0) return;
        XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.Layout, sheet,
            $"Native XLSB rewriting cannot move cells while worksheet '{sheet.Name}' holds {string.Join(", ", kept.Distinct())} kept as native records, which would refer to the wrong cells.");
    }

    // The sources of a consolidation name their worksheets.
    private static void CheckConsolidatedSheets(ExcelDocument document, ExcelSheet sheet, XlsbWorkbook workbook, byte[] part) {
        string[] sources = ReadRecords(part).Where(static record => record.Type == XlsbWorksheetAnalysisCodec.BrtDRef).Select(static record => Encoding.Unicode.GetString(record.Data)
            + Encoding.Unicode.GetString(record.Data, Math.Min(1, record.Data.Length), Math.Max(0, record.Data.Length - 1))).ToArray();
        if (sources.Length == 0) return;
        var names = new HashSet<string>(document.Sheets.Select(static item => item.Name), StringComparer.OrdinalIgnoreCase);
        XlsbSheet? missing = workbook.Sheets.FirstOrDefault(item => !names.Contains(item.Name) && sources.Any(text => text.IndexOf(item.Name, StringComparison.OrdinalIgnoreCase) >= 0));
        if (missing != null) XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.DataConsolidation, sheet,
            $"Native XLSB rewriting cannot rename or remove worksheet '{missing.Name}' while worksheet '{sheet.Name}' holds a consolidation kept as native records, which names it.");
    }

    /// <summary>Checks the defined names and parts that belong to the workbook.</summary>
    internal static void CheckWorkbook(ExcelDocument document, XlsbWorkbook source, XlsbDefinedNameRewrite names,
        IEnumerable<XlsbPackageRelationship> relationships, Func<XlsbPackageRelationship, byte[]> readTarget) {
        if (!document.HasMovedXlsbCells(sheet: null)) return;
        for (int index = 0; index < source.DefinedNames.Count; index++) {
            XlsbDefinedName name = source.DefinedNames[index];
            if (!string.IsNullOrWhiteSpace(name.FormulaText) || names.Removes(index) || !ReferToCells(name.FormulaTokens, source)) continue;
            XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.DefinedName, null,
                $"Native XLSB rewriting cannot move cells while defined name '{name.Name}' is kept as a native record, which would refer to the wrong cells.");
        }
        if (source.PivotCacheIds.Exists(item => !source.PivotCaches.Exists(cache => cache.Id == item.Id))) Refuse(XlsbWriteLoss.Codes.PivotTable, "a pivot cache that could not be read");
        if (source.Sheets.Any(static sheet => sheet.IsChartSheet && sheet.Relationships.Values.Any(item => Kind(item) == "vmlDrawing" && item.Id != sheet.HeaderPicturesRelationshipId)))
            Refuse(XlsbWriteLoss.Codes.PackagePart, "form controls on a chart sheet");
        foreach (XlsbPackageRelationship relationship in relationships) {
            if (relationship.IsExternal) continue;
            if (Kind(relationship) == "revisionHeaders") Refuse(XlsbWriteLoss.Codes.PackagePart, "the change history of a shared workbook");
            else if (Kind(relationship) == "connections" && HasCellParameter(readTarget(relationship))) Refuse(XlsbWriteLoss.Codes.PackagePart, "a query that takes a value from a cell");
        }

        static void Refuse(string code, string content) => XlsbWriteLoss.OmitOrRefuse(code, null,
            $"Native XLSB rewriting cannot move cells while the workbook holds {content}, which would refer to the wrong cells.");
    }

    private static void AddRecords(List<string> kept, byte[] part, bool moved, XlsbWorkbook workbook) {
        IReadOnlyList<XlsbRecord> records = ReadRecords(part);
        int depth = 0, end = -1;
        for (int index = 0; index < records.Count; index++) {
            int type = records[index].Type;
            // A cell that shows an error such as #SPILL!, a picture or linked data takes it along.
            if (type == XlsbCellMetadata.BrtValueMeta && workbook.FindRichValue(XlsbCellMetadata.ReadBlock(records[index].Data)) != 0U) continue;
            if (AnyCellRecords.TryGetValue(type, out string? name) || moved && OwnCellRecords.TryGetValue(type, out name)) kept.Add(name);
            if (end >= 0) {
                if (type == end) end = -1;
            } else if (depth == 0 && ReadCollections.TryGetValue(type, out int close)) end = close;
            else if (type == BrtFRTBegin) {
                if (depth++ == 0 && index + 1 < records.Count && records[index + 1].Type != BrtFRTEnd && !KnownFutureBlocks.Contains(records[index + 1].Type)) kept.Add(NewerContent);
            } else if (type == BrtFRTEnd) depth--;
        }
    }

    // A button only names its macro. Other controls can take their value, items or picture from cells of any worksheet.
    private static bool HasLinkedControls(XlsbSheet source, Func<string, byte[]> readPart) =>
        source.Relationships.Values.Where(item => !item.IsExternal && Kind(item) == "vmlDrawing" && item.Id != source.HeaderPicturesRelationshipId)
            .Select(item => Encoding.UTF8.GetString(readPart(XlsbPackagePartReader.ResolveTarget(source.PartName!, item.Target))))
            .Any(static markup => new[] { ":FmlaLink", ":FmlaRange", ":FmlaPict", ":FmlaTxbx", ":FmlaGroup" }.Any(element => markup.IndexOf(element, StringComparison.Ordinal) >= 0));

    /// <summary>Whether a formula refers to cells of this workbook. One with unknown tokens might.</summary>
    private static bool ReferToCells(byte[] tokens, XlsbWorkbook source) {
        bool found = false;
        try {
            XlsbFormulaTokenScanner.Visit(tokens, 0, tokens.Length, (_, token, operand) => {
                // PtgRef, PtgArea, PtgMemArea, PtgRefN and PtgAreaN; PtgRef3d and PtgArea3d name the workbook and sheet as well.
                if (token >= 0x20) found |= (token & 0x1F) is 0x04 or 0x05 or 0x06 or 0x0C or 0x0D || (token & 0x1F) is 0x1A or 0x1B && IsOwnSheet(tokens[operand] | tokens[operand + 1] << 8);
            });
        } catch (Exception exception) when (exception is NotSupportedException or InvalidDataException) {
            return true;
        }
        return found;

        bool IsOwnSheet(int index) => index >= source.ExternalSheetReferences.Count || source.ExternalSheetReferences[index].SupportingLinkIndex is var link
            && (link >= source.SelfSupportingLinks.Count || source.SelfSupportingLinks[(int)link]);
    }

    // The first three bits of BrtBeginECParam say where the value comes from; 2 is a cell.
    private static bool HasCellParameter(byte[] connections) {
        using var input = new MemoryStream(connections, writable: false);
        bool found = false;
        while (XlsbRecordReader.TryRead(input, XlsbRecordReader.DefaultMaxRecordBytes, out XlsbRecord record))
            found |= record.Type == BrtBeginECParam && record.Data.Length != 0 && (record.Data[0] & 7) == 2;
        return found;
    }

    private static IReadOnlyList<XlsbRecord> ReadRecords(byte[] part) {
        using var input = new MemoryStream(part, writable: false);
        return XlsbRecordReader.ReadAll(input);
    }

    private static string Kind(XlsbPackageRelationship relationship) => relationship.Type.Substring(relationship.Type.LastIndexOf('/') + 1);
}
