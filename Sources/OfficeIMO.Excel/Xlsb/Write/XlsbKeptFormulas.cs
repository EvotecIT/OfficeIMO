using System.IO.Compression;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>
/// Finds what the formulas that a rewrite copies from a loaded workbook refer to. It reads their tokens, so formulas that
/// could not be turned into text count too.
/// </summary>
internal static class XlsbKeptFormulas {
    private const int BrtRowHdr = 0, BrtName = 39, BrtFRTBegin = 35, BrtFRTEnd = 36, BrtArrFmla = 426, BrtShrFmla = 427;
    private const string TableRelationshipSuffix = "/table";

    /// <summary>The one-based positions of the names that kept formulas use, with the position of each name that uses them, or 0 for any other formula.</summary>
    internal static IReadOnlyDictionary<uint, HashSet<uint>> FindNames(ExcelDocument document, XlsbWorkbook source,
        XlsbKeptContent kept, XlsbSourceFormulas sourceFormulas) {
        var result = new Dictionary<uint, HashSet<uint>>();
        Visit(document, source, kept, sourceFormulas, user => (data, offset, length) => XlsbFormulaTokenScanner.Visit(data, offset, length, (_, token, operand) => {
            if (token is not (0x23 or 0x43 or 0x63)) return;
            uint name = XlsbFormulaTokenScanner.ReadUInt32(data, operand);
            if (!result.TryGetValue(name, out HashSet<uint>? users)) result.Add(name, users = new HashSet<uint>());
            users.Add(user);
        }));
        return result;
    }

    /// <summary>The ids of the tables that kept formulas use, those of the names that <paramref name="names"/> keeps included.</summary>
    internal static ISet<uint> FindTables(ExcelDocument document, XlsbWorkbook source, XlsbDefinedNameRewrite names,
        XlsbKeptContent kept, XlsbSourceFormulas sourceFormulas) {
        var result = new HashSet<uint>();
        VisitTokens(document, source, names, kept, sourceFormulas, (data, token, operand) => {
            // PtgList: its second byte, a sheet reference and flags precede the id (MS-XLSB 2.5.98.52).
            if (token == 0x18 && data[operand] == 0x19) result.Add(XlsbFormulaTokenScanner.ReadUInt32(data, operand + 5));
        });
        return result;
    }

    /// <summary>Whether a kept formula uses a column of the table, given by its loaded position. An area counts with its first and last column.</summary>
    internal static bool UseColumns(ExcelDocument document, XlsbWorkbook source, XlsbDefinedNameRewrite names,
        XlsbKeptContent kept, XlsbSourceFormulas sourceFormulas, uint table, ICollection<int> columns) {
        bool found = false;
        VisitTokens(document, source, names, kept, sourceFormulas, (data, token, operand) =>
            found |= XlsbReferenceMap.TryReadColumns(data, token, operand, out uint id, out int first, out int last) && id == table
                && (columns.Contains(first) || columns.Contains(last)));
        return found;
    }

    private static void VisitTokens(ExcelDocument document, XlsbWorkbook source, XlsbDefinedNameRewrite names,
        XlsbKeptContent kept, XlsbSourceFormulas sourceFormulas, Action<byte[], byte, int> visit) =>
        Visit(document, source, kept, sourceFormulas, user => (data, offset, length) => {
            if (user != 0U && names.Replaces((int)user - 1)) return;
            XlsbFormulaTokenScanner.Visit(data, offset, length, (_, token, operand) => visit(data, token, operand));
        });

    private static void Visit(ExcelDocument document, XlsbWorkbook source, XlsbKeptContent kept,
        XlsbSourceFormulas sourceFormulas, Func<uint, XlsbFormulaRecordRebinder.TokenHandler> handler) {
        using var archive = new ZipArchive(new MemoryStream(source.OriginalPackageBytes, writable: false), ZipArchiveMode.Read);
        byte[] Read(string name) => XlsbNativePackageWriter.ReadPart(archive, name, source.MaxPartBytes);
        XlsbCellTextRuns textRuns = XlsbCellTextRuns.ForWorkbook(document, source.Stylesheet);
        XlsbFormulaRecordRebinder.TokenHandler formula = handler(0U), ignore = static (_, _, _) => { };
        foreach (ExcelLegacySheetBindings.Binding binding in document.NativeXlsbPreservation.ReadCurrent(document)) {
            if (binding.Original == null || source.Sheets[binding.Original.NativeIndex] is not { IsChartSheet: false, PartName: { } partName } sheet) continue;
            ExcelSheet current = document.Sheets.First(item => item.Name == binding.Name);
            Dictionary<(int Row, int Column), XlsbCell> cells = sheet.Cells.ToDictionary(static cell => (cell.Row, cell.Column));
            // The text as stored, which the cell extractor compares too: GetFormulaText puts file names in place of link numbers.
            IReadOnlyDictionary<string, string> texts = current.BuildResolvedFormulaTextMap();
            ISet<(int Row, int Column)> unread = XlsbWorksheetCellExtractor.FindKeptUnreadFormulas(document, current, sheet, textRuns);
            bool Stays(XlsbCell cell) => cell.FormulaText == null ? unread.Contains((cell.Row, cell.Column))
                : texts.TryGetValue(ExcelA1.CellReference(cell.Row, cell.Column), out string? text) && sourceFormulas.Matches(cell.FormulaText, text);
            int row = 0, column = 0;
            // An edited collection is written anew, unless the edit has to be left out.
            HashSet<string> replaced = new(XlsbWorksheetFeatureRewritePlan.FormulaFeatures.Where(code =>
                !kept.Contains(current.Name, code) && XlsbWorksheetFeatureRewritePlan.IsChanged(XlsbWorksheetMarkup.Root(current), sheet, code)), StringComparer.Ordinal);
            int futureDepth = 0, futureKind = 0;
            XlsbFormulaRecordRebinder.Visit(Read(partName), record => {
                if (record.Type == BrtFRTBegin && futureDepth++ == 0) futureKind = 0;
                else if (futureDepth != 0 && futureKind == 0) futureKind = record.Type;
                if (record.Type == BrtFRTEnd) futureDepth--;
                if (XlsbWorksheetFeatureRewritePlan.FeatureOf(futureDepth != 0 ? futureKind : record.Type) is { } feature && replaced.Contains(feature)) return ignore;
                switch (record.Type) {
                    case BrtRowHdr:
                        row = checked((int)XlsbFormulaTokenScanner.ReadUInt32(record.Data, 0)) + 1;
                        return ignore;
                    case >= 8 and <= 11:
                        column = checked((int)XlsbFormulaTokenScanner.ReadUInt32(record.Data, 0)) + 1;
                        return cells.TryGetValue((row, column), out XlsbCell? cell) && !Stays(cell) ? ignore : formula;
                    case BrtArrFmla or BrtShrFmla:
                        // The formula of a group stays while one of its cells does.
                        XlsbCellRange range = new XlsbFormulaGroup(record.Type, record.Data, row, column).Range;
                        return cells.Values.Any(cell => cell.FormulaPayloadBytes != null && cell.Row >= range.FirstRow && cell.Row <= range.LastRow
                            && cell.Column >= range.FirstColumn && cell.Column <= range.LastColumn && Stays(cell)) ? formula : ignore;
                    default:
                        return formula;
                }
            });

            // A changed table is written anew like the other content.
            var keptTables = new HashSet<string>(XlsbWorksheetTableProjector.Pair(current, sheet)
                .Where(static pair => XlsbProjectionXmlComparer.SameContent(pair.Part.Root, pair.Source.Definition)).Select(static pair => pair.Source.RelationshipId), StringComparer.Ordinal);
            foreach (XlsbPackageRelationship relationship in sheet.Relationships.Values) {
                if (relationship.IsExternal || !relationship.Type.EndsWith(TableRelationshipSuffix, StringComparison.Ordinal)
                    || !sheet.HasUnreadableTables && !kept.Contains(current.Name, XlsbWriteLoss.Codes.Table) && !keptTables.Contains(relationship.Id)) continue;
                XlsbFormulaRecordRebinder.Visit(Read(XlsbPackagePartReader.ResolveTarget(partName, relationship.Target)), _ => formula);
            }
        }

        if (!XlsbPackageDetector.TryFindWorkbookPart(archive, out string? workbookPart)) return;
        uint name = 0;
        XlsbFormulaRecordRebinder.Visit(Read(workbookPart!), record => record.Type == BrtName ? handler(++name) : ignore);
    }
}
