using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Write;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using System.Globalization;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Creates the bounded cell mutation plan used by the preservation-aware XLSB rewriter.</summary>
    internal static partial class XlsbWorksheetCellExtractor {
        internal static IReadOnlyList<XlsbWriteCell> Extract(
            ExcelDocument document,
            ExcelSheet sheet,
            XlsbSheet sourceSheet,
            int availableCellFormatCount, XlsbRichValueTable richValues, IXlsbFormulaEncodingContext? formulas = null, XlsbCellTextRuns? textRuns = null,
            uint dynamicArrayIndex = 0U, XlsbRichTextFontTable? richText = null) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(sourceSheet);

            ThrowIfUnsupportedWorksheetMutation(sheet, sourceSheet);
            return ExtractCore(document, sheet, sourceSheet, availableCellFormatCount, richValues, formulas, richText, textRuns, dynamicArrayIndex);
        }

        internal static IReadOnlyList<XlsbWriteCell> ExtractNew(
            ExcelDocument document,
            ExcelSheet sheet, XlsbRichValueTable richValues, IXlsbFormulaEncodingContext? formulas = null, XlsbRichTextFontTable? richText = null,
            XlsbCellTextRuns? textRuns = null, uint dynamicArrayIndex = Biff12.XlsbCellMetadata.CreatedIndex) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(sheet);

            ThrowIfUnsupportedNewWorksheetContent(sheet);
            return ExtractCore(document, sheet, sourceSheet: null, availableCellFormatCount: null, richValues, formulas, richText, textRuns, dynamicArrayIndex);
        }

        private static IReadOnlyList<XlsbWriteCell> ExtractCore(
            ExcelDocument document,
            ExcelSheet sheet,
            XlsbSheet? sourceSheet,
            int? availableCellFormatCount, XlsbRichValueTable richValues, IXlsbFormulaEncodingContext? formulas, XlsbRichTextFontTable? richText = null,
            XlsbCellTextRuns? textRuns = null, uint dynamicArrayIndex = 0U) {
            textRuns ??= richText?.TextRuns ?? XlsbCellTextRuns.ForWorkbook(document);
            var sourceCells = sourceSheet?.Cells.ToDictionary(cell => (cell.Row, cell.Column))
                ?? new Dictionary<(int Row, int Column), XlsbCell>();
            var visitedSourceCells = new HashSet<(int Row, int Column)>();
            // No unreadable formula was left when the cells moved, so a cell that looks like the result of one is another cell.
            bool unreadReplaced = sourceSheet != null && document.MovedXlsbCellsWithoutUnreadableFormulas(sheet);
            var result = new List<XlsbWriteCell>();
            IReadOnlyDictionary<string, string> resolvedFormulaTexts = sheet.BuildResolvedFormulaTextMap();
            ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
            foreach (ExcelGridRow row in grid.Rows) {
                uint sequentialRow = row.RowIndex ?? 0U;
                int sequentialColumn = 1;
                foreach (ExcelSavedCell source in ExcelSavedCell.Read(row)) {
                    var cell = new CellMarkup(source);
                    ReadCellPosition(source, sequentialRow, sequentialColumn, out int cellRow, out int cellColumn);
                    if (cellRow <= 0 || cellRow > 1_048_576 || cellColumn <= 0 || cellColumn > 16_384) {
                        throw new NotSupportedException($"Native XLSB rewriting cannot encode invalid cell reference '{cell.Reference}'.");
                    }

                    sourceCells.TryGetValue((cellRow, cellColumn), out XlsbCell? sourceCell);
                    if (sourceCell != null) visitedSourceCells.Add((cellRow, cellColumn));
                    uint styleIndex = ResolveStyleIndex(
                        cell,
                        sourceCell,
                        sheet.Name,
                        cellRow,
                        cellColumn,
                        allowNewStyles: sourceSheet == null,
                        availableCellFormatCount);
                    uint? valueMetadata = source.IsStored ? null : XlsbWorkbookMarkup.ReadUInt32(source.Markup, "vm");
                    if (sourceCell != null
                        && richValues.Matches(sourceCell, valueMetadata)
                        && !(unreadReplaced && sourceCell.FormulaBytes != null && sourceCell.FormulaText == null)
                        && CellMatchesSource(sheet, cell, sourceCell, resolvedFormulaTexts, formulas, textRuns)) {
                        var preserved = XlsbWriteCell.PreserveSource(sourceCell, styleIndex);
                        if (richValues.Renumbers && sourceCell.RichValueIndex != 0U) {
                            preserved.ReplacesValueMetadata = true;
                            preserved.ValueMetadataIndex = richValues.GetBlock(valueMetadata, isError: true);
                        }
                        result.Add(formulas?.RebindSourceCell(preserved) ?? preserved);
                        sequentialColumn = cellColumn + 1;
                        continue;
                    }

                    XlsbWriteCell? writeCell = ConvertCell(
                        document,
                        sheet,
                        cell,
                        sourceCell,
                        cellRow,
                        cellColumn,
                        styleIndex,
                        resolvedFormulaTexts, formulas, richText, textRuns);
                    if (writeCell != null) writeCell.ValueMetadataIndex = richValues.GetBlock(valueMetadata, writeCell.Kind is XlsbWriteCellKind.Error or XlsbWriteCellKind.FormulaError);
                    if (writeCell != null) result.Add(writeCell);
                    sequentialColumn = cellColumn + 1;
                }
            }

            if (sourceSheet != null) {
                // An empty cell with the default format may be left out of the model. A formatted one is there unless it was
                // removed or moved.
                var rows = new HashSet<uint>(grid.Rows.Select(static row => row.RowIndex ?? 0U));
                foreach (XlsbCell sourceCell in sourceSheet.Cells) {
                    if (sourceCell.Kind == XlsbCellValueKind.Blank && sourceCell.FormulaBytes == null && sourceCell.StyleIndex == 0U
                        && rows.Contains((uint)sourceCell.Row)
                        && !visitedSourceCells.Contains((sourceCell.Row, sourceCell.Column))) {
                        result.Add(XlsbWriteCell.PreserveSource(sourceCell));
                    }
                }
            }

            result.Sort(static (left, right) => {
                int row = left.Row.CompareTo(right.Row);
                return row != 0 ? row : left.Column.CompareTo(right.Column);
            });
            return ApplyArrayFormulaGroups(document, sheet, grid, result, formulas, dynamicArrayIndex).AsReadOnly();
        }

        // Worksheet parts that a feature writer encodes or that the rewrite validates separately: the DrawingML
        // drawing graph (XlsbWorksheetDrawingWriter, XlsbWorksheetDrawingPlan).
        private static void ThrowIfUnsupportedNewWorksheetContent(ExcelSheet sheet) {
            string? unsupportedPart = XlsbWorksheetContent.FindUnsupportedPart(sheet, "relationship-backed content");
            if (unsupportedPart != null) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.WorksheetPart, sheet,
                    $"Native XLSB generation does not yet support {unsupportedPart} on worksheet '{sheet.Name}'.");
            }

            foreach (string unsupported in XlsbWorksheetContent.FindAllUnsupported(sheet.WorksheetMetadataRoot)) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.WorksheetElement, sheet,
                    $"Native XLSB generation does not yet support worksheet metadata '{unsupported}' on worksheet '{sheet.Name}'.");
            }
        }

        private static void ThrowIfUnsupportedWorksheetMutation(ExcelSheet sheet, XlsbSheet sourceSheet) {
            // Comments and their VML drawing are compared with the source by XlsbWorksheetCommentRewrite.
            // The rewrite copies everything outside the cell table from the source, so a change it can't carry is left out
            // and the source keeps that content.
            string? unsupportedPart = XlsbWorksheetContent.FindUnsupportedPart(sheet, "relationship-backed worksheet content",
                sourceSheet.HasOtherLegacyDrawing || sourceSheet.Comments?.VmlPartName != null);
            if (unsupportedPart != null) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.WorksheetPart, sheet,
                    $"Native XLSB rewriting currently cannot modify {unsupportedPart} on worksheet '{sheet.Name}'; save as .xlsx to retain that change.");
            }
            string? unsupported = XlsbWorksheetContent.FindUnsupported(sheet);
            if (unsupported != null) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.WorksheetElement, sheet,
                    $"Native XLSB rewriting cannot write worksheet metadata '{unsupported}' on worksheet '{sheet.Name}'; save as .xlsx to retain that change.");
            }
        }

        /// <summary>
        /// The cells whose formula could not be read and that still show what was loaded, so that the rewrite keeps their
        /// records. The model holds only the last result of such a formula.
        /// </summary>
        internal static ISet<(int Row, int Column)> FindKeptUnreadFormulas(ExcelDocument document, ExcelSheet sheet, XlsbSheet sourceSheet, XlsbCellTextRuns textRuns) {
            var result = new HashSet<(int Row, int Column)>();
            Dictionary<(int Row, int Column), XlsbCell> unread = sourceSheet.Cells
                .Where(static cell => cell.FormulaBytes != null && cell.FormulaText == null)
                .ToDictionary(static cell => (cell.Row, cell.Column));
            if (unread.Count == 0 || document.MovedXlsbCellsWithoutUnreadableFormulas(sheet)) return result;
            IReadOnlyDictionary<string, string> formulaTexts = sheet.BuildResolvedFormulaTextMap();
            foreach (ExcelGridRow row in sheet.GetOrCreateSheetData().Rows) {
                int column = 1;
                foreach (ExcelSavedCell source in ExcelSavedCell.Read(row)) {
                    var cell = new CellMarkup(source);
                    ReadCellPosition(source, row.RowIndex ?? 0U, column, out int cellRow, out int cellColumn);
                    column = cellColumn + 1;
                    if (unread.TryGetValue((cellRow, cellColumn), out XlsbCell? loaded)
                        && CellMatchesSource(sheet, cell, loaded, formulaTexts, formulas: null, textRuns)) result.Add((cellRow, cellColumn));
                }
            }
            return result;
        }

        private static XlsbWriteCell? ConvertCell(
            ExcelDocument document,
            ExcelSheet sheet,
            CellMarkup cell,
            XlsbCell? sourceCell,
            int row,
            int column,
            uint styleIndex,
            IReadOnlyDictionary<string, string> resolvedFormulaTexts, IXlsbFormulaEncodingContext? formulas,
            XlsbRichTextFontTable? richText, XlsbCellTextRuns textRuns) {
            if (cell.Formula.Exists) {
                // A formula the save leaves out keeps its cached result as a plain value.
                XlsbWriteCell? formulaCell = ConvertFormulaCell(document, sheet, cell, sourceCell, row, column, styleIndex, resolvedFormulaTexts, formulas, textRuns);
                if (formulaCell != null) return formulaCell;
            }

            if (cell.Source.TryGetStoredNumber(out double storedNumber)) {
                return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.Number, storedNumber);
            }

            string? dataType = cell.DataType;
            string rawValue = cell.ValueText;
            if (dataType == "b") {
                return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.Boolean, rawValue == "1" || rawValue.Equals("true", StringComparison.OrdinalIgnoreCase));
            }

            if (dataType == "e") {
                return TryGetErrorCode(sheet, rawValue, row, column, out byte errorCode)
                    ? new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.Error, errorCode)
                    : new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.Blank, null);
            }

            if (dataType == "d") {
                if (!ExcelIsoDateText.TryGetSerial(rawValue, document.DateSystem, out double serial)) {
                    XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.CellValue, sheet,
                        $"Native XLSB rewriting cannot encode date value '{rawValue}' at {sheet.Name}!{ToAddress(row, column)}.", ToAddress(row, column));
                    return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.Blank, null);
                }

                return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.Number, serial);
            }

            if ((dataType == "n" || dataType == null)
                && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) {
                return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.Number, number);
            }

            if (dataType == "s"
                || dataType == "inlineStr"
                || dataType == "str"
                || !string.IsNullOrEmpty(rawValue)) {
                string text = textRuns.ReadText(sheet, cell.Source, dataType, rawValue);
                EnsureCellTextLength(text, row, column);
                if (richText == null && textRuns.HasFormattedRuns(cell.Source)) {
                    throw new NotSupportedException($"Native XLSB rewriting cannot add rich text runs at {sheet.Name}!{ToAddress(row, column)}; save as .xlsx to retain that change.");
                }
                return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.Text, text) {
                    TextRuns = richText?.CreateRuns(cell.Source, styleIndex, text)
                };
            }

            // Preserve native source cells and intentional styled blanks, including
            // tabular missing cells carrying the explicit default format.
            return sourceCell != null || cell.StyleIndex.HasValue
                ? new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.Blank, null)
                : null;
        }

        private static XlsbWriteCell? ConvertFormulaCell(
            ExcelDocument document,
            ExcelSheet sheet,
            CellMarkup cell,
            XlsbCell? sourceCell,
            int row,
            int column,
            uint styleIndex,
            IReadOnlyDictionary<string, string> resolvedFormulaTexts, IXlsbFormulaEncodingContext? formulas,
            XlsbCellTextRuns textRuns) {
            string formulaText = GetResolvedFormulaText(cell, resolvedFormulaTexts);
            byte[] formulaPayload;
            bool unchanged = sourceCell?.FormulaBytes != null
                && !string.IsNullOrWhiteSpace(sourceCell.FormulaText)
                && MatchesSource(formulas, sourceCell.FormulaText, formulaText);
            if (unchanged) {
                formulaPayload = sourceCell!.FormulaPayloadBytes
                    ?? throw new InvalidDataException($"The preserved XLSB formula at {ToAddress(row, column)} has no complete formula payload.");
                formulaPayload = formulas?.RebindSourceFormula(formulaPayload) ?? formulaPayload;
            } else {
                string? reason;
                bool encoded = formulas == null ? XlsbFormulaEncoder.TryEncode(formulaText, out formulaPayload, out reason)
                    : formulas.TryEncode(formulaText, sheet.Name, out formulaPayload, out reason);
                if (!encoded) {
                    XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.Formula, sheet,
                        $"Native XLSB generation cannot encode formula '{formulaText}' at {sheet.Name}!{ToAddress(row, column)}. {reason}", ToAddress(row, column));
                    return null;
                }
            }

            if (XlsbWorkbookMarkup.ReadBoolean(cell.Formula, "ca") == true && !unchanged) { formulaPayload = (byte[])formulaPayload.Clone(); formulaPayload[0] |= 2; }
            // A value element without text or a type is no result either.
            if (!cell.HasInlineString && (!cell.HasValue || cell.DataType is null or "n" && string.IsNullOrWhiteSpace(cell.ValueText))) {
                formulaPayload = (byte[])formulaPayload.Clone(); formulaPayload[0] |= 2;
                return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.FormulaText, string.Empty, formulaPayload);
            }

            string? dataType = cell.DataType;
            string rawValue = cell.ValueText;
            if (dataType == "b") {
                return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.FormulaBoolean, rawValue == "1" || rawValue.Equals("true", StringComparison.OrdinalIgnoreCase), formulaPayload);
            }

            if (dataType == "e") {
                if (TryGetErrorCode(sheet, rawValue, row, column, out byte errorCode)) {
                    return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.FormulaError, errorCode, formulaPayload);
                }
                // Without its cached error, the formula recalculates when the workbook opens.
                formulaPayload = (byte[])formulaPayload.Clone(); formulaPayload[0] |= 2;
                return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.FormulaText, string.Empty, formulaPayload);
            }

            if (dataType == "s" || dataType == "inlineStr" || dataType == "str") {
                string text = textRuns.ReadText(sheet, cell.Source, dataType, rawValue);
                EnsureCellTextLength(text, row, column);
                return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.FormulaText, text, formulaPayload);
            }

            if (dataType == "d"
                && ExcelIsoDateText.TryGetSerial(rawValue, document.DateSystem, out double serial)) {
                return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.FormulaNumber, serial, formulaPayload);
            }

            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParseFinite(rawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) {
                // BrtFmlaNum holds an Xnum, which has no negative zero.
                return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.FormulaNumber, number == 0D ? 0D : number, formulaPayload);
            }

            return new XlsbWriteCell(row, column, styleIndex, XlsbWriteCellKind.FormulaNumber, 0D, formulaPayload);
        }

        private static bool MatchesSource(IXlsbFormulaEncodingContext? formulas, string? source, string? current) =>
            formulas?.MatchesSource(source, current) ?? string.Equals(source, current, StringComparison.Ordinal);

        private static string GetResolvedFormulaText(
            CellMarkup cell,
            IReadOnlyDictionary<string, string> resolvedFormulaTexts) {
            string? reference = cell.Reference;
            return reference != null && resolvedFormulaTexts.TryGetValue(reference, out string? formulaText)
                ? formulaText
                : cell.Formula.InnerText;
        }

        private static bool CellMatchesSource(
            ExcelSheet sheet,
            CellMarkup cell,
            XlsbCell sourceCell,
            IReadOnlyDictionary<string, string> resolvedFormulaTexts,
            IXlsbFormulaEncodingContext? formulas,
            XlsbCellTextRuns textRuns) {
            string? currentFormula = cell.Formula.IsNone
                ? null
                : GetResolvedFormulaText(cell, resolvedFormulaTexts);
            if (sourceCell.FormulaBytes != null) {
                if (sourceCell.FormulaText == null) {
                    if (currentFormula != null) return false;
                } else if (!MatchesSource(formulas, sourceCell.FormulaText, currentFormula)) {
                    return false;
                }
            } else if (currentFormula != null) {
                return false;
            }

            string rawValue = cell.ValueText;
            if (sourceCell.AwaitsCalculation && currentFormula != null && cell.DataType is null or "n") {
                return rawValue.Length == 0 && !cell.HasInlineString;
            }
            // The same stored value means something else in another type, such as 5 and the fifth shared string.
            bool sameType = sourceCell.Kind switch {
                XlsbCellValueKind.Number => cell.DataType is null or "n",
                XlsbCellValueKind.Boolean => cell.DataType == "b",
                XlsbCellValueKind.Error => cell.DataType == "e",
                XlsbCellValueKind.Text => cell.DataType is "s" or "str" or "inlineStr",
                _ => true
            };
            if (!sameType) return false;
            switch (sourceCell.Kind) {
                case XlsbCellValueKind.Blank:
                    return string.IsNullOrEmpty(rawValue)
                        && !cell.HasInlineString;
                case XlsbCellValueKind.Number:
                    return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                        && sourceCell.Value is double sourceNumber
                        && number.Equals(sourceNumber);
                case XlsbCellValueKind.Text:
                    // Equal text with added, changed or removed runs is an edit, so the source record is not kept.
                    return string.Equals(textRuns.ReadText(sheet, cell.Source, cell.DataType, rawValue), sourceCell.Value as string ?? string.Empty, StringComparison.Ordinal)
                        && (sourceCell.FormulaBytes != null || textRuns.MatchesSource(cell.Source, sourceCell));
                case XlsbCellValueKind.Boolean:
                    bool value = rawValue == "1" || rawValue.Equals("true", StringComparison.OrdinalIgnoreCase);
                    return sourceCell.Value is bool sourceBoolean && value == sourceBoolean;
                case XlsbCellValueKind.Error:
                    return string.Equals(rawValue, sourceCell.Value as string, StringComparison.Ordinal);
                default:
                    return false;
            }
        }

        private static uint ResolveStyleIndex(
            CellMarkup cell,
            XlsbCell? sourceCell,
            string sheetName,
            int row,
            int column,
            bool allowNewStyles,
            int? availableCellFormatCount) {
            uint current = cell.StyleIndex ?? 0U;
            if (sourceCell != null) {
                if (current != sourceCell.StyleIndex
                    && (!availableCellFormatCount.HasValue || current >= availableCellFormatCount.Value)) {
                    // The save left the new formatting out and kept the source stylesheet, so the cell keeps its source format.
                    if (XlsbWriteLoss.Omits(null, XlsbWriteLoss.Codes.Style)) return sourceCell.StyleIndex;
                    throw new NotSupportedException($"Native XLSB rewriting cannot apply unavailable style index {current} to cell {sheetName}!{ToAddress(row, column)}.");
                }

                return current;
            }

            if (current != 0
                && !allowNewStyles
                && (!availableCellFormatCount.HasValue || current >= availableCellFormatCount.Value)) {
                if (XlsbWriteLoss.Omits(null, XlsbWriteLoss.Codes.Style)) return 0U;
                throw new NotSupportedException($"Native XLSB rewriting cannot add cell {sheetName}!{ToAddress(row, column)} with unavailable style index {current}.");
            }

            return current;
        }

        private readonly struct CellMarkup {
            internal CellMarkup(ExcelSavedCell source) => Source = source;

            internal ExcelSavedCell Source { get; }
            internal string? Reference => Source.Reference;
            internal string? DataType => XlsbCellTextRuns.ReadCellType(Source);
            internal uint? StyleIndex => Source.IsStored ? Source.StoredStyle : XlsbWorkbookMarkup.ReadUInt32(Source.Markup, "s");
            /// <summary>The formula of the cell. The empty element that Excel writes for the other cells of a volatile spilled result is none.</summary>
            internal OfficeXmlNode Formula {
                get {
                    OfficeXmlNode formula = Source.Formula;
                    return formula.Exists && formula.Attribute("t") is null or "normal" && string.IsNullOrWhiteSpace(formula.InnerText) ? OfficeXmlNode.None : formula;
                }
            }
            internal bool HasValue => Source.HasValue;
            internal string ValueText => Source.ValueText;
            internal bool HasInlineString => Source.HasInlineString;
        }

        private static bool TryGetErrorCode(ExcelSheet sheet, string value, int row, int column, out byte code) {
            if (ExcelErrorCode.TryGetCode(value, out code)) return true;
            XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.CellValue, sheet,
                $"Native XLSB rewriting cannot encode error value '{value}' at {sheet.Name}!{ToAddress(row, column)}.", ToAddress(row, column));
            return false;
        }

        private static void EnsureCellTextLength(string text, int row, int column) {
            if (text.Length > 32_767) {
                throw new NotSupportedException($"Native XLSB rewriting supports at most 32,767 characters in cell {ToAddress(row, column)}.");
            }
        }

        private static void ReadCellPosition(ExcelSavedCell cell, uint fallbackRow, int fallbackColumn, out int row, out int column) {
            if (cell.IsStored) {
                row = cell.Row;
                column = cell.Column;
            } else {
                ParseCellReference(cell.Reference, fallbackRow, fallbackColumn, out row, out column);
            }
        }

        private static void ParseCellReference(string? reference, uint fallbackRow, int fallbackColumn, out int row, out int column) {
            if (string.IsNullOrWhiteSpace(reference)) {
                row = checked((int)fallbackRow);
                column = fallbackColumn;
                return;
            }

            int index = 0;
            int parsedColumn = 0;
            while (index < reference!.Length && char.IsLetter(reference[index])) {
                parsedColumn = checked(parsedColumn * 26 + (char.ToUpperInvariant(reference[index]) - 'A' + 1));
                index++;
            }

            if (index == 0
                || index == reference.Length
                || !int.TryParse(reference.Substring(index), NumberStyles.None, CultureInfo.InvariantCulture, out int parsedRow)) {
                throw new NotSupportedException($"Native XLSB rewriting cannot parse cell reference '{reference}'.");
            }

            row = parsedRow;
            column = parsedColumn;
        }

        private static string ToAddress(int row, int column) {
            int value = column;
            var name = new StringBuilder();
            while (value > 0) {
                value--;
                name.Insert(0, (char)('A' + value % 26));
                value /= 26;
            }

            return name + row.ToString(CultureInfo.InvariantCulture);
        }
    }
}
