using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private string RewriteAnchoredFormulaReferences(
            string formula,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow,
            string sheetName,
            int anchorRowDelta,
            bool relativeReferencesFollowAnchor,
            int? relativeFormulaAnchorRow = null) {
            if (string.IsNullOrEmpty(formula)) {
                return formula;
            }

            return ExcelFormulaReferenceRewriter.RewriteReferences(formula, match => {
                if (IsFormulaFunctionReferenceToken(formula, match)
                    || !FormulaQualifierTargetsSheet(match.Reference.Qualifier ?? string.Empty, sheetName)) return match.Text;
                if (match.Reference.Kind == ExcelReferenceKind.Cell) {
                    int row = match.Reference.Start.Row;
                    if (!TryMapAnchoredFormulaRow(
                            row,
                            !match.Reference.Start.RowAbsolute,
                            firstAffectedRow,
                            rowDelta,
                            lastDeletedRow,
                            anchorRowDelta,
                            relativeReferencesFollowAnchor,
                            relativeFormulaAnchorRow,
                            out int targetRow)) return "#REF!";
                    return targetRow == row
                        ? match.Text
                        : FormatFormulaReference(match, targetRow, targetRow);
                }
                if (match.Reference.Kind is ExcelReferenceKind.Range or ExcelReferenceKind.WholeRow) {
                    return RewriteAnchoredFormulaRangeReference(
                        match,
                        firstAffectedRow,
                        rowDelta,
                        lastDeletedRow,
                        anchorRowDelta,
                        relativeReferencesFollowAnchor,
                        relativeFormulaAnchorRow);
                }
                return match.Text;
            });
        }

        private bool RewriteAnchoredFormulaText(
            OfficeXmlNode formula,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow,
            int anchorRowDelta,
            bool relativeReferencesFollowAnchor = false,
            int? relativeFormulaAnchorRow = null) {
            string text = formula.InnerText;
            if (text.Length == 0) {
                return false;
            }

            string rewritten = RewriteAnchoredFormulaReferences(
                text,
                firstAffectedRow,
                rowDelta,
                lastDeletedRow,
                Name,
                anchorRowDelta,
                relativeReferencesFollowAnchor,
                relativeFormulaAnchorRow);
            if (string.Equals(text, rewritten, StringComparison.Ordinal)) {
                return false;
            }

            formula.SetInnerText(rewritten);
            return true;
        }

        private static string RewriteAnchoredFormulaRangeReference(
            ExcelFormulaReferenceCandidate match,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow,
            int anchorRowDelta,
            bool relativeReferencesFollowAnchor,
            int? relativeFormulaAnchorRow) {
            int startRow = match.Reference.Start.Row;
            int endRow = match.Reference.End.Row;
            bool startRelative = !match.Reference.Start.RowAbsolute;
            bool endRelative = !match.Reference.End.RowAbsolute;

            if (!startRelative && !endRelative) {
                return lastDeletedRow.HasValue
                    ? RewriteDeletedFormulaRangeReference(
                        match,
                        firstAffectedRow,
                        lastDeletedRow.Value,
                        rowDelta)
                    : RewriteShiftedFormulaRangeReference(
                        match,
                        firstAffectedRow,
                        rowDelta);
            }

            bool relativeRangeKeepsFirstDataRowOffsets = relativeReferencesFollowAnchor
                && relativeFormulaAnchorRow.HasValue
                && firstAffectedRow == relativeFormulaAnchorRow.Value
                && (startRelative || endRelative);
            if (lastDeletedRow.HasValue
                && !relativeRangeKeepsFirstDataRowOffsets
                && TryMapAnchoredFormulaRangeRows(
                    startRow,
                    endRow,
                    firstAffectedRow,
                    rowDelta,
                    lastDeletedRow.Value,
                    out int survivingStart,
                    out int survivingEnd)) {
                return FormatFormulaReference(match, survivingStart, survivingEnd);
            }

            int targetStart = startRow;
            int targetEnd = endRow;
            bool startMapped = TryMapAnchoredFormulaRow(
                    startRow,
                    startRelative,
                    firstAffectedRow,
                    rowDelta,
                    lastDeletedRow,
                    anchorRowDelta,
                    relativeReferencesFollowAnchor,
                    relativeFormulaAnchorRow,
                    out targetStart);
            bool endMapped = TryMapAnchoredFormulaRow(
                    endRow,
                    endRelative,
                    firstAffectedRow,
                    rowDelta,
                    lastDeletedRow,
                    anchorRowDelta,
                    relativeReferencesFollowAnchor,
                    relativeFormulaAnchorRow,
                    out targetEnd);
            if (!startMapped || !endMapped) {
                return "#REF!";
            }

            return FormatFormulaReference(match, targetStart, targetEnd);
        }

        private static bool TryMapAnchoredFormulaRow(
            int row,
            bool relativeRow,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow,
            int anchorRowDelta,
            bool relativeReferencesFollowAnchor,
            int? relativeFormulaAnchorRow,
            out int targetRow) {
            targetRow = row;
            if (relativeRow
                && relativeReferencesFollowAnchor
                && relativeFormulaAnchorRow.HasValue
                && firstAffectedRow == relativeFormulaAnchorRow.Value) {
                targetRow += anchorRowDelta;
            } else if (relativeRow
                && relativeReferencesFollowAnchor
                && lastDeletedRow.HasValue
                && row >= firstAffectedRow
                && row <= lastDeletedRow.Value) {
                targetRow += anchorRowDelta;
            } else {
                if (lastDeletedRow.HasValue) {
                    if (row >= firstAffectedRow && row <= lastDeletedRow.Value) {
                        return false;
                    }
                    if (row > lastDeletedRow.Value) {
                        targetRow += rowDelta;
                    }
                } else if (row >= firstAffectedRow) {
                    targetRow += rowDelta;
                }
            }

            return targetRow > 0 && targetRow <= ExcelA1.MaxRows;
        }

        private static bool TryMapAnchoredFormulaRangeRows(
            int startRow,
            int endRow,
            int firstDeletedRow,
            int rowDelta,
            int lastDeletedRow,
            out int targetStart,
            out int targetEnd) {
            targetStart = startRow;
            targetEnd = endRow;
            bool reversed = startRow > endRow;
            if (!TryRemapShiftedReferenceRows(
                    (Math.Min(startRow, endRow), 1, Math.Max(startRow, endRow), 1),
                    firstDeletedRow,
                    rowDelta,
                    lastDeletedRow,
                    out var remapped)) {
                return false;
            }

            if (remapped == null) {
                targetStart = 0;
                targetEnd = 0;
                return false;
            }

            targetStart = reversed ? remapped.Value.r2 : remapped.Value.r1;
            targetEnd = reversed ? remapped.Value.r1 : remapped.Value.r2;
            return true;
        }

        private static bool FormulaQualifierTargetsSheet(string qualifier, string sheetName) {
            return qualifier.Length == 0 || IsCurrentSheetQualifier(qualifier, sheetName);
        }

        private static bool TryGetReferenceListAnchorRow(string references, out int row) {
            foreach (ReferenceListPart part in SplitReferenceList(references)) {
                if (TryParseReference(part, out var bounds)) {
                    row = bounds.r1;
                    return true;
                }
            }

            row = 0;
            return false;
        }
    }
}
