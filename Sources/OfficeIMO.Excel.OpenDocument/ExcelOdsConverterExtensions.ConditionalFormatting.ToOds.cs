using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;
using System.Globalization;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private const int MaximumExcelConditionalRulesPerSheet = 16;
    private const int MaximumExcelConditionalCellsPerSheet = 4096;

    private sealed class ExcelConditionalRangePlan {
        internal int FirstRow { get; set; }
        internal int FirstColumn { get; set; }
        internal int LastRow { get; set; }
        internal int LastColumn { get; set; }
        internal List<(string Condition, OdfColor Fill)> Conditions { get; } = new List<(string, OdfColor)>();
    }

    private static int ApplyExcelConditionalFormatting(ExcelSheet sourceSheet,
        ExcelWorksheetInfo worksheet, OdsDocument document, OdsSheet targetSheet,
        ExcelOdsExportOptions options, HashSet<(int Row, int Column)> materializedCoordinates,
        ref long materializedCells, ref bool truncated) {
        int ruleCount = worksheet.ConditionalFormattingRuleCount;
        if (ruleCount == 0 || ruleCount > MaximumExcelConditionalRulesPerSheet) return 0;
        IReadOnlyList<ExcelConditionalFormat> rules = sourceSheet.GetConditionalFormattingRules(
            null, MaximumExcelConditionalRulesPerSheet, out bool rulesTruncated);
        if (rulesTruncated || rules.Count != ruleCount) return 0;
        var plans = new List<ExcelConditionalRangePlan>();
        long totalCells = 0;
        long newCells = 0;
        foreach (IGrouping<string, ExcelConditionalFormat> group in rules.GroupBy(rule => rule.Range, StringComparer.Ordinal)) {
            if (!TryGetExcelConditionalRange(group.Key, worksheet, options,
                    out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) return 0;
            if (plans.Any(plan => plan.FirstRow <= lastRow && plan.LastRow >= firstRow
                && plan.FirstColumn <= lastColumn && plan.LastColumn >= firstColumn)) return 0;
            totalCells += (long)(lastRow - firstRow + 1) * (lastColumn - firstColumn + 1);
            if (totalCells > MaximumExcelConditionalCellsPerSheet) return 0;

            var plan = new ExcelConditionalRangePlan {
                FirstRow = firstRow, FirstColumn = firstColumn, LastRow = lastRow, LastColumn = lastColumn
            };
            ExcelConditionalFormat[] ordered = group.OrderBy(rule => rule.Priority).ToArray();
            for (int index = 0; index < ordered.Length; index++) {
                ExcelConditionalFormat rule = ordered[index];
                if (rule.Source != ExcelConditionalFormattingSource.Standard
                    || rule.Type != ExcelConditionalFormatType.CellIs
                    || rule.Priority <= 0 || index > 0 && ordered[index - 1].Priority == rule.Priority
                    || index < ordered.Length - 1 && !rule.StopIfTrue
                    || rule.HasPreservedUnknownMarkup || !rule.IsDirectRgbSolidFillOnlyDifferentialStyle
                    || !TryParseOpaqueColor(rule.DifferentialFillColor, out OdfColor fill)
                    || !TryGetOdfCellCondition(rule, out string? condition)) return 0;
                plan.Conditions.Add((condition!, fill));
            }

            for (int row = firstRow; row <= lastRow; row++) {
                for (int column = firstColumn; column <= lastColumn; column++) {
                    if (materializedCoordinates.Contains((row, column))) {
                        if (targetSheet.Cell(row - 1L, column - 1L).StyleName != null) return 0;
                    } else {
                        newCells++;
                    }
                }
            }
            plans.Add(plan);
        }
        if (newCells > options.MaxCells - materializedCells) {
            truncated = true;
            return 0;
        }

        for (int groupIndex = 0; groupIndex < plans.Count; groupIndex++) {
            ExcelConditionalRangePlan plan = plans[groupIndex];
            OdfStyle baseStyle = document.Styles.CreateAutomatic(OdfStyleFamily.TableCell, "xlCf");
            for (int ruleIndex = 0; ruleIndex < plan.Conditions.Count; ruleIndex++) {
                (string condition, OdfColor fill) = plan.Conditions[ruleIndex];
                string styleName = "xlConditional_" + (worksheet.Index + 1).ToString(CultureInfo.InvariantCulture)
                    + "_" + (groupIndex + 1).ToString(CultureInfo.InvariantCulture)
                    + "_" + (ruleIndex + 1).ToString(CultureInfo.InvariantCulture);
                OdfStyle appliedStyle = document.Styles.CreateNamed(styleName, OdfStyleFamily.TableCell);
                appliedStyle.BackgroundColor = fill;
                baseStyle.AddConditionalMap(condition, appliedStyle.Name);
            }
            for (int row = plan.FirstRow; row <= plan.LastRow; row++) {
                for (int column = plan.FirstColumn; column <= plan.LastColumn; column++) {
                    if (materializedCoordinates.Add((row, column))) materializedCells++;
                    targetSheet.Cell(row - 1L, column - 1L).StyleName = baseStyle.Name;
                }
            }
        }
        return ruleCount;
    }

    private static bool TryGetExcelConditionalRange(string rangeText,
        ExcelWorksheetInfo worksheet, ExcelOdsExportOptions options,
        out int firstRow, out int firstColumn, out int lastRow, out int lastColumn) {
        firstRow = firstColumn = lastRow = lastColumn = 0;
        if (string.IsNullOrWhiteSpace(rangeText)
            || !SpreadsheetRangeReference.TryParse(rangeText, SpreadsheetAddressDialect.ExcelA1,
                out SpreadsheetRangeReference? parsed) || !parsed!.Start.IsCell || parsed.Start.SheetName != null
            || parsed.End != null && (!parsed.End.IsCell || parsed.End.SheetName != null)) return false;
        SpreadsheetCellReference end = parsed.End ?? parsed.Start;
        if (parsed.Start.Row > end.Row || parsed.Start.Column > end.Column
            || end.Row > options.MaxRows || end.Column > options.MaxColumns) return false;
        firstRow = checked((int)parsed.Start.Row!.Value);
        firstColumn = parsed.Start.Column!.Value;
        lastRow = checked((int)end.Row!.Value);
        lastColumn = end.Column!.Value;
        foreach (ExcelMergedRangeInfo merge in worksheet.MergedRanges) {
            if (merge.StartRow <= lastRow && merge.EndRow >= firstRow
                && merge.StartColumn <= lastColumn && merge.EndColumn >= firstColumn) return false;
        }
        return true;
    }

    private static bool TryParseOpaqueColor(OfficeColor? value, out OdfColor color) {
        color = default;
        return value is OfficeColor literal && !literal.IsThemeRole && literal.A == 255
            && OdfColor.TryParse(literal.ToRgbHex(), out color);
    }

    private static bool TryGetOdfCellCondition(ExcelConditionalFormat rule, out string? condition) {
        condition = null;
        ExcelConditionalFormattingOperator? comparison = rule.Operator;
        bool range = comparison is ExcelConditionalFormattingOperator.Between or ExcelConditionalFormattingOperator.NotBetween;
        if (rule.Formulas.Count != (range ? 2 : 1)
            || !TryFormatNumericConditionBound(rule.Formulas[0], out string? first)) return false;
        string? second = null;
        if (range && (!TryFormatNumericConditionBound(rule.Formulas[1], out second)
            || decimal.Parse(first!, CultureInfo.InvariantCulture) > decimal.Parse(second!, CultureInfo.InvariantCulture))) return false;
        condition = comparison switch {
            ExcelConditionalFormattingOperator.GreaterThan => "cell-content()>" + first,
            ExcelConditionalFormattingOperator.GreaterThanOrEqual => "cell-content()>=" + first,
            ExcelConditionalFormattingOperator.LessThan => "cell-content()<" + first,
            ExcelConditionalFormattingOperator.LessThanOrEqual => "cell-content()<=" + first,
            ExcelConditionalFormattingOperator.Equal => "cell-content()=" + first,
            ExcelConditionalFormattingOperator.NotEqual => "cell-content()!=" + first,
            ExcelConditionalFormattingOperator.Between => "cell-content-is-between(" + first + "," + second + ")",
            ExcelConditionalFormattingOperator.NotBetween => "cell-content-is-not-between(" + first + "," + second + ")",
            _ => null
        };
        return condition != null;
    }

    private static bool TryFormatNumericConditionBound(string? text, out string? normalized) {
        normalized = null;
        if (text == null) return false;
        string literal = text.Trim();
        if (literal.Length == 0 || literal.Length > 64) return false;
        int start = literal[0] == '+' || literal[0] == '-' ? 1 : 0;
        bool decimalPoint = false, digitSeen = false, significantDigitSeen = false;
        int fractionDigits = 0, significantDigits = 0;
        for (int index = start; index < literal.Length; index++) {
            char character = literal[index];
            if (character == '.' && !decimalPoint) {
                decimalPoint = true;
                continue;
            }
            if (character < '0' || character > '9') return false;
            digitSeen = true;
            if (decimalPoint) fractionDigits++;
            if (character != '0') significantDigitSeen = true;
            if (significantDigitSeen) significantDigits++;
        }
        if (!digitSeen || fractionDigits > 28 || significantDigits > 28
            || !decimal.TryParse(literal, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                CultureInfo.InvariantCulture, out decimal value)) return false;
        normalized = value.ToString(CultureInfo.InvariantCulture);
        return true;
    }
}
