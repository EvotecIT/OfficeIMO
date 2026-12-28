using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;
using System.Globalization;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    /// <summary>A condition of a cell style with the look it gives.</summary>
    private sealed record OdsConditionalStylePlan(ExcelConditionalFormattingOperator Comparison, string Formula1, string? Formula2, OdsConditionalLook Look);

    private static void CollectOdsConditionalTarget(OdsDocument source, OdsConditionalLooks looks, string styleName,
        int row, int column, Dictionary<string, IReadOnlyList<OdsConditionalStylePlan>?> plans,
        Dictionary<string, OdsConditionalCells> targets, OdsSheetConditions sheetConditions,
        HashSet<string> repeatedStyles, HashSet<string> unrepeatedStyles) {
        if (!plans.TryGetValue(styleName, out IReadOnlyList<OdsConditionalStylePlan>? stylePlans)) {
            stylePlans = CreateOdsConditionalStylePlans(source, looks, styleName);
            plans.Add(styleName, stylePlans);
        }
        // Conditions of the sheet itself that cover this cell stand in for those of its style.
        if (sheetConditions.Replaced.Contains(row, column)) {
            (sheetConditions.Incomplete.Contains(row, column) ? unrepeatedStyles : repeatedStyles).Add(styleName);
            return;
        }
        unrepeatedStyles.Add(styleName);
        if (stylePlans == null) return;
        if (!targets.TryGetValue(styleName, out OdsConditionalCells? cells)) targets.Add(styleName, cells = new OdsConditionalCells());
        cells.Add(row, column);
    }

    private static IReadOnlyList<OdsConditionalStylePlan>? CreateOdsConditionalStylePlans(OdsDocument source, OdsConditionalLooks looks, string styleName) {
        OdfStyle? baseStyle = source.Styles.Find(OdfStyleFamily.TableCell, styleName);
        if (baseStyle == null) return null;
        IReadOnlyList<OdfStyleMap> maps = baseStyle.ConditionalMaps;
        if (maps.Count == 0) return null;
        var plans = new List<OdsConditionalStylePlan>(maps.Count);
        foreach (OdfStyleMap map in maps) {
            // Nothing of a style without a mapped look would arrive, so the maps are reported instead.
            if (!TryParseNumericCellCondition(map.Condition, out ExcelConditionalFormattingOperator comparison, out string formula1, out string? formula2) ||
                looks.Read(map.ApplyStyleName) is not { IsWithoutMappedLook: false } look) return null;
            plans.Add(new OdsConditionalStylePlan(comparison, formula1, formula2, look));
        }
        return plans;
    }

    private static bool TryParseNumericCellCondition(string condition,
        out ExcelConditionalFormattingOperator comparison, out string formula1, out string? formula2) {
        comparison = default;
        formula1 = string.Empty;
        formula2 = null;
        condition = condition.Trim();
        if (TryParseNumericRangeCondition(condition, out comparison, out formula1, out formula2)) {
            return true;
        }
        const string function = "cell-content()";
        if (!condition.StartsWith(function, StringComparison.Ordinal)) return false;
        string remainder = condition.Substring(function.Length).TrimStart();
        string comparisonToken;
        if (remainder.StartsWith("<=", StringComparison.Ordinal)) {
            comparison = ExcelConditionalFormattingOperator.LessThanOrEqual;
            comparisonToken = "<=";
        } else if (remainder.StartsWith(">=", StringComparison.Ordinal)) {
            comparison = ExcelConditionalFormattingOperator.GreaterThanOrEqual;
            comparisonToken = ">=";
        } else if (remainder.StartsWith("!=", StringComparison.Ordinal)) {
            comparison = ExcelConditionalFormattingOperator.NotEqual;
            comparisonToken = "!=";
        } else if (remainder.StartsWith("<>", StringComparison.Ordinal)) {
            comparison = ExcelConditionalFormattingOperator.NotEqual;
            comparisonToken = "<>";
        } else if (remainder.StartsWith("<", StringComparison.Ordinal)) {
            comparison = ExcelConditionalFormattingOperator.LessThan;
            comparisonToken = "<";
        } else if (remainder.StartsWith(">", StringComparison.Ordinal)) {
            comparison = ExcelConditionalFormattingOperator.GreaterThan;
            comparisonToken = ">";
        } else if (remainder.StartsWith("=", StringComparison.Ordinal)) {
            comparison = ExcelConditionalFormattingOperator.Equal;
            comparisonToken = "=";
        } else return false;
        string operand = remainder.Substring(comparisonToken.Length).Trim();
        if (operand.Length > 1 && operand[0] == '"' && operand[operand.Length - 1] == '"' &&
            operand.Substring(1, operand.Length - 2).Replace("\"\"", string.Empty).IndexOf('"') < 0) {
            formula1 = operand;
            return true;
        }
        if (!decimal.TryParse(operand, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                CultureInfo.InvariantCulture, out decimal number)) return false;
        formula1 = number.ToString(CultureInfo.InvariantCulture);
        return true;
    }

    private static bool TryParseNumericRangeCondition(string condition,
        out ExcelConditionalFormattingOperator comparison, out string formula1, out string? formula2) {
        comparison = default;
        formula1 = string.Empty;
        formula2 = null;
        const string between = "cell-content-is-between(";
        const string notBetween = "cell-content-is-not-between(";
        string arguments;
        if (condition.StartsWith(between, StringComparison.Ordinal)) {
            comparison = ExcelConditionalFormattingOperator.Between;
            arguments = condition.Substring(between.Length);
        } else if (condition.StartsWith(notBetween, StringComparison.Ordinal)) {
            comparison = ExcelConditionalFormattingOperator.NotBetween;
            arguments = condition.Substring(notBetween.Length);
        } else {
            return false;
        }

        if (!arguments.EndsWith(")", StringComparison.Ordinal)) return false;
        arguments = arguments.Substring(0, arguments.Length - 1);
        int separator = arguments.IndexOf(',');
        if (separator < 0 || arguments.IndexOf(',', separator + 1) >= 0) return false;
        if (!decimal.TryParse(arguments.Substring(0, separator).Trim(),
                NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                CultureInfo.InvariantCulture, out decimal lower)
            || !decimal.TryParse(arguments.Substring(separator + 1).Trim(),
                NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                CultureInfo.InvariantCulture, out decimal upper)
            || lower > upper) return false;
        formula1 = lower.ToString(CultureInfo.InvariantCulture);
        formula2 = upper.ToString(CultureInfo.InvariantCulture);
        return true;
    }

    /// <summary>Gives the cells of each style the rules of its conditions. Returns the number of styles for which <paramref name="referencesLeft"/> did not suffice.</summary>
    private static int ApplyOdsConditionalStyles(ExcelSheet sheet, Dictionary<string, IReadOnlyList<OdsConditionalStylePlan>?> plans,
        Dictionary<string, OdsConditionalCells> targets, HashSet<string> convertedStyles, int precedingRules, ref long referencesLeft) {
        var rules = new List<ExcelConditionalFormat>();
        int omitted = 0;
        foreach (KeyValuePair<string, OdsConditionalCells> entry in targets) {
            IReadOnlyList<OdsConditionalStylePlan> stylePlans = plans[entry.Key]!;
            IReadOnlyList<(int Row, int Column, int LastRow, int LastColumn)> areas = entry.Value.Areas;
            long references = (long)areas.Count * stylePlans.Count;
            if (references > referencesLeft) {
                omitted++;
                continue;
            }
            referencesLeft -= references;
            // Each rule repeats its cells, so scattered ones are shared among rules of a size that applications read.
            for (int start = 0; start < areas.Count; start += MaximumAreasPerRule) {
                string range = string.Join(" ", areas.Skip(start).Take(MaximumAreasPerRule).Select(static area => FormatArea(area.Row, area.Column, area.LastRow, area.LastColumn)));
                rules.AddRange(stylePlans.Select(plan => CreateConditionalFormat(range, plan.Look, ExcelConditionalFormatType.CellIs, plan.Comparison,
                    plan.Formula2 == null ? new[] { plan.Formula1 } : new[] { plan.Formula1, plan.Formula2 })));
            }
            convertedStyles.Add(entry.Key);
        }
        AddConditionalRules(sheet, rules, precedingRules);
        return omitted;
    }

    private const int MaximumAreasPerRule = 4096;

    private static string FormatArea(int row, int column, int lastRow, int lastColumn) {
        string start = SpreadsheetAddressConverter.ToA1(row, column);
        return row == lastRow && column == lastColumn ? start : start + ":" + SpreadsheetAddressConverter.ToA1(lastRow, lastColumn);
    }

    /// <summary>Adds rules, the one that counts first in front. <paramref name="precedingRules"/> of the sheet count before them.</summary>
    private static void AddConditionalRules(ExcelSheet sheet, List<ExcelConditionalFormat> rules, int precedingRules = 0) {
        // A new rule is stored before those that a sheet has, so the last one is added first.
        for (int index = rules.Count - 1; index >= 0; index--) {
            rules[index].Priority = precedingRules + index + 1;
            if (rules[index].Type == ExcelConditionalFormatType.DataBar) sheet.AddConditionalDataBar(rules[index]);
            else sheet.AddConditionalFormattingRule(rules[index]);
        }
    }

    private static ExcelConditionalFormat CreateConditionalFormat(string range, OdsConditionalLook look, ExcelConditionalFormatType type,
        ExcelConditionalFormattingOperator? comparison, string[] formulas) => new() {
        Source = ExcelConditionalFormattingSource.Standard,
        Range = range,
        Type = type,
        StopIfTrue = true,
        Operator = comparison,
        Formulas = formulas,
        DifferentialFillColor = look.FillColor,
        DifferentialFontColor = look.FontColor,
        DifferentialFontBold = look.Bold,
        DifferentialFontItalic = look.Italic,
        DifferentialFontUnderline = look.Underline,
        DifferentialFontStrikethrough = look.Strike,
        DifferentialFontName = look.FontName,
        DifferentialFontSize = look.FontSizePoints.HasValue ? OfficeLength.Points(look.FontSizePoints.Value) : null
    };
}
