using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;
using System.Globalization;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private const int MaximumConditionalFormattingCellsPerStyle = 4096;
    private const int MaximumConditionalFormattingMapsPerStyle = 16;

    private sealed class OdsConditionalStylePlan {
        internal OdsConditionalStylePlan(ExcelConditionalFormattingOperator comparison, string formula1,
            string? formula2, OfficeColor? fillColor, OfficeColor? fontColor,
            bool? bold, bool? italic, bool? underline, bool? strike, string? fontName, double? fontSizePoints) {
            Comparison = comparison;
            Formula1 = formula1;
            Formula2 = formula2;
            FillColor = fillColor;
            FontColor = fontColor;
            Bold = bold;
            Italic = italic;
            Underline = underline;
            Strike = strike;
            FontName = fontName;
            FontSizePoints = fontSizePoints;
        }

        internal ExcelConditionalFormattingOperator Comparison { get; }
        internal string Formula1 { get; }
        internal string? Formula2 { get; }
        internal OfficeColor? FillColor { get; }
        internal OfficeColor? FontColor { get; }
        internal bool? Bold { get; }
        internal bool? Italic { get; }
        internal bool? Underline { get; }
        internal bool? Strike { get; }
        internal string? FontName { get; }
        internal double? FontSizePoints { get; }
        /// <summary>Whether the style states only what an Excel condition cannot change.</summary>
        internal bool IsWithoutMappedLook { get; init; }
    }

    private static void CollectOdsConditionalTarget(OdsDocument source, string styleName,
        int row, int column, Dictionary<string, IReadOnlyList<OdsConditionalStylePlan>?> plans,
        Dictionary<string, List<string>> targets, HashSet<string> limits, OdsSheetConditions sheetConditions,
        HashSet<string> repeatedStyles, HashSet<string> unrepeatedStyles) {
        if (!plans.TryGetValue(styleName, out IReadOnlyList<OdsConditionalStylePlan>? stylePlans)) {
            stylePlans = CreateOdsConditionalStylePlans(source, styleName);
            plans.Add(styleName, stylePlans);
        }
        // Conditions of the sheet itself that cover this cell stand in for those of its style.
        if (sheetConditions.Replaced.Contains(row, column)) {
            (sheetConditions.Incomplete.Contains(row, column) ? unrepeatedStyles : repeatedStyles).Add(styleName);
            return;
        }
        unrepeatedStyles.Add(styleName);
        if (stylePlans == null || limits.Contains(styleName)) return;
        if (!targets.TryGetValue(styleName, out List<string>? references)) {
            references = new List<string>();
            targets.Add(styleName, references);
        }
        if (references.Count >= MaximumConditionalFormattingCellsPerStyle) {
            references.Clear();
            limits.Add(styleName);
            return;
        }
        references.Add(SpreadsheetAddressConverter.ToA1(row, column));
    }

    private static IReadOnlyList<OdsConditionalStylePlan>? CreateOdsConditionalStylePlans(OdsDocument source, string styleName) {
        OdfStyle? baseStyle = source.Styles.Find(OdfStyleFamily.TableCell, styleName);
        if (baseStyle == null) return null;
        IReadOnlyList<OdfStyleMap> maps = baseStyle.ConditionalMaps;
        if (maps.Count == 0 || maps.Count > MaximumConditionalFormattingMapsPerStyle) return null;
        var plans = new List<OdsConditionalStylePlan>(maps.Count);
        foreach (OdfStyleMap map in maps) {
            OdsConditionalStylePlan? plan = CreateOdsConditionalStylePlan(source, map);
            if (plan == null) return null;
            plans.Add(plan);
        }
        return plans;
    }

    private static OdsConditionalStylePlan? CreateOdsConditionalStylePlan(OdsDocument source, OdfStyleMap map) {
        if (!TryParseNumericCellCondition(map.Condition,
                out ExcelConditionalFormattingOperator comparison, out string formula1,
                out string? formula2)) return null;
        OdsConditionalStylePlan? plan = ReadConditionalStyle(source, map.ApplyStyleName, comparison, formula1, formula2);
        // Nothing of such a style would arrive, so the map is reported instead.
        return plan is { IsWithoutMappedLook: true } ? null : plan;
    }

    /// <summary>Reads what the style of a condition changes: its fill and font, also those it takes from its parents.</summary>
    private static OdsConditionalStylePlan? ReadConditionalStyle(OdsDocument source, string styleName,
        ExcelConditionalFormattingOperator comparison, string formula1, string? formula2) {
        OdfStyle[] applied = source.Styles.Named.Where(style => style.Family == OdfStyleFamily.TableCell &&
            string.Equals(style.Name, styleName, StringComparison.Ordinal)).Take(2).ToArray();
        // The conditions of a sheet name the style as the application shows it.
        if (applied.Length == 0) applied = source.Styles.Named.Where(style => style.Family == OdfStyleFamily.TableCell &&
            string.Equals((string?)style.Element.Attribute(OdfNamespaces.Style + "display-name"), styleName, StringComparison.Ordinal)).Take(2).ToArray();
        if (applied.Length != 1) return null;
        // Every cell already has the default style, so what a style takes from it says nothing about the condition.
        List<OdfStyle> chain = source.Styles.Resolve(applied[0]).Where((style, index) => index == 0 || style.Name != "Default").ToList();
        T? Read<T>(Func<OdfStyle, T?> read) where T : struct => chain.Select(read).FirstOrDefault(static value => value.HasValue);
        OfficeColor? fill, fontColor;
        try {
            // The nearest style that states a background decides, also when it states none.
            fill = chain.Select(static style => (Stated: style.TryGetBackgroundColor(out OdfColor? color), Color: color)).FirstOrDefault(static item => item.Stated).Color;
            fontColor = Read(static style => style.Color);
        } catch (Exception exception) when (exception is FormatException or ArgumentException) {
            return null;
        }
        bool? bold = Read(static style => style.Bold);
        bool? italic = Read(static style => style.Italic);
        bool? underline = Read(static style => style.Underline);
        bool? strike = Read(static style => style.Strikethrough);
        if (strike == true && (Read(static style => style.UsesNonSolidLineThroughStyle) == true ||
                Read(static style => style.NativeLineThroughType) == OdfTextDecorationType.Double)) strike = null;
        string? fontName = OdfFontFamilySyntax.TryParse(chain.Select(static style => style.FontFamily).FirstOrDefault(static family => family != null),
            out OdfFontFamilySyntax? syntax) && !syntax!.HasFallbacks ? syntax.PrimaryFamily : null;
        double? fontSizePoints = null;
        try {
            if (Read(static style => style.FontSizeValue) is { } fontSize && fontSize.TryToPoints(out double points) && points is >= 1D and <= 409D) fontSizePoints = points;
        } catch (Exception exception) when (exception is FormatException or ArgumentException) {
            // A malformed optional size does not discard other supported conditional styling.
        }
        // A condition whose style changes nothing still counts: the conditions after it do not apply to its cells.
        return new OdsConditionalStylePlan(comparison, formula1, formula2, fill, fontColor, bold, italic, underline, strike, fontName, fontSizePoints) {
            IsWithoutMappedLook = fill == null && fontColor == null && bold == null && italic == null && underline == null && strike == null && fontName == null &&
                fontSizePoints == null && applied[0].Element.Elements().Any(static properties => properties.HasAttributes)
        };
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

    private static void ApplyOdsConditionalStyles(ExcelSheet sheet,
        Dictionary<string, IReadOnlyList<OdsConditionalStylePlan>?> plans,
        Dictionary<string, List<string>> targets, HashSet<string> limits,
        HashSet<string> convertedStyles, int precedingRules) {
        var rules = new List<ExcelConditionalFormat>();
        foreach (KeyValuePair<string, List<string>> entry in targets) {
            if (limits.Contains(entry.Key) || entry.Value.Count == 0) continue;
            string range = string.Join(" ", entry.Value);
            rules.AddRange(plans[entry.Key]!.Select(plan => CreateConditionalFormat(range, plan, ExcelConditionalFormatType.CellIs)));
            convertedStyles.Add(entry.Key);
        }
        AddConditionalRules(sheet, rules, precedingRules);
    }

    /// <summary>Adds rules, the one that counts first in front. <paramref name="precedingRules"/> of the sheet count before them.</summary>
    private static void AddConditionalRules(ExcelSheet sheet, List<ExcelConditionalFormat> rules, int precedingRules = 0) {
        // A new rule is stored before those that a sheet has, so the last one is added first.
        for (int index = rules.Count - 1; index >= 0; index--) {
            rules[index].Priority = precedingRules + index + 1;
            sheet.AddConditionalFormattingRule(rules[index]);
        }
    }

    private static ExcelConditionalFormat CreateConditionalFormat(string range, OdsConditionalStylePlan plan, ExcelConditionalFormatType type) => new() {
        Source = ExcelConditionalFormattingSource.Standard,
        Range = range,
        Type = type,
        StopIfTrue = true,
        Operator = type == ExcelConditionalFormatType.CellIs ? plan.Comparison : null,
        Formulas = plan.Formula1.Length == 0 ? Array.Empty<string>() : plan.Formula2 == null ? new[] { plan.Formula1 } : new[] { plan.Formula1, plan.Formula2 },
        DifferentialFillColor = plan.FillColor,
        DifferentialFontColor = plan.FontColor,
        DifferentialFontBold = plan.Bold,
        DifferentialFontItalic = plan.Italic,
        DifferentialFontUnderline = plan.Underline,
        DifferentialFontStrikethrough = plan.Strike,
        DifferentialFontName = plan.FontName,
        DifferentialFontSize = plan.FontSizePoints.HasValue ? OfficeLength.Points(plan.FontSizePoints.Value) : null
    };
}
