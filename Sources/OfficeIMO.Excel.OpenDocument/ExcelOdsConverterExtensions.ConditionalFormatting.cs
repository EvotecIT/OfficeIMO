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
    }

    private static void CollectOdsConditionalTarget(OdsDocument source, string styleName,
        int row, int column, Dictionary<string, IReadOnlyList<OdsConditionalStylePlan>?> plans,
        Dictionary<string, List<string>> targets, HashSet<string> limits) {
        if (!plans.TryGetValue(styleName, out IReadOnlyList<OdsConditionalStylePlan>? stylePlans)) {
            stylePlans = CreateOdsConditionalStylePlans(source, styleName);
            plans.Add(styleName, stylePlans);
        }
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
        OdfStyle[] appliedStyles = source.Styles.Named.Where(style =>
            style.Family == OdfStyleFamily.TableCell &&
            string.Equals(style.Name, map.ApplyStyleName, StringComparison.Ordinal))
            .Take(2).ToArray();
        if (appliedStyles.Length != 1) return null;
        OdfColor? fill;
        OdfColor? fontColor;
        try {
            fill = appliedStyles[0].BackgroundColor;
            fontColor = appliedStyles[0].Color;
        } catch (FormatException) {
            return null;
        } catch (ArgumentException) {
            return null;
        }
        bool? bold = appliedStyles[0].Bold;
        bool? italic = appliedStyles[0].Italic;
        bool? underline = appliedStyles[0].Underline;
        bool? strike = appliedStyles[0].Strikethrough;
        if (strike == true && (appliedStyles[0].UsesNonSolidLineThroughStyle == true
            || appliedStyles[0].NativeLineThroughType == OdfTextDecorationType.Double)) strike = null;
        string? fontName = OdfFontFamilySyntax.TryParse(appliedStyles[0].FontFamily, out OdfFontFamilySyntax? family)
            && !family!.HasFallbacks ? family.PrimaryFamily : null;
        double? fontSizePoints = null;
        try {
            OdfLength? fontSize = appliedStyles[0].FontSizeValue;
            if (fontSize.HasValue && fontSize.Value.TryToPoints(out double points)
                && points >= 1D && points <= 409D) fontSizePoints = points;
        } catch (FormatException) {
            // A malformed optional size does not discard other supported conditional styling.
        } catch (ArgumentException) {
            // A malformed optional size does not discard other supported conditional styling.
        }
        if (!fill.HasValue && !fontColor.HasValue && !bold.HasValue && !italic.HasValue && !underline.HasValue && !strike.HasValue
            && fontName == null && !fontSizePoints.HasValue)
            return null;
        return new OdsConditionalStylePlan(comparison, formula1, formula2,
            fill.HasValue ? OfficeColor.Parse(fill.Value.ToString()) : null,
            fontColor.HasValue ? OfficeColor.Parse(fontColor.Value.ToString()) : null,
            bold, italic, underline, strike, fontName, fontSizePoints);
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
        HashSet<string> convertedStyles) {
        foreach (KeyValuePair<string, List<string>> entry in targets) {
            if (limits.Contains(entry.Key) || entry.Value.Count == 0) continue;
            // Excel inserts each new rule before existing rules on the sheet.
            foreach (OdsConditionalStylePlan plan in plans[entry.Key]!.Reverse()) {
                sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                    Source = ExcelConditionalFormattingSource.Standard,
                    Range = string.Join(" ", entry.Value),
                    Type = ExcelConditionalFormatType.CellIs,
                    StopIfTrue = true,
                    Operator = plan.Comparison,
                    Formulas = plan.Formula2 == null
                        ? new[] { plan.Formula1 }
                        : new[] { plan.Formula1, plan.Formula2 },
                    DifferentialFillColor = plan.FillColor,
                    DifferentialFontColor = plan.FontColor,
                    DifferentialFontBold = plan.Bold,
                    DifferentialFontItalic = plan.Italic,
                    DifferentialFontUnderline = plan.Underline,
                    DifferentialFontStrikethrough = plan.Strike,
                    DifferentialFontName = plan.FontName,
                    DifferentialFontSize = plan.FontSizePoints.HasValue ? global::OfficeIMO.OfficeLength.Points(plan.FontSizePoints.Value) : null
                });
            }
            convertedStyles.Add(entry.Key);
        }
    }
}
