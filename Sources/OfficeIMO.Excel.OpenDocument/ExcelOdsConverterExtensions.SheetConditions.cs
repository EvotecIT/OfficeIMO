using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private const int MaximumSheetConditions = 4096;

    // LibreOffice lists the conditions of a sheet in one place and repeats some of them as maps of the cell styles.
    private static bool HasSheetConditionalFormats(OdsSheet sheet) =>
        sheet.Element.Element(OdfNamespaces.CalcExt + "conditional-formats")?.HasElements == true;

    private static IReadOnlyList<SpreadsheetRangeReference> ReadSheetConditionRanges(OdsSheet sheet) {
        var ranges = new List<SpreadsheetRangeReference>();
        foreach (XElement format in sheet.Element.Elements(OdfNamespaces.CalcExt + "conditional-formats").Elements(OdfNamespaces.CalcExt + "conditional-format"))
            foreach (string token in SplitOdfAddressList((string?)format.Attribute(OdfNamespaces.CalcExt + "target-range-address") ?? string.Empty))
                if (SpreadsheetRangeReference.TryParse(token, SpreadsheetAddressDialect.OpenDocument, out SpreadsheetRangeReference? range) && range is { Start.IsCell: true })
                    ranges.Add(range);
        return ranges;
    }

    private static bool Covers(SpreadsheetRangeReference range, int row, int column) {
        SpreadsheetCellReference end = range.End ?? range.Start;
        return row >= range.Start.Row && column >= range.Start.Column && row <= (end.Row ?? long.MaxValue) && column <= (end.Column ?? int.MaxValue);
    }

    private static void ApplySheetConditionalFormats(OdsDocument source, OdsSheet odsSheet, ExcelSheet sheet, OdsExcelExportOptions options,
        IReadOnlyDictionary<string, string> sheetNames, HashSet<string> convertedStyles, ref int converted, ref int unsupported) {
        int seen = 0, unsupportedBefore = unsupported;
        var rules = new List<ExcelConditionalFormat>();
        foreach (XElement format in odsSheet.Element.Element(OdfNamespaces.CalcExt + "conditional-formats")!
            .Elements(OdfNamespaces.CalcExt + "conditional-format")) {
            string? range = ReadConditionalRange((string?)format.Attribute(OdfNamespaces.CalcExt + "target-range-address"),
                (string?)format.Elements(OdfNamespaces.CalcExt + "condition").FirstOrDefault()?.Attribute(OdfNamespaces.CalcExt + "base-cell-address"), options, out string origin);
            foreach (XElement condition in format.Elements()) {
                if (++seen <= MaximumSheetConditions && range != null && condition.Name == OdfNamespaces.CalcExt + "condition" &&
                    CreateSheetCondition(source, condition, range, origin, sheetNames) is { } rule) {
                    rules.Add(rule);
                    converted++;
                } else unsupported++;
            }
        }
        AddConditionalRules(sheet, rules);
        // The cell styles of the sheet repeat conditions that have arrived.
        if (unsupported == unsupportedBefore)
            foreach (XAttribute name in odsSheet.Element.Descendants().Attributes().Where(static attribute => attribute.Name == OdfNamespaces.Table + "style-name" &&
                    attribute.Parent!.Name.LocalName is "table-cell" or "covered-table-cell" || attribute.Name == OdfNamespaces.Table + "default-cell-style-name"))
                convertedStyles.Add(name.Value);
    }

    /// <summary>Reads the cells a conditional format covers. The origin is the cell its formulas are written for, which Excel takes from the first area.</summary>
    private static string? ReadConditionalRange(string? addresses, string? baseCell, OdsExcelExportOptions options, out string origin) {
        var areas = new List<string>();
        origin = "A1";
        string? stated = ReadConditionalBaseCell(baseCell);
        foreach (string token in SplitOdfAddressList(addresses ?? string.Empty)) {
            if (!SpreadsheetRangeReference.TryParse(token, SpreadsheetAddressDialect.OpenDocument, out SpreadsheetRangeReference? range) || range == null) return null;
            SpreadsheetCellReference end = range.End ?? range.Start;
            if (!TryGetPrintCell(range.Start, options, out int row, out int column) || !end.IsCell) return null;
            int lastRow = (int)Math.Min(end.Row!.Value, options.MaxRows), lastColumn = Math.Min(end.Column!.Value, options.MaxColumns);
            if (lastRow < row || lastColumn < column) return null;
            string start = SpreadsheetAddressConverter.ToA1(row, column);
            string area = row == lastRow && column == lastColumn ? start : start + ":" + SpreadsheetAddressConverter.ToA1(lastRow, lastColumn);
            if (areas.Count == 0 || start == stated) {
                areas.Insert(0, area);
                origin = start;
            } else areas.Add(area);
        }
        return areas.Count == 0 ? null : string.Join(" ", areas);
    }

    private static string? ReadConditionalBaseCell(string? address) =>
        SpreadsheetRangeReference.TryParse(address ?? string.Empty, SpreadsheetAddressDialect.OpenDocument, out SpreadsheetRangeReference? cell) && cell is { Start.IsCell: true }
            ? SpreadsheetAddressConverter.ToA1((int)Math.Min(int.MaxValue, cell.Start.Row!.Value), cell.Start.Column!.Value) : null;

    private static ExcelConditionalFormat? CreateSheetCondition(OdsDocument source, XElement condition, string range, string origin,
        IReadOnlyDictionary<string, string> sheetNames) {
        string value = ((string?)condition.Attribute(OdfNamespaces.CalcExt + "value"))?.Trim() ?? string.Empty;
        string? styleName = (string?)condition.Attribute(OdfNamespaces.CalcExt + "apply-style-name");
        if (value.Length == 0 || styleName == null) return null;
        // Relative references count from the base cell. Excel takes the first cell of the range for it.
        string? stated = (string?)condition.Attribute(OdfNamespaces.CalcExt + "base-cell-address");
        bool canHoldReferences = stated == null || ReadConditionalBaseCell(stated) == origin;

        ExcelConditionalFormattingOperator comparison = default;
        string? first = null, second = null;
        ExcelConditionalFormatType type = ExcelConditionalFormatType.CellIs;
        Action<ExcelConditionalFormat>? adjust = null;
        int open = value.IndexOf('(');
        string name = open > 0 ? value.Substring(0, open) : value;
        string[] arguments = open > 0 && value[value.Length - 1] == ')' ? SplitArguments(value.Substring(open + 1, value.Length - open - 2)) : Array.Empty<string>();
        foreach ((string token, ExcelConditionalFormattingOperator kind) in new[] {
            ("<=", ExcelConditionalFormattingOperator.LessThanOrEqual), (">=", ExcelConditionalFormattingOperator.GreaterThanOrEqual),
            ("!=", ExcelConditionalFormattingOperator.NotEqual), ("<>", ExcelConditionalFormattingOperator.NotEqual), ("<", ExcelConditionalFormattingOperator.LessThan),
            (">", ExcelConditionalFormattingOperator.GreaterThan), ("=", ExcelConditionalFormattingOperator.Equal) }) {
            if (!value.StartsWith(token, StringComparison.Ordinal)) continue;
            comparison = kind;
            first = Translate(value.Substring(token.Length));
            if (first == null) return null;
            break;
        }
        if (first == null) switch (name) {
            case "between" or "not-between" when arguments.Length == 2:
                comparison = name == "between" ? ExcelConditionalFormattingOperator.Between : ExcelConditionalFormattingOperator.NotBetween;
                first = Translate(arguments[0]);
                second = Translate(arguments[1]);
                if (first == null || second == null) return null;
                break;
            case "formula-is" when value.Length > open + 2 && value[value.Length - 1] == ')':
                type = ExcelConditionalFormatType.Expression;
                first = Translate(value.Substring(open + 1, value.Length - open - 2));
                if (first == null) return null;
                break;
            case "begins-with" or "ends-with" or "contains-text" or "not-contains-text" when arguments.Length == 1:
                if (Translate(arguments[0]) is not { } text) return null;
                // Excel has rules of its own for a fixed text. Another operand needs the formula that such a rule stands for.
                string words = text.Length > 2 && text[0] == '"' && text[text.Length - 1] == '"' ? text.Substring(1, text.Length - 2).Replace("\"\"", "\"") : string.Empty;
                type = words.Length == 0 ? ExcelConditionalFormatType.Expression : name switch {
                    "begins-with" => ExcelConditionalFormatType.BeginsWith,
                    "ends-with" => ExcelConditionalFormatType.EndsWith,
                    "contains-text" => ExcelConditionalFormatType.ContainsText,
                    _ => ExcelConditionalFormatType.NotContainsText
                };
                if (words.Length > 0) adjust = rule => rule.Text = words;
                first = name switch {
                    "begins-with" => $"LEFT({origin},LEN({text}))={text}",
                    "ends-with" => $"RIGHT({origin},LEN({text}))={text}",
                    "contains-text" => $"NOT(ISERROR(SEARCH({text},{origin})))",
                    _ => $"ISERROR(SEARCH({text},{origin}))"
                };
                break;
            case "is-error" or "is-no-error":
                type = ExcelConditionalFormatType.Expression;
                first = name == "is-error" ? $"ISERROR({origin})" : $"NOT(ISERROR({origin}))";
                break;
            case "duplicate": type = ExcelConditionalFormatType.DuplicateValues; break;
            case "unique": type = ExcelConditionalFormatType.UniqueValues; break;
            case "above-average" or "below-average" or "above-equal-average" or "below-equal-average":
                type = ExcelConditionalFormatType.AboveAverage;
                adjust = rule => {
                    rule.AboveAverageAbove = name.StartsWith("above", StringComparison.Ordinal);
                    rule.AboveAverageEqual = name.IndexOf("equal", StringComparison.Ordinal) > 0;
                };
                break;
            case "top-elements" or "bottom-elements" or "top-percent" or "bottom-percent" when arguments.Length == 1 &&
                uint.TryParse(arguments[0], NumberStyles.None, CultureInfo.InvariantCulture, out uint rank) && rank is > 0 and <= 1000:
                type = ExcelConditionalFormatType.Top10;
                adjust = rule => {
                    rule.TopBottomRank = rank;
                    rule.TopBottomBottom = name.StartsWith("bottom", StringComparison.Ordinal);
                    rule.TopBottomPercent = name.EndsWith("percent", StringComparison.Ordinal);
                };
                break;
            default: return null;
        }
        if (ReadConditionalStyle(source, styleName, comparison, first ?? string.Empty, second) is not { } plan) return null;
        ExcelConditionalFormat result = CreateConditionalFormat(range, plan, type);
        adjust?.Invoke(result);
        return result;

        string? Translate(string expression) {
            expression = expression.Trim();
            if (expression.Length == 0 || !canHoldReferences && expression.IndexOf('[') >= 0) return null;
            var translation = SpreadsheetAddressConverter.OpenFormulaToExcel("of:=" + expression);
            return translation.IsSuccessful ? ExcelDocument.ReplaceSheetNameReferences(translation.Formula, sheetNames).TrimStart('=') : null;
        }
    }

    /// <summary>Splits the arguments of a condition at the commas outside of quotes, brackets and nested calls.</summary>
    private static string[] SplitArguments(string value) {
        var arguments = new List<string>();
        int depth = 0, start = 0;
        bool quoted = false;
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (character == '"') quoted = !quoted;
            if (quoted) continue;
            if (character is '(' or '[' or '{') depth++;
            else if (character is ')' or ']' or '}') depth--;
            else if (character is ',' or ';' && depth == 0) {
                arguments.Add(value.Substring(start, index - start).Trim());
                start = index + 1;
            }
        }
        arguments.Add(value.Substring(start).Trim());
        return arguments.ToArray();
    }
}
