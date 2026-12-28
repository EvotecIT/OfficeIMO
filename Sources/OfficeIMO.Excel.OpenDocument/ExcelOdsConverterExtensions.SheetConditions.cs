using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    /// <summary>
    /// Reads the conditional formats that LibreOffice lists for a whole sheet. It repeats some of them as maps of the cell styles,
    /// which the cells that these formats cover then do without. Every rule repeats the areas of its format, which
    /// <paramref name="referencesLeft"/> limits.
    /// </summary>
    private static OdsSheetConditions ReadSheetConditions(OdsSheet odsSheet, OdsExcelExportOptions options, OdsConditionalLooks looks,
        Func<string, string> finishFormula, ref long referencesLeft) {
        var result = new OdsSheetConditions();
        // Excel would not reach a scale, bar or icon set after a condition that is true, while LibreOffice shows both.
        var conditions = new List<ExcelConditionalFormat>();
        foreach (XElement format in odsSheet.Element.Elements(OdfNamespaces.CalcExt + "conditional-formats").Elements(OdfNamespaces.CalcExt + "conditional-format")) {
            var areas = new List<(int Row, int Column, int LastRow, int LastColumn)>();
            string? range = ReadConditionalRange((string?)format.Attribute(OdfNamespaces.CalcExt + "target-range-address"),
                (string?)format.Elements(OdfNamespaces.CalcExt + "condition").FirstOrDefault()?.Attribute(OdfNamespaces.CalcExt + "base-cell-address"), options,
                areas, referencesLeft, out string origin);
            int unsupported = result.Unsupported, listed = conditions.Count;
            foreach (XElement entry in format.Elements()) {
                bool incomplete = false;
                ExcelConditionalFormat? rule = null;
                if (range != null && referencesLeft >= areas.Count) rule = entry.Name.NamespaceName != OdfNamespaces.CalcExt.NamespaceName ? null : entry.Name.LocalName switch {
                    "condition" => CreateSheetCondition(looks, entry, range, origin, finishFormula, out incomplete),
                    "date-is" => CreateSheetDateCondition(looks, entry, range, origin, out incomplete),
                    "color-scale" => CreateSheetColorScale(entry, range, finishFormula),
                    "data-bar" => CreateSheetDataBar(entry, range, finishFormula),
                    "icon-set" => CreateSheetIconSet(entry, range, finishFormula),
                    _ => null
                };
                if (rule != null) {
                    referencesLeft -= areas.Count;
                    (rule.StopIfTrue ? conditions : result.Rules).Add(rule);
                }
                if (incomplete || rule == null) result.Unsupported++;
                else result.Converted++;
            }
            // A scale, bar or icon set says nothing about the conditions of the cell styles.
            if (conditions.Count > listed) result.Replaced.Add(areas);
            if (result.Unsupported > unsupported) result.Incomplete.Add(areas);
        }
        result.Rules.AddRange(conditions);
        return result;
    }

    /// <summary>Reads the cells a conditional format covers. The origin is the cell its formulas are written for, which Excel takes from the first area.</summary>
    private static string? ReadConditionalRange(string? addresses, string? baseCell, OdsExcelExportOptions options,
        List<(int Row, int Column, int LastRow, int LastColumn)> cells, long limit, out string origin) {
        var areas = new List<string>();
        origin = "A1";
        int first = 0;
        string? stated = ReadConditionalBaseCell(baseCell);
        foreach (string token in SplitOdfAddressList(addresses ?? string.Empty)) {
            if (cells.Count >= limit || !SpreadsheetRangeReference.TryParse(token, SpreadsheetAddressDialect.OpenDocument, out SpreadsheetRangeReference? range) || range == null) return null;
            SpreadsheetCellReference end = range.End ?? range.Start;
            if (!TryGetPrintCell(range.Start, options, out int row, out int column) || !end.IsCell) return null;
            int lastRow = (int)Math.Min(end.Row!.Value, options.MaxRows), lastColumn = Math.Min(end.Column!.Value, options.MaxColumns);
            if (lastRow < row || lastColumn < column) return null;
            string start = SpreadsheetAddressConverter.ToA1(row, column);
            if (areas.Count == 0 || start == stated) {
                first = areas.Count;
                origin = start;
            }
            areas.Add(FormatArea(row, column, lastRow, lastColumn));
            cells.Add((row, column, lastRow, lastColumn));
        }
        if (areas.Count == 0) return null;
        (areas[0], areas[first]) = (areas[first], areas[0]);
        return string.Join(" ", areas);
    }

    private static string? ReadConditionalBaseCell(string? address) =>
        SpreadsheetRangeReference.TryParse(address ?? string.Empty, SpreadsheetAddressDialect.OpenDocument, out SpreadsheetRangeReference? cell) && cell is { Start.IsCell: true }
            ? SpreadsheetAddressConverter.ToA1((int)Math.Min(int.MaxValue, cell.Start.Row!.Value), cell.Start.Column!.Value) : null;

    private static ExcelConditionalFormat? CreateSheetCondition(OdsConditionalLooks looks, XElement condition, string range, string origin,
        Func<string, string> finishFormula, out bool incomplete) {
        incomplete = false;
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
                if (words.Length > 0) adjust = rule => {
                    rule.Text = words;
                    rule.Operator = type switch {
                        ExcelConditionalFormatType.BeginsWith => ExcelConditionalFormattingOperator.BeginsWith,
                        ExcelConditionalFormatType.EndsWith => ExcelConditionalFormattingOperator.EndsWith,
                        ExcelConditionalFormatType.ContainsText => ExcelConditionalFormattingOperator.ContainsText,
                        _ => ExcelConditionalFormattingOperator.NotContains
                    };
                };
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
        if (looks.Read(styleName) is not { } look) return null;
        ExcelConditionalFormat result = CreateConditionalFormat(range, look, type, type == ExcelConditionalFormatType.CellIs ? comparison : null,
            new[] { first, second }.Where(static formula => !string.IsNullOrEmpty(formula)).ToArray()!);
        adjust?.Invoke(result);
        // The rule still keeps the conditions after it from applying, but the look of its style is lost.
        incomplete = look.IsWithoutMappedLook;
        return result;

        string? Translate(string expression) {
            expression = expression.Trim();
            return !canHoldReferences && expression.IndexOf('[') >= 0 ? null : TranslateConditionalFormula(expression, finishFormula);
        }
    }

    private static string? TranslateConditionalFormula(string expression, Func<string, string> finish) {
        if (!OdsFormulaGrammar.IsExpression(expression)) return null;
        var translation = SpreadsheetAddressConverter.OpenFormulaToExcel("of:=" + expression);
        return translation.IsSuccessful ? finish(translation.Formula).TrimStart('=') : null;
    }

    private static ExcelConditionalFormat? CreateSheetDateCondition(OdsConditionalLooks looks, XElement condition, string range, string origin, out bool incomplete) {
        incomplete = false;
        string date = ((string?)condition.Attribute(OdfNamespaces.CalcExt + "date"))?.Trim() ?? string.Empty;
        if ((string?)condition.Attribute(OdfNamespaces.CalcExt + "style") is not { } styleName || looks.Read(styleName) is not { } look) return null;
        incomplete = look.IsWithoutMappedLook;
        foreach ((string name, ExcelConditionalTimePeriod period) in ConditionalDates) {
            if (name != date) continue;
            ExcelConditionalFormat rule = CreateConditionalFormat(range, look, ExcelConditionalFormatType.TimePeriod, null, new[] { ExcelSheet.BuildTimePeriodFormula(origin, period) });
            rule.TimePeriod = period;
            return rule;
        }
        // Excel has no rule for the days of a year.
        string? year = date switch { "this-year" => "YEAR(TODAY())", "last-year" => "YEAR(TODAY())-1", "next-year" => "YEAR(TODAY())+1", _ => null };
        return year == null ? null : CreateConditionalFormat(range, look, ExcelConditionalFormatType.Expression, null, new[] { $"AND(ISNUMBER({origin}),YEAR({origin})={year})" });
    }

    private static ExcelConditionalFormat? CreateSheetColorScale(XElement scale, string range, Func<string, string> finishFormula) {
        List<ExcelConditionalFormatThreshold>? thresholds = ReadConditionalEntries(scale, "color-scale-entry", finishFormula);
        OfficeColor?[] colors = scale.Elements(OdfNamespaces.CalcExt + "color-scale-entry").Select(static entry => ReadConditionalColor(entry, "color")).ToArray();
        return thresholds?.Count is not (2 or 3) || colors.Contains(null) || thresholds.Any(static threshold => IsAutomatic(threshold.Type)) ? null : new ExcelConditionalFormat {
            Range = range, Type = ExcelConditionalFormatType.ColorScale, ColorScaleThresholds = thresholds, ColorScaleColors = colors
        };
    }

    private static ExcelConditionalFormat? CreateSheetDataBar(XElement bar, string range, Func<string, string> finishFormula) {
        List<ExcelConditionalFormatThreshold>? thresholds = ReadConditionalEntries(bar, "formatting-entry", finishFormula);
        if (thresholds?.Count != 2 || ReadConditionalColor(bar, "positive-color") is not { } color) return null;
        OfficeColor? negative = ReadConditionalColor(bar, "negative-color");
        uint least = ReadLength("min-length", 0U), most = ReadLength("max-length", 100U);
        return new ExcelConditionalFormat {
            Range = range, Type = ExcelConditionalFormatType.DataBar, DataBarThresholds = thresholds, DataBarColor = color,
            DataBarNegativeColor = negative, DataBarNegativeColorSameAsPositive = negative == null ? true : null,
            DataBarAxisColor = ReadConditionalColor(bar, "axis-color") ?? OfficeColor.Black,
            DataBarAxisPosition = (string?)bar.Attribute(OdfNamespaces.CalcExt + "axis-position") switch {
                "middle" => ExcelDataBarAxisPosition.Middle,
                "none" => ExcelDataBarAxisPosition.None,
                _ => ExcelDataBarAxisPosition.Automatic
            },
            DataBarGradient = !IsStatedFalse(bar, "gradient"), DataBarShowValue = !IsStatedFalse(bar, "show-value"),
            DataBarMinimumLength = Math.Min(least, most), DataBarMaximumLength = Math.Max(least, most)
        };

        uint ReadLength(string name, uint fallback) =>
            TryReadNumber((string?)bar.Attribute(OdfNamespaces.CalcExt + name), out double stated) && stated is >= 0D and <= 100D ? (uint)Math.Round(stated) : fallback;
    }

    private static ExcelConditionalFormat? CreateSheetIconSet(XElement icons, string range, Func<string, string> finishFormula) {
        string name = (string?)icons.Attribute(OdfNamespaces.CalcExt + "icon-set-type") ?? string.Empty;
        ExcelIconSet? set = ConditionalIconSets.TryGetValue(name, out ExcelIconSet known) ? known : null;
        List<ExcelConditionalFormatThreshold>? thresholds = ReadConditionalEntries(icons, "formatting-entry", finishFormula);
        if (set == null || thresholds?.Count != name[0] - '0' || thresholds.Any(static threshold => IsAutomatic(threshold.Type)) ||
            string.Equals((string?)icons.Attribute(OdfNamespaces.CalcExt + "custom"), "true", StringComparison.Ordinal)) return null;
        XElement[] entries = icons.Elements(OdfNamespaces.CalcExt + "formatting-entry").ToArray();
        return new ExcelConditionalFormat {
            // Three sets came with Excel 2010, which keeps them apart from the others.
            Source = set is ExcelIconSet.ThreeStars or ExcelIconSet.ThreeTriangles or ExcelIconSet.FiveBoxes
                ? ExcelConditionalFormattingSource.Office2010Extension : ExcelConditionalFormattingSource.Standard,
            Range = range, Type = ExcelConditionalFormatType.IconSet, IconSet = set, IconSetShowValue = !IsStatedFalse(icons, "show-value"),
            IconSetThresholds = thresholds.Select((threshold, index) => new ExcelConditionalIconSetThreshold {
                Type = threshold.Type, Value = threshold.Value ?? "0",
                GreaterThanOrEqual = !IsStatedFalse(entries[index], "greater_equal") && !IsStatedFalse(entries[index], "greater-equal")
            }).ToArray()
        };
    }

    private static readonly Dictionary<string, ExcelIconSet> ConditionalIconSets = Enumerable.Range(0, 64).Select(static value => (ExcelIconSet)value)
        .Where(static set => Enum.IsDefined(typeof(ExcelIconSet), set) && set != ExcelIconSet.NoIcons).ToDictionary(static set => set.ToOpenXmlToken(), StringComparer.Ordinal);

    private static bool IsAutomatic(ExcelConditionalFormatThresholdType type) =>
        type is ExcelConditionalFormatThresholdType.AutoMinimum or ExcelConditionalFormatThresholdType.AutoMaximum;

    private static bool IsStatedFalse(XElement element, string name) =>
        string.Equals((string?)element.Attribute(OdfNamespaces.CalcExt + name), "false", StringComparison.Ordinal);

    private static OfficeColor? ReadConditionalColor(XElement element, string name) =>
        OdfColor.TryParse((string?)element.Attribute(OdfNamespaces.CalcExt + name), out OdfColor color) ? (OfficeColor)color : null;

    /// <summary>Reads the thresholds of a scale, bar or icon set, or null when Excel has nothing for one of them.</summary>
    private static List<ExcelConditionalFormatThreshold>? ReadConditionalEntries(XElement owner, string name, Func<string, string> finishFormula) {
        var thresholds = new List<ExcelConditionalFormatThreshold>();
        foreach (XElement entry in owner.Elements(OdfNamespaces.CalcExt + name)) {
            string? type = (string?)entry.Attribute(OdfNamespaces.CalcExt + "type"), value = ((string?)entry.Attribute(OdfNamespaces.CalcExt + "value"))?.Trim();
            int known = Array.FindIndex(ConditionalEntryTypes, candidate => candidate.Name == type);
            if (known < 0) return null;
            ExcelConditionalFormatThresholdType kind = ConditionalEntryTypes[known].Type;
            if (IsFoundFromCells(kind)) value = null;
            else if (kind == ExcelConditionalFormatThresholdType.Formula) value = TranslateConditionalFormula(value?.TrimStart('=') ?? string.Empty, finishFormula);
            else if (!TryReadNumber(value, out _)) value = null;
            if (value == null && !IsFoundFromCells(kind)) return null;
            thresholds.Add(new ExcelConditionalFormatThreshold { Type = kind, Value = value });
        }
        return thresholds;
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
