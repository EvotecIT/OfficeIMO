using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    /// <summary>
    /// Lists the conditional formats of a sheet the way LibreOffice stores them. Rules that plain OpenDocument also knows are
    /// repeated as maps of the cell styles for the applications that read only those.
    /// </summary>
    private static ExcelConditionalFormatExport ConvertExcelConditionalFormats(ExcelSheet sourceSheet, OdsDocument document, OdsSheet targetSheet,
        ExcelOdsExportOptions options, NamedRangeConversionPlan names, Dictionary<string, string> styleNames,
        HashSet<(int Row, int Column)> materializedCoordinates, ref long materializedCells) {
        var export = new ExcelConditionalFormatExport();
        ExcelConditionalFormat[] rules = sourceSheet.GetConditionalFormattingRules().OrderBy(static rule => rule.Priority <= 0 ? int.MaxValue : rule.Priority).ToArray();
        if (rules.Length == 0) return export;

        // A data bar is stored twice: once for every version of Excel and once with the settings that newer ones added.
        var extensions = new Dictionary<string, ExcelConditionalFormat>(StringComparer.OrdinalIgnoreCase);
        foreach (ExcelConditionalFormat rule in rules) if (rule.Source == ExcelConditionalFormattingSource.Office2010Extension && rule.ExtensionId != null) extensions[rule.ExtensionId] = rule;
        var settings = new Dictionary<ExcelConditionalFormat, ExcelConditionalFormat>();
        foreach (ExcelConditionalFormat rule in rules) {
            if (rule.Source == ExcelConditionalFormattingSource.Standard && rule.Type == ExcelConditionalFormatType.DataBar && extensions.Count > 0 &&
                ExcelSheet.ReadConditionalFormattingLink(rule) is { } link && extensions.TryGetValue(link, out ExcelConditionalFormat? extension) &&
                extension.Type == ExcelConditionalFormatType.DataBar) settings[rule] = extension;
        }
        var parts = new HashSet<ExcelConditionalFormat>(settings.Values);

        var ranges = new Dictionary<string, ExcelConditionalRange?>(StringComparer.Ordinal);
        var formats = new List<XElement>();
        // The conditions in the order they are written: those of the same cells together where no overlapping ones lie between.
        var groups = new List<ExcelConditionalRange>();
        long comparisonsLeft = 256L * rules.Length;
        foreach (ExcelConditionalFormat rule in rules) {
            if (parts.Contains(rule)) continue;
            settings.TryGetValue(rule, out ExcelConditionalFormat? extension);
            int count = extension == null ? 1 : 2;
            if (!ranges.TryGetValue(rule.Range, out ExcelConditionalRange? range)) {
                range = ExcelConditionalRange.Parse(rule.Range, targetSheet.Name, options);
                ranges.Add(rule.Range, range);
            }
            string? Translate(string? formula) {
                if (string.IsNullOrWhiteSpace(formula)) return null;
                var translation = SpreadsheetAddressConverter.ExcelFormulaToOpenFormula(names.RewriteFormula(formula!.Trim().TrimStart('='), sourceSheet.Name));
                return translation.IsSuccessful ? translation.Formula.Substring(translation.Formula.IndexOf('=') + 1) : null;
            }
            bool incomplete = false;
            XElement? visual = null, condition = null;
            if (range != null) switch (rule.Type) {
                case ExcelConditionalFormatType.ColorScale: visual = CreateColorScale(sourceSheet, rule, Translate); break;
                case ExcelConditionalFormatType.DataBar: visual = CreateDataBar(sourceSheet, rule, extension, Translate, out incomplete); break;
                case ExcelConditionalFormatType.IconSet: visual = CreateIconSet(rule, Translate); break;
                default:
                    if (CreateConditionText(rule, range, Translate, out string? map) is not { } text) break;
                    string style = GetConditionalStyleName(document, rule, styleNames);
                    incomplete = rule.DifferentialBorder != null || rule.DifferentialNumberFormat != null;
                    condition = text.StartsWith("date-is:", StringComparison.Ordinal)
                        ? new XElement(OdfNamespaces.CalcExt + "date-is", new XAttribute(OdfNamespaces.CalcExt + "style", style),
                            new XAttribute(OdfNamespaces.CalcExt + "date", text.Substring(8)))
                        : new XElement(OdfNamespaces.CalcExt + "condition", new XAttribute(OdfNamespaces.CalcExt + "apply-style-name", style),
                            new XAttribute(OdfNamespaces.CalcExt + "value", text), new XAttribute(OdfNamespaces.CalcExt + "base-cell-address", range.BaseCell));
                    if (range.Group >= 0 && IsOverlappedSince(groups, range, ref comparisonsLeft)) ranges[rule.Range] = range = range.Again();
                    if (range.Group < 0) {
                        range.Group = groups.Count;
                        groups.Add(range);
                    }
                    if (map != null) range.Maps.Add((map, style));
                    break;
            }
            if (visual == null && condition == null) {
                export.Unsupported += count;
                continue;
            }
            export.Converted += count;
            if (incomplete) export.Incomplete++;
            if (visual != null) {
                formats.Add(range!.CreateFormat(visual));
            } else if (range!.Conditions == null) {
                formats.Add(range.Conditions = range.CreateFormat(condition!));
            } else {
                range.Conditions.Add(condition);
            }
        }
        if (formats.Count > 0) export.Formats = new XElement(OdfNamespaces.CalcExt + "conditional-formats",
            new XAttribute(XNamespace.Xmlns + "calcext", OdfNamespaces.CalcExt.NamespaceName), formats);
        export.Unmapped = RepeatAsStyleMaps(document, targetSheet, groups.Where(static range => range.Maps.Count > 0).ToArray(), options, materializedCoordinates, ref materializedCells);
        return export;
    }

    /// <summary>Whether conditions written after those of a range cover some of its cells. Without comparisons left the answer is yes, which keeps the order too.</summary>
    private static bool IsOverlappedSince(List<ExcelConditionalRange> groups, ExcelConditionalRange range, ref long comparisonsLeft) {
        for (int index = groups.Count - 1; index > range.Group; index--) {
            comparisonsLeft -= (long)groups[index].Areas.Count * range.Areas.Count;
            if (comparisonsLeft < 0 || groups[index].Areas.Any(other => range.Areas.Any(area => area.Row <= other.LastRow && other.Row <= area.LastRow &&
                area.Column <= other.LastColumn && other.Column <= area.LastColumn))) return true;
        }
        return false;
    }

    /// <summary>
    /// The condition of a rule in LibreOffice notation, or null when it has none. <paramref name="map"/> is the same condition for
    /// a style map, if plain OpenDocument has one for it.
    /// </summary>
    private static string? CreateConditionText(ExcelConditionalFormat rule, ExcelConditionalRange range, Func<string?, string?> translate, out string? map) {
        map = null;
        string? formula = rule.Type == ExcelConditionalFormatType.CellIs ? null : translate(rule.Formulas.FirstOrDefault());
        if (formula != null) map = "is-true-formula(" + formula + ")";
        string? byFormula = formula == null ? null : "formula-is(" + formula + ")";
        string? Text(string name) => string.IsNullOrEmpty(rule.Text) ? byFormula : name + "(\"" + rule.Text!.Replace("\"", "\"\"") + "\")";
        switch (rule.Type) {
            case ExcelConditionalFormatType.CellIs:
                if (translate(rule.Formulas.FirstOrDefault()) is not { } first) return null;
                if (rule.Operator is ExcelConditionalFormattingOperator.Between or ExcelConditionalFormattingOperator.NotBetween) {
                    if (translate(rule.Formulas.Skip(1).FirstOrDefault()) is not { } second) return null;
                    if (TryReadNumber(first, out double low) && TryReadNumber(second, out double high) && low > high) (first, second) = (second, first);
                    string bounds = "between(" + first + "," + second + ")";
                    if (rule.Operator == ExcelConditionalFormattingOperator.NotBetween) bounds = "not-" + bounds;
                    map = "cell-content-is-" + bounds;
                    return bounds;
                }
                string? comparison = rule.Operator switch {
                    ExcelConditionalFormattingOperator.GreaterThan => ">",
                    ExcelConditionalFormattingOperator.GreaterThanOrEqual => ">=",
                    ExcelConditionalFormattingOperator.LessThan => "<",
                    ExcelConditionalFormattingOperator.LessThanOrEqual => "<=",
                    ExcelConditionalFormattingOperator.Equal => "=",
                    ExcelConditionalFormattingOperator.NotEqual => "!=",
                    _ => null
                };
                if (comparison == null) return null;
                map = "cell-content()" + comparison + first;
                return comparison + first;
            case ExcelConditionalFormatType.Expression or ExcelConditionalFormatType.ContainsBlanks or ExcelConditionalFormatType.NotContainsBlanks: return byFormula;
            case ExcelConditionalFormatType.ContainsText: return Text("contains-text");
            case ExcelConditionalFormatType.NotContainsText: return Text("not-contains-text");
            case ExcelConditionalFormatType.BeginsWith: return Text("begins-with");
            case ExcelConditionalFormatType.EndsWith: return Text("ends-with");
            case ExcelConditionalFormatType.ContainsErrors: return "is-error";
            case ExcelConditionalFormatType.NotContainsErrors: return "is-no-error";
            case ExcelConditionalFormatType.DuplicateValues: return "duplicate";
            case ExcelConditionalFormatType.UniqueValues: return "unique";
            case ExcelConditionalFormatType.Top10:
                return rule.TopBottomRank is uint rank and > 0
                    ? (rule.TopBottomBottom ? "bottom-" : "top-") + (rule.TopBottomPercent ? "percent(" : "elements(") + rank.ToString(CultureInfo.InvariantCulture) + ")" : null;
            case ExcelConditionalFormatType.AboveAverage:
                if (rule.AboveAverageStdDev is int and > 0) {
                    // A function takes up to 255 arguments, here one for each area.
                    if (range.Areas.Count > 255 || translate(CreateDeviationFormula(rule, range)) is not { } deviation) return null;
                    map = "is-true-formula(" + deviation + ")";
                    return "formula-is(" + deviation + ")";
                }
                return (rule.AboveAverageAbove ? "above-" : "below-") + (rule.AboveAverageEqual ? "equal-average" : "average");
            case ExcelConditionalFormatType.TimePeriod:
                return rule.TimePeriod is { } period ? "date-is:" + ConditionalDates.First(date => date.Period == period).Name : byFormula;
            default: return null;
        }
    }

    /// <summary>
    /// The Excel formula of an average with standard deviations, which OpenDocument has no condition for. Excel takes the deviation
    /// of the whole population and includes the bound itself.
    /// </summary>
    private static string CreateDeviationFormula(ExcelConditionalFormat rule, ExcelConditionalRange range) {
        static string Absolute(int row, int column) => "$" + ExcelA1.ColumnIndexToLetters(column) + "$" + row.ToString(CultureInfo.InvariantCulture);
        string cells = string.Join(",", range.Areas.Select(static area => Absolute(area.Row, area.Column) + ":" + Absolute(area.LastRow, area.LastColumn)));
        string cell = range.BaseCell.Substring(range.BaseCell.LastIndexOf('.') + 1);
        (string comparison, string sign) = rule.AboveAverageAbove ? (">=", "+") : ("<=", "-");
        return "AND(ISNUMBER(" + cell + ")," + cell + comparison + "AVERAGE(" + cells + ")" + sign
            + rule.AboveAverageStdDev!.Value.ToString(CultureInfo.InvariantCulture) + "*STDEVP(" + cells + "))";
    }

    private static readonly (string Name, ExcelConditionalTimePeriod Period)[] ConditionalDates = {
        ("today", ExcelConditionalTimePeriod.Today), ("yesterday", ExcelConditionalTimePeriod.Yesterday), ("tomorrow", ExcelConditionalTimePeriod.Tomorrow),
        ("last-7-days", ExcelConditionalTimePeriod.Last7Days), ("this-week", ExcelConditionalTimePeriod.ThisWeek), ("last-week", ExcelConditionalTimePeriod.LastWeek),
        ("next-week", ExcelConditionalTimePeriod.NextWeek), ("this-month", ExcelConditionalTimePeriod.ThisMonth), ("last-month", ExcelConditionalTimePeriod.LastMonth),
        ("next-month", ExcelConditionalTimePeriod.NextMonth)
    };

    private static bool TryReadNumber(string? text, out double number) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out number) && !double.IsNaN(number) && !double.IsInfinity(number);

    private static XElement? CreateColorScale(ExcelSheet sheet, ExcelConditionalFormat rule, Func<string?, string?> translate) {
        IReadOnlyList<OfficeColor?>? colors = null;
        if (rule.ColorScaleThresholds.Count is not (2 or 3) || !sheet.ResolveConditionalFormattingColors(rule).TryGetValue("color", out colors) ||
            colors.Count != rule.ColorScaleThresholds.Count) return null;
        var scale = new XElement(OdfNamespaces.CalcExt + "color-scale");
        for (int index = 0; index < colors.Count; index++) {
            ExcelConditionalFormatThreshold threshold = rule.ColorScaleThresholds[index];
            if (colors[index] is not { } color || CreateConditionalEntry("color-scale-entry", threshold.Type, threshold.Value, translate) is not { } entry) return null;
            entry.SetAttributeValue(OdfNamespaces.CalcExt + "color", ConditionalColor(color));
            scale.Add(entry);
        }
        return scale;
    }

    private static XElement? CreateDataBar(ExcelSheet sheet, ExcelConditionalFormat rule, ExcelConditionalFormat? extension, Func<string?, string?> translate, out bool incomplete) {
        ExcelConditionalFormat bar = extension ?? rule;
        incomplete = bar.DataBarBorder == true || bar.DataBarDirection == ExcelDataBarDirection.RightToLeft;
        bool extended = bar.Source == ExcelConditionalFormattingSource.Office2010Extension;
        IReadOnlyDictionary<string, IReadOnlyList<OfficeColor?>> colors = sheet.ResolveConditionalFormattingColors(bar);
        OfficeColor? Read(string name) => colors.TryGetValue(name, out IReadOnlyList<OfficeColor?>? found) ? found.FirstOrDefault() : null;
        OfficeColor? positive = Read(extended ? "fillColor" : "color");
        if (positive == null && extension != null && sheet.ResolveConditionalFormattingColors(rule).TryGetValue("color", out IReadOnlyList<OfficeColor?>? ordinary)) positive = ordinary.FirstOrDefault();
        if (positive is not { } fill || bar.DataBarThresholds.Count != 2) return null;
        OfficeColor negative = extended && bar.DataBarNegativeColorSameAsPositive != true ? Read("negativeFillColor") ?? fill : fill;
        // Excel draws a bar on at least a tenth and at most nine tenths of the cell unless the rule states otherwise.
        var element = new XElement(OdfNamespaces.CalcExt + "data-bar",
            new XAttribute(OdfNamespaces.CalcExt + "min-length", (bar.DataBarMinimumLength ?? 10U).ToString(CultureInfo.InvariantCulture)),
            new XAttribute(OdfNamespaces.CalcExt + "max-length", (bar.DataBarMaximumLength ?? 90U).ToString(CultureInfo.InvariantCulture)),
            new XAttribute(OdfNamespaces.CalcExt + "negative-color", ConditionalColor(negative)),
            new XAttribute(OdfNamespaces.CalcExt + "positive-color", ConditionalColor(fill)),
            new XAttribute(OdfNamespaces.CalcExt + "axis-color", ConditionalColor(Read("axisColor") ?? OfficeColor.Black)));
        // The bars of Excel 2007 have no axis.
        if (!extended || bar.DataBarAxisPosition == ExcelDataBarAxisPosition.None) element.SetAttributeValue(OdfNamespaces.CalcExt + "axis-position", "none");
        else if (bar.DataBarAxisPosition == ExcelDataBarAxisPosition.Middle) element.SetAttributeValue(OdfNamespaces.CalcExt + "axis-position", "middle");
        if (bar.DataBarGradient == false) element.SetAttributeValue(OdfNamespaces.CalcExt + "gradient", "false");
        if (!bar.DataBarShowValue) element.SetAttributeValue(OdfNamespaces.CalcExt + "show-value", "false");
        foreach (ExcelConditionalFormatThreshold threshold in bar.DataBarThresholds) {
            if (CreateConditionalEntry("formatting-entry", threshold.Type, threshold.Value, translate) is not { } entry) return null;
            element.Add(entry);
        }
        return element;
    }

    private static XElement? CreateIconSet(ExcelConditionalFormat rule, Func<string?, string?> translate) {
        // LibreOffice has no attribute for a reversed order, and showing the icons the other way round would mislead.
        if (rule.UnrecognizedIconSetToken != null || rule.IconSetReverse || rule.IconSetCustom == true || rule.IconSet == ExcelIconSet.NoIcons) return null;
        var element = new XElement(OdfNamespaces.CalcExt + "icon-set", new XAttribute(OdfNamespaces.CalcExt + "icon-set-type",
            (rule.IconSet ?? ExcelIconSet.ThreeTrafficLights1).ToOpenXmlToken()));
        if (!rule.IconSetShowValue) element.SetAttributeValue(OdfNamespaces.CalcExt + "show-value", "false");
        foreach (ExcelConditionalIconSetThreshold threshold in rule.IconSetThresholds) {
            if (CreateConditionalEntry("formatting-entry", threshold.Type, threshold.Value, translate) is not { } entry) return null;
            if (!threshold.GreaterThanOrEqual) entry.SetAttributeValue(OdfNamespaces.CalcExt + "greater_equal", "false");
            element.Add(entry);
        }
        return element.HasElements ? element : null;
    }

    private static readonly (string Name, ExcelConditionalFormatThresholdType Type)[] ConditionalEntryTypes = {
        ("minimum", ExcelConditionalFormatThresholdType.Minimum), ("maximum", ExcelConditionalFormatThresholdType.Maximum),
        ("auto-minimum", ExcelConditionalFormatThresholdType.AutoMinimum), ("auto-maximum", ExcelConditionalFormatThresholdType.AutoMaximum),
        ("number", ExcelConditionalFormatThresholdType.Number), ("percent", ExcelConditionalFormatThresholdType.Percent),
        ("percentile", ExcelConditionalFormatThresholdType.Percentile), ("formula", ExcelConditionalFormatThresholdType.Formula)
    };

    /// <summary>Whether a threshold is found from the cells, so that a value stated with it means nothing.</summary>
    private static bool IsFoundFromCells(ExcelConditionalFormatThresholdType type) => type is ExcelConditionalFormatThresholdType.Minimum
        or ExcelConditionalFormatThresholdType.Maximum or ExcelConditionalFormatThresholdType.AutoMinimum or ExcelConditionalFormatThresholdType.AutoMaximum;

    private static XElement? CreateConditionalEntry(string name, ExcelConditionalFormatThresholdType type, string? value, Func<string?, string?> translate) {
        if (IsFoundFromCells(type)) {
            value = "0";
        } else if (type == ExcelConditionalFormatThresholdType.Formula || !TryReadNumber(value, out _)) {
            // Excel also takes a formula where it says number.
            if (type is not (ExcelConditionalFormatThresholdType.Formula or ExcelConditionalFormatThresholdType.Number) || translate(value) is not { } formula) return null;
            type = ExcelConditionalFormatThresholdType.Formula;
            value = "=" + formula;
        }
        return new XElement(OdfNamespaces.CalcExt + name, new XAttribute(OdfNamespaces.CalcExt + "value", value!.Trim()),
            new XAttribute(OdfNamespaces.CalcExt + "type", ConditionalEntryTypes.First(entry => entry.Type == type).Name));
    }

    private static string ConditionalColor(OfficeColor color) => OdfColor.Format(color)!.ToLowerInvariant();

    /// <summary>The common style with the look of a rule. Rules that look the same share one.</summary>
    private static string GetConditionalStyleName(OdsDocument document, ExcelConditionalFormat rule, Dictionary<string, string> names) {
        string look = string.Join("|", rule.DifferentialFillColor?.ToString(), rule.DifferentialFontColor?.ToString(), rule.DifferentialFontBold?.ToString(),
            rule.DifferentialFontItalic?.ToString(), rule.DifferentialFontUnderlineStyle?.ToString(), rule.DifferentialFontStrikethrough?.ToString(),
            rule.DifferentialFontSize?.ToPoints().ToString(CultureInfo.InvariantCulture), rule.DifferentialFontName);
        if (names.TryGetValue(look, out string? name)) return name;
        name = "xlConditional_" + (names.Count + 1).ToString(CultureInfo.InvariantCulture);
        names.Add(look, name);
        OdfStyle style = document.Styles.CreateNamed(name, OdfStyleFamily.TableCell);
        if (rule.DifferentialFillColor is { } fill) style.BackgroundColor = fill;
        if (rule.DifferentialFontColor is { } color) style.Color = color;
        if (rule.DifferentialFontBold is { } bold) style.Bold = bold;
        if (rule.DifferentialFontItalic is { } italic) style.Italic = italic;
        if (rule.DifferentialFontUnderlineStyle is { } underline) style.UnderlineStyle = underline switch {
            OfficeTextDecorationStyle.SingleAccounting => OfficeTextDecorationStyle.Single,
            OfficeTextDecorationStyle.DoubleAccounting => OfficeTextDecorationStyle.Double,
            _ => underline
        };
        if (rule.DifferentialFontStrikethrough is { } strike) style.Strikethrough = strike;
        if (rule.DifferentialFontSize is { } size) style.FontSize = size;
        if (!string.IsNullOrWhiteSpace(rule.DifferentialFontName)) style.FontFamily = rule.DifferentialFontName;
        return name;
    }

    /// <summary>
    /// Repeats conditions as maps of the styles of the cells they cover. The list of the sheet has them all, so this stops where it
    /// would add far more cells or maps than the sheet has cells. Returns how many conditions cells in use lack.
    /// </summary>
    private static int RepeatAsStyleMaps(OdsDocument document, OdsSheet sheet, IReadOnlyList<ExcelConditionalRange> ranges, ExcelOdsExportOptions options,
        HashSet<(int Row, int Column)> materialized, ref long materializedCells) {
        if (ranges.Count == 0) return 0;
        int unmapped = 0;
        long blanksLeft = Math.Min(materialized.Count + 4096L, options.MaxCells - materializedCells), mapsLeft = 16L * (materialized.Count + 4096L);
        var rowsByColumn = new SortedList<int, List<int>>();
        foreach ((int column, List<int> rows) in materialized.GroupBy(static cell => cell.Column).Select(static group => (group.Key, group.Select(static cell => cell.Row).ToList()))) {
            rows.Sort();
            rowsByColumn.Add(column, rows);
        }
        // Cells that the same ranges cover share a number. It leads to the range that covers them last and to the number without it.
        var combinations = new List<(int Previous, int Range)> { (-1, -1) };
        var next = new Dictionary<(int Previous, int Range), int>();
        var cells = new Dictionary<(int Row, int Column), int>();
        for (int index = 0; index < ranges.Count; index++) {
            ExcelConditionalRange range = ranges[index];
            List<(int Row, int Column)>? filled = FindMaterialized(rowsByColumn, range.Areas, mapsLeft / range.Maps.Count);
            if (filled == null) {
                unmapped += range.Maps.Count;
                continue;
            }
            long blanks = range.CellCount - filled.Count;
            bool withBlanks = blanks <= blanksLeft && range.CellCount <= mapsLeft / range.Maps.Count;
            if (withBlanks) blanksLeft -= blanks;
            foreach ((int row, int column) in withBlanks ? range.Cells() : filled) {
                if (materialized.Add((row, column))) materializedCells++;
                cells.TryGetValue((row, column), out int previous);
                if (previous > 0 && combinations[previous].Range == index) continue;
                mapsLeft -= range.Maps.Count;
                if (!next.TryGetValue((previous, index), out int combination)) {
                    combination = combinations.Count;
                    combinations.Add((previous, index));
                    next.Add((previous, index), combination);
                }
                cells[(row, column)] = combination;
            }
        }

        var styles = new string?[combinations.Count];
        foreach (KeyValuePair<(int Row, int Column), int> entry in cells) {
            OdsCell cell = sheet.Cell(entry.Key.Row - 1L, entry.Key.Column - 1L);
            if (cell.IsCovered) continue;
            if (cell.StyleName != null) {
                // Every cell that was given a style has one of its own.
                AddMaps(document.Styles.Find(OdfStyleFamily.TableCell, cell.StyleName)!, entry.Value);
                continue;
            }
            if (styles[entry.Value] == null) {
                OdfStyle style = document.Styles.CreateAutomatic(OdfStyleFamily.TableCell, "xlCf");
                AddMaps(style, entry.Value);
                styles[entry.Value] = style.Name;
            }
            cell.StyleName = styles[entry.Value];
        }
        return unmapped;

        void AddMaps(OdfStyle style, int combination) {
            var order = new Stack<int>();
            for (; combination > 0; combination = combinations[combination].Previous) order.Push(combinations[combination].Range);
            foreach (int index in order)
                foreach ((string condition, string name) in ranges[index].Maps)
                    style.AddConditionalMap(condition, name, condition.IndexOf('[') < 0 ? null : ranges[index].BaseCell);
        }
    }

    /// <summary>The cells of the sheet within areas, or null when there are more than <paramref name="limit"/>.</summary>
    private static List<(int Row, int Column)>? FindMaterialized(SortedList<int, List<int>> rowsByColumn, IReadOnlyList<(int Row, int Column, int LastRow, int LastColumn)> areas, long limit) {
        var found = new List<(int Row, int Column)>();
        foreach ((int firstRow, int firstColumn, int lastRow, int lastColumn) in areas) {
            int low = 0, high = rowsByColumn.Count;
            while (low < high) {
                int middle = (low + high) / 2;
                if (rowsByColumn.Keys[middle] < firstColumn) low = middle + 1;
                else high = middle;
            }
            for (; low < rowsByColumn.Count && rowsByColumn.Keys[low] <= lastColumn; low++) {
                List<int> rows = rowsByColumn.Values[low];
                int start = rows.BinarySearch(firstRow);
                for (start = start < 0 ? ~start : start; start < rows.Count && rows[start] <= lastRow; start++) {
                    if (found.Count >= limit) return null;
                    found.Add((rows[start], rowsByColumn.Keys[low]));
                }
            }
        }
        return found;
    }

    private sealed class ExcelConditionalFormatExport {
        internal int Converted { get; set; }
        internal int Incomplete { get; set; }
        internal int Unsupported { get; set; }
        /// <summary>Conditions that the style maps of cells in use lack.</summary>
        internal int Unmapped { get; set; }
        /// <summary>The list for the end of the sheet, once all its rows are written.</summary>
        internal XElement? Formats { get; set; }
    }

    /// <summary>The cells that conditional rules of Excel cover, with what is written for them.</summary>
    private sealed class ExcelConditionalRange {
        private ExcelConditionalRange(IReadOnlyList<(int Row, int Column, int LastRow, int LastColumn)> areas, string address, string baseCell) {
            Areas = areas;
            Address = address;
            BaseCell = baseCell;
            CellCount = areas.Sum(static area => (area.LastRow - area.Row + 1L) * (area.LastColumn - area.Column + 1L));
        }

        internal IReadOnlyList<(int Row, int Column, int LastRow, int LastColumn)> Areas { get; }
        private string Address { get; }
        /// <summary>The cell that the relative references of the formulas count from.</summary>
        internal string BaseCell { get; }
        internal long CellCount { get; }
        internal List<(string Condition, string Style)> Maps { get; } = new();
        /// <summary>The format with the conditions of these cells. The first one that is true decides, in their order.</summary>
        internal XElement? Conditions { get; set; }
        /// <summary>The place of these conditions among those of the sheet, or -1 before the first one.</summary>
        internal int Group { get; set; } = -1;

        /// <summary>The same cells, for the conditions that follow those of overlapping cells.</summary>
        internal ExcelConditionalRange Again() => new(Areas, Address, BaseCell);

        internal XElement CreateFormat(XElement content) => new(OdfNamespaces.CalcExt + "conditional-format",
            new XAttribute(OdfNamespaces.CalcExt + "target-range-address", Address), content);

        internal IEnumerable<(int Row, int Column)> Cells() {
            foreach ((int firstRow, int firstColumn, int lastRow, int lastColumn) in Areas)
                for (int row = firstRow; row <= lastRow; row++)
                    for (int column = firstColumn; column <= lastColumn; column++) yield return (row, column);
        }

        /// <summary>Reads the reference list of a rule as far as it lies within the limits, or null when nothing does.</summary>
        internal static ExcelConditionalRange? Parse(string text, string sheetName, ExcelOdsExportOptions options) {
            string prefix = (sheetName.All(static character => character < 128 && char.IsLetterOrDigit(character) || character == '_') && !char.IsDigit(sheetName[0])
                ? sheetName : "'" + sheetName.Replace("'", "''") + "'") + ".";
            var areas = new List<(int Row, int Column, int LastRow, int LastColumn)>();
            var address = new System.Text.StringBuilder();
            if (!ExcelSheet.TryGetRuleOrigin(text, out var origin)) return null;
            foreach (string part in text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                if (!SpreadsheetRangeReference.TryParse(part, SpreadsheetAddressDialect.ExcelA1, out SpreadsheetRangeReference? parsed)) return null;
                SpreadsheetCellReference start = parsed!.Start, end = parsed.End ?? parsed.Start;
                int row = (int)(start.Row ?? 1), column = start.Column ?? 1;
                int lastRow = (int)Math.Min(end.Row ?? options.MaxRows, options.MaxRows), lastColumn = Math.Min(end.Column ?? options.MaxColumns, options.MaxColumns);
                if (lastRow < row || lastColumn < column) continue;
                areas.Add((row, column, lastRow, lastColumn));
                if (address.Length > 0) address.Append(' ');
                address.Append(prefix).Append(SpreadsheetAddressConverter.ToA1(row, column)).Append(':').Append(prefix).Append(SpreadsheetAddressConverter.ToA1(lastRow, lastColumn));
            }
            return areas.Count == 0 ? null : new ExcelConditionalRange(areas, address.ToString(), prefix + SpreadsheetAddressConverter.ToA1(origin.Row, origin.Column));
        }
    }
}
