using OfficeIMO.GoogleWorkspace;
using System.Globalization;

namespace OfficeIMO.Excel.GoogleSheets {
    internal static partial class GoogleSheetsBatchCompiler {
        private const string ChartDataSheetName = "_OfficeIMO_ChartData";

        private static void AppendDimensionGroups(GoogleSheetsBatch batch, ExcelWorksheetInfo worksheet, int columnCount) {
            AppendDimensionGroups(
                batch,
                worksheet.Name,
                GoogleSheetsDimensionKind.Rows,
                worksheet.Rows.Where(row => row.OutlineLevel.GetValueOrDefault() > 0)
                    .Select(row => (Start: row.Index - 1, End: row.Index, Level: row.OutlineLevel!.Value)));
            AppendDimensionGroups(
                batch,
                worksheet.Name,
                GoogleSheetsDimensionKind.Columns,
                worksheet.Columns.Where(column => column.OutlineLevel.GetValueOrDefault() > 0 && column.StartIndex <= columnCount)
                    .Select(column => (Start: column.StartIndex - 1, End: Math.Min(column.EndIndex, columnCount), Level: column.OutlineLevel!.Value)));
        }

        private static void AppendDimensionGroups(
            GoogleSheetsBatch batch,
            string sheetName,
            GoogleSheetsDimensionKind kind,
            IEnumerable<(int Start, int End, byte Level)> definitions) {
            var items = definitions.OrderBy(item => item.Start).ToArray();
            byte maxLevel = items.Length == 0 ? (byte)0 : items.Max(item => item.Level);
            for (byte level = 1; level <= maxLevel; level++) {
                int? start = null;
                int end = 0;
                foreach (var item in items.Where(item => item.Level >= level)) {
                    if (!start.HasValue || item.Start > end) {
                        if (start.HasValue) AddDimensionGroup(batch, sheetName, kind, start.Value, end);
                        start = item.Start;
                        end = item.End;
                    } else {
                        end = Math.Max(end, item.End);
                    }
                }
                if (start.HasValue) AddDimensionGroup(batch, sheetName, kind, start.Value, end);
            }
        }

        private static void AddDimensionGroup(GoogleSheetsBatch batch, string sheetName, GoogleSheetsDimensionKind kind, int start, int end) {
            batch.Add(new GoogleSheetsAddDimensionGroupRequest {
                SheetName = sheetName,
                DimensionKind = kind,
                StartIndex = start,
                EndIndexExclusive = end,
            });
        }

        private static void AppendConditionalFormatting(GoogleSheetsBatch batch, ExcelSheet sheet, TranslationReport report) {
            int index = 0;
            foreach (ExcelConditionalFormat rule in sheet.GetConditionalFormattingRules().OrderBy(rule => rule.Priority)) {
                if (!TryMapConditionalRule(rule, out string conditionType, out IReadOnlyList<string> values)) {
                    report.Add(
                        OfficeDiagnosticSeverity.Warning,
                        "ConditionalFormatting",
                        $"Conditional-formatting rule '{rule.Type}' on '{sheet.Name}!{rule.Range}' has no Google Sheets equivalent and was skipped.",
                        code: "SHEETS.CONDITIONAL_FORMAT.UNSUPPORTED",
                        action: TranslationAction.Skip,
                        targetId: sheet.Name);
                    continue;
                }

                GoogleSheetsCellStyle format = BuildConditionalFormat(rule, report, sheet.Name);
                foreach ((string range, IReadOnlyList<string> rangeValues) in SplitConditionalRule(sheet, rule.Range, conditionType, values)) {
                    batch.Add(new GoogleSheetsAddConditionalFormatRuleRequest {
                        SheetName = sheet.Name,
                        A1Range = range,
                        Index = index++,
                        ConditionType = conditionType,
                        Values = rangeValues,
                        Format = format,
                    });
                }
            }
        }

        private static string[] SplitAreas(string range) => ExcelSheet.GetDisjointAreas(range);

        /// <summary>
        /// Gives the ranges and values to send for a rule. Excel's relative references count from the top left corner of the
        /// rectangle around all areas. The area that starts there goes first; without one, each area gets a rule of its own.
        /// </summary>
        private static IEnumerable<(string Range, IReadOnlyList<string> Values)> SplitConditionalRule(
            ExcelSheet sheet, string range, string conditionType, IReadOnlyList<string> values) {
            string[] areas = SplitAreas(range);
            range = string.Join(" ", areas);
            if (areas.Length < 2 || !ExcelSheet.TryGetRuleOrigin(range, out var origin)) return new[] { (range, values) };
            var starts = areas.Select(static area => ExcelSheet.TryGetRuleOrigin(area, out var start) ? start : default).ToArray();
            int first = Array.IndexOf(starts, origin);
            if (first >= 0) return new[] { (string.Join(" ", areas.Skip(first).Take(1).Concat(areas.Where((_, index) => index != first))), values) };
            if (conditionType != "CUSTOM_FORMULA" && !conditionType.StartsWith("NUMBER_", StringComparison.Ordinal)) return new[] { (range, values) };
            string[][] moved = starts.Select(start => values.Select(value => value.StartsWith("=", StringComparison.Ordinal)
                ? "=" + sheet.RebaseRuleFormula(value.Substring(1), origin, start)
                : sheet.RebaseRuleFormula(value, origin, start)).ToArray()).ToArray();
            return moved.All(item => item.SequenceEqual(values)) ? new[] { (range, values) }
                : areas.Select((area, index) => (area, (IReadOnlyList<string>)moved[index])).ToArray();
        }

        /// <summary>Native AARRGGBB text for a literal color; null for missing colors and unresolved theme roles.</summary>
        internal static string? ToLiteralArgb(OfficeColor? value) =>
            value is OfficeColor color && !color.IsThemeRole ? color.ToArgbHex() : null;

        internal static bool TryMapConditionalRule(ExcelConditionalFormat rule, out string conditionType, out IReadOnlyList<string> values) {
            conditionType = string.Empty;
            values = rule.Formulas;
            string type = rule.Type?.ToString() ?? string.Empty;
            string op = rule.Operator?.ToString() ?? string.Empty;
            if (type.Equals("CellIs", StringComparison.OrdinalIgnoreCase)) {
                conditionType = op.ToUpperInvariant() switch {
                    "BETWEEN" => "NUMBER_BETWEEN",
                    "NOTBETWEEN" => "NUMBER_NOT_BETWEEN",
                    "EQUAL" => "NUMBER_EQ",
                    "NOTEQUAL" => "NUMBER_NOT_EQ",
                    "GREATERTHAN" => "NUMBER_GREATER",
                    "GREATERTHANOREQUAL" => "NUMBER_GREATER_THAN_EQ",
                    "LESSTHAN" => "NUMBER_LESS",
                    "LESSTHANOREQUAL" => "NUMBER_LESS_THAN_EQ",
                    _ => string.Empty,
                };
            } else if (type.Equals("Expression", StringComparison.OrdinalIgnoreCase)) {
                conditionType = "CUSTOM_FORMULA";
                values = values.Select(value => string.IsNullOrWhiteSpace(value) || value.StartsWith("=", StringComparison.Ordinal)
                    ? value
                    : "=" + value).ToArray();
            } else if (type.Equals("ContainsText", StringComparison.OrdinalIgnoreCase)) {
                conditionType = "TEXT_CONTAINS";
                values = new[] { rule.Text ?? rule.Formulas?.FirstOrDefault() ?? string.Empty };
            } else if (type.Equals("NotContainsText", StringComparison.OrdinalIgnoreCase)) {
                conditionType = "TEXT_NOT_CONTAINS";
                values = new[] { rule.Text ?? rule.Formulas?.FirstOrDefault() ?? string.Empty };
            } else if (type.Equals("BeginsWith", StringComparison.OrdinalIgnoreCase)) {
                conditionType = "TEXT_STARTS_WITH";
                values = new[] { rule.Text ?? string.Empty };
            } else if (type.Equals("EndsWith", StringComparison.OrdinalIgnoreCase)) {
                conditionType = "TEXT_ENDS_WITH";
                values = new[] { rule.Text ?? string.Empty };
            } else if (type.Equals("ContainsBlanks", StringComparison.OrdinalIgnoreCase)) {
                conditionType = "BLANK";
                values = Array.Empty<string>();
            } else if (type.Equals("NotContainsBlanks", StringComparison.OrdinalIgnoreCase)) {
                conditionType = "NOT_BLANK";
                values = Array.Empty<string>();
            } else if (type.Equals("DuplicateValues", StringComparison.OrdinalIgnoreCase)) {
                conditionType = "CUSTOM_FORMULA";
                values = new[] { $"={CountInAreas(rule.Range)}>1" };
            } else if (type.Equals("UniqueValues", StringComparison.OrdinalIgnoreCase)) {
                conditionType = "CUSTOM_FORMULA";
                values = new[] { $"={CountInAreas(rule.Range)}=1" };
            }
            return conditionType.Length > 0;
        }

        private static string CountInAreas(string range) {
            string cell = ExcelSheet.TryGetRuleOrigin(range, out var origin) ? ExcelA1.CellReference(origin.Row, origin.Column) : FirstCell(range);
            return string.Join("+", SplitAreas(range).Select(area => $"COUNTIF({AbsoluteRange(area)},{cell})"));
        }

        private static string AbsoluteRange(string range) {
            string value = range;
            string prefix = string.Empty;
            int bang = value.LastIndexOf('!');
            if (bang >= 0) {
                prefix = value.Substring(0, bang + 1);
                value = value.Substring(bang + 1);
            }

            string normalized = value.Replace("$", string.Empty);
            if (!ExcelA1.TryParseRange(normalized, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                (firstRow, firstColumn) = ExcelA1.ParseCellRef(normalized);
                return firstRow > 0 && firstColumn > 0 ? prefix + "$" + ExcelA1.ColumnIndexToLetters(firstColumn) + "$" + firstRow.ToString(CultureInfo.InvariantCulture) : range;
            }

            return prefix
                + "$" + ExcelA1.ColumnIndexToLetters(firstColumn) + "$" + firstRow.ToString(CultureInfo.InvariantCulture)
                + ":$" + ExcelA1.ColumnIndexToLetters(lastColumn) + "$" + lastRow.ToString(CultureInfo.InvariantCulture);
        }

        private static string FirstCell(string range) {
            string value = range;
            int bang = value.LastIndexOf('!');
            if (bang >= 0) value = value.Substring(bang + 1);
            int colon = value.IndexOf(':');
            return (colon >= 0 ? value.Substring(0, colon) : value).Replace("$", string.Empty);
        }

        private static GoogleSheetsCellStyle BuildConditionalFormat(
            ExcelConditionalFormat rule,
            TranslationReport report,
            string sheetName) {
            if (rule.DifferentialFontUnderline == true
                || !string.IsNullOrWhiteSpace(rule.DifferentialFontName)
                || rule.DifferentialFontSize.HasValue
                || rule.DifferentialBorder != null
                || rule.DifferentialNumberFormat != null) {
                report.Add(
                    OfficeDiagnosticSeverity.Information,
                    "ConditionalFormatting",
                    $"Conditional-formatting rule on '{sheetName}!{rule.Range}' contains a number format, underline, font family/size, or border styling that Google Sheets boolean rules cannot accept; those attributes were omitted.",
                    code: "SHEETS.CONDITIONAL_FORMAT.STYLE_REDUCED",
                    action: TranslationAction.Preserve,
                    targetId: sheetName);
            }
            return new GoogleSheetsCellStyle {
                Bold = rule.DifferentialFontBold == true,
                Italic = rule.DifferentialFontItalic == true,
                Strikethrough = rule.DifferentialFontStrikethrough == true,
                StrikethroughSpecified = rule.DifferentialFontStrikethrough.HasValue,
                FontColorArgb = ToLiteralArgb(rule.DifferentialFontColor),
                FillColorArgb = ToLiteralArgb(rule.DifferentialFillColor),
            };
        }

        private static void AppendCharts(
            GoogleSheetsBatch batch,
            ExcelSheet sourceSheet,
            ExcelWorksheetInfo worksheet,
            TranslationReport report,
            UnsupportedFeatureMode? policy) {
            foreach (ExcelChart chart in sourceSheet.ClassicCharts) {
                if (!chart.TryGetSnapshot(out ExcelChartInfo snapshot)
                    || !TryMapChartType(snapshot.ChartType, out string chartType)) {
                    HandleAdvancedUnsupported(report, "Charts", global::OfficeIMO.OfficeDiagnosticCodes.UnsupportedChart, snapshot?.Name ?? "chart", policy);
                    continue;
                }

                IReadOnlyList<double>? scatterDomain = null;
                if (chartType == "SCATTER" && !TryGetScatterDomain(snapshot.SourceData, out scatterDomain)) {
                    HandleAdvancedUnsupported(
                        report,
                        "Charts",
                        global::OfficeIMO.OfficeDiagnosticCodes.SheetsChartScatterXValuesUnsupported,
                        snapshot.Name,
                        policy);
                    continue;
                }

                int dataRowCount = scatterDomain?.Count ?? snapshot.SourceData.Categories.Count;
                if (!HasAlignedChartSeries(snapshot.SourceData, dataRowCount)) {
                    HandleAdvancedUnsupported(
                        report,
                        "Charts",
                        global::OfficeIMO.OfficeDiagnosticCodes.SheetsChartSeriesLengthUnsupported,
                        snapshot.Name,
                        policy);
                    continue;
                }

                GoogleSheetsUpdateCellsRequest data = GetOrCreateChartDataRequest(batch, out string chartDataSheetName);
                int startRow = data.Cells.Count == 0 ? 0 : data.Cells.Max(cell => cell.RowIndex) + 2;
                data.AddCell(new GoogleSheetsCellData { RowIndex = startRow, ColumnIndex = 0, Value = GoogleSheetsCellValue.String(scatterDomain == null ? "Category" : "X") });
                for (int seriesIndex = 0; seriesIndex < snapshot.SourceData.Series.Count; seriesIndex++) {
                    data.AddCell(new GoogleSheetsCellData { RowIndex = startRow, ColumnIndex = seriesIndex + 1, Value = GoogleSheetsCellValue.String(snapshot.SourceData.Series[seriesIndex].Name) });
                }
                for (int row = 0; row < dataRowCount; row++) {
                    data.AddCell(new GoogleSheetsCellData {
                        RowIndex = startRow + row + 1,
                        ColumnIndex = 0,
                        Value = scatterDomain == null
                            ? GoogleSheetsCellValue.String(snapshot.SourceData.Categories[row])
                            : GoogleSheetsCellValue.Number(scatterDomain[row]),
                    });
                    for (int seriesIndex = 0; seriesIndex < snapshot.SourceData.Series.Count; seriesIndex++) {
                        data.AddCell(new GoogleSheetsCellData { RowIndex = startRow + row + 1, ColumnIndex = seriesIndex + 1, Value = GoogleSheetsCellValue.Number(snapshot.SourceData.Series[seriesIndex].Values[row]) });
                    }
                }
                ResizeChartDataSheet(batch, chartDataSheetName, data);

                batch.Add(new GoogleSheetsAddChartRequest {
                    SheetName = worksheet.Name,
                    Title = snapshot.Title ?? snapshot.Name,
                    ChartType = chartType,
                    DataSheetName = chartDataSheetName,
                    DataStartRowIndex = startRow,
                    DataRowCount = dataRowCount + 1,
                    SeriesCount = snapshot.SourceData.Series.Count,
                    AnchorRowIndex = Math.Max(0, snapshot.RowIndex - 1),
                    AnchorColumnIndex = Math.Max(0, snapshot.ColumnIndex - 1),
                });
            }
        }

        internal static bool HasAlignedChartSeries(ExcelChartData data, int dataRowCount) {
            return data.Series.All(series => series.Values.Count == dataRowCount);
        }

        private static bool TryGetScatterDomain(ExcelChartData data, out IReadOnlyList<double>? domain) {
            domain = null;
            IReadOnlyList<double>? firstExplicit = data.Series.Select(series => series.XValues).FirstOrDefault(values => values != null);
            if (firstExplicit != null) {
                if (data.Series.Any(series => series.XValues == null
                        || series.XValues.Count != firstExplicit.Count
                        || !series.XValues.SequenceEqual(firstExplicit))) {
                    return false;
                }
                domain = firstExplicit;
                return true;
            }

            var parsed = new List<double>(data.Categories.Count);
            foreach (string category in data.Categories) {
                if (!OfficeIMO.OfficeRoundTripNumberText.TryParseFinite(category, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out double value)) {
                    return false;
                }
                parsed.Add(value);
            }
            if (parsed.Count == 0 || data.Series.Any(series => series.Values.Count != parsed.Count)) {
                return false;
            }
            domain = parsed;
            return true;
        }

        private static GoogleSheetsUpdateCellsRequest GetOrCreateChartDataRequest(
            GoogleSheetsBatch batch,
            out string chartDataSheetName) {
            chartDataSheetName = string.IsNullOrWhiteSpace(batch.ChartDataSheetName)
                ? BuildUniqueChartDataSheetName(batch.Requests.OfType<GoogleSheetsAddSheetRequest>().Select(request => request.SheetName))
                : batch.ChartDataSheetName!;
            batch.ChartDataSheetName = chartDataSheetName;
            string existingSheetName = chartDataSheetName;
            GoogleSheetsUpdateCellsRequest? existing = batch.Requests.OfType<GoogleSheetsUpdateCellsRequest>()
                .FirstOrDefault(request => string.Equals(request.SheetName, existingSheetName, StringComparison.OrdinalIgnoreCase));
            if (existing != null) return existing;

            int index = batch.Requests.OfType<GoogleSheetsAddSheetRequest>().Select(request => request.SheetIndex).DefaultIfEmpty(-1).Max() + 1;
            batch.Add(new GoogleSheetsAddSheetRequest {
                SheetName = chartDataSheetName,
                SheetIndex = index,
                Hidden = true,
                HideGridlines = true,
                RowCount = DefaultGoogleSheetsRowCount,
                ColumnCount = DefaultGoogleSheetsColumnCount,
            });
            var created = new GoogleSheetsUpdateCellsRequest { SheetName = chartDataSheetName };
            batch.Add(created);
            return created;
        }

        private static void ResizeChartDataSheet(
            GoogleSheetsBatch batch,
            string chartDataSheetName,
            GoogleSheetsUpdateCellsRequest data) {
            GoogleSheetsAddSheetRequest sheet = batch.Requests.OfType<GoogleSheetsAddSheetRequest>()
                .Single(request => string.Equals(request.SheetName, chartDataSheetName, StringComparison.OrdinalIgnoreCase));
            sheet.RowCount = Math.Max(sheet.RowCount, data.Cells.Max(cell => cell.RowIndex) + 1);
            sheet.ColumnCount = Math.Max(sheet.ColumnCount, data.Cells.Max(cell => cell.ColumnIndex) + 1);
        }

        private static string BuildUniqueChartDataSheetName(IEnumerable<string> reservedSheetNames) {
            var reserved = new HashSet<string>(reservedSheetNames, StringComparer.OrdinalIgnoreCase);
            if (!reserved.Contains(ChartDataSheetName)) return ChartDataSheetName;

            for (int suffix = 2; ; suffix++) {
                string candidate = ChartDataSheetName + "_" + suffix.ToString(CultureInfo.InvariantCulture);
                if (!reserved.Contains(candidate)) return candidate;
            }
        }

        private static bool TryMapChartType(OfficeChartType type, out string chartType) {
            chartType = type switch {
                OfficeChartType.ColumnClustered or OfficeChartType.ColumnStacked or OfficeChartType.ColumnStacked100 => "COLUMN",
                OfficeChartType.BarClustered or OfficeChartType.BarStacked or OfficeChartType.BarStacked100 => "BAR",
                OfficeChartType.Line or OfficeChartType.LineStacked or OfficeChartType.LineStacked100 => "LINE",
                OfficeChartType.Area or OfficeChartType.AreaStacked or OfficeChartType.AreaStacked100 => "AREA",
                OfficeChartType.Pie or OfficeChartType.Doughnut => "PIE",
                OfficeChartType.Scatter => "SCATTER",
                _ => string.Empty,
            };
            return chartType.Length > 0;
        }

        private sealed class NativePivotCompilation {
            internal NativePivotCompilation(string outputRange, GoogleSheetsAddPivotTableRequest request) {
                OutputRange = outputRange;
                Request = request;
            }

            internal string OutputRange { get; }
            internal GoogleSheetsAddPivotTableRequest Request { get; }
        }

        private static IReadOnlyList<NativePivotCompilation> CompilePivotTables(
            ExcelSheet sourceSheet,
            ExcelWorkbookInfo workbook,
            TranslationReport report,
            UnsupportedFeatureMode? policy) {
            var compilations = new List<NativePivotCompilation>();
            foreach (ExcelPivotTableInfo pivot in sourceSheet.GetPivotTables()) {
                if (pivot.CalculatedFields.Count > 0 || pivot.Groupings.Count > 0 || pivot.Filters.Count > 0
                    || (pivot.HasValuesAxisField && !pivot.ValuesAxis.HasValue)
                    || (pivot.HasValuesAxisField && pivot.ValuesAxisPosition != (pivot.ValuesAxis == ExcelPivotTableAxis.AxisRow ? pivot.RowSourceFields.Count : pivot.ColumnSourceFields.Count))
                    || string.IsNullOrWhiteSpace(pivot.SourceSheet) || string.IsNullOrWhiteSpace(pivot.SourceRange)
                    || !TryGetDestination(pivot.Location, out int destinationRow, out int destinationColumn)
                    || !TryBuildPivotFields(pivot, workbook, out var rows, out var columns, out var values)) {
                    HandleAdvancedUnsupported(report, "PivotTables", global::OfficeIMO.OfficeDiagnosticCodes.SheetsPivotTableUnsupported, pivot.Name, policy);
                    continue;
                }
                var request = new GoogleSheetsAddPivotTableRequest {
                    SheetName = pivot.SheetName,
                    DestinationRowIndex = destinationRow,
                    DestinationColumnIndex = destinationColumn,
                    SourceSheetName = pivot.SourceSheet!,
                    SourceA1Range = pivot.SourceRange!,
                    Rows = rows,
                    Columns = columns,
                    Values = values,
                    ValueLayout = pivot.ValuesAxis == ExcelPivotTableAxis.AxisRow ? "VERTICAL" : "HORIZONTAL",
                };
                compilations.Add(new NativePivotCompilation(pivot.Location!, request));
            }

            return compilations;
        }

        private static bool TryBuildPivotFields(
            ExcelPivotTableInfo pivot,
            ExcelWorkbookInfo workbook,
            out IReadOnlyList<GoogleSheetsPivotGroup> rows,
            out IReadOnlyList<GoogleSheetsPivotGroup> columns,
            out IReadOnlyList<GoogleSheetsPivotValue> values) {
            rows = Array.Empty<GoogleSheetsPivotGroup>();
            columns = Array.Empty<GoogleSheetsPivotGroup>();
            values = Array.Empty<GoogleSheetsPivotValue>();
            ExcelWorksheetInfo? source = workbook.Worksheets.FirstOrDefault(sheet => string.Equals(sheet.Name, pivot.SourceSheet, StringComparison.OrdinalIgnoreCase));
            if (source == null || !ExcelA1.TryParseRange(pivot.SourceRange!, out int startRow, out int startColumn, out _, out int endColumn)) return false;
            var headers = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelCellInfo cell in source.Cells.Where(cell =>
                         cell.Row == startRow
                         && cell.Column >= startColumn
                         && cell.Column <= endColumn)) {
                string caption = Convert.ToString(cell.Value) ?? string.Empty;
                if (headers.ContainsKey(caption)) return false;
                headers[caption] = cell.Column - startColumn;
            }
            if (headers.Count == 0) return false;
            if (pivot.RowSourceFields.Any(field => !headers.ContainsKey(field))
                || pivot.ColumnSourceFields.Any(field => !headers.ContainsKey(field))
                || pivot.DataFields.Any(field => !headers.ContainsKey(field.FieldName))) return false;
            rows = pivot.RowSourceFields.Select(field => new GoogleSheetsPivotGroup { SourceColumnOffset = headers[field], ShowTotals = pivot.RowGrandTotals != false }).ToArray();
            columns = pivot.ColumnSourceFields.Select(field => new GoogleSheetsPivotGroup { SourceColumnOffset = headers[field], ShowTotals = pivot.ColumnGrandTotals != false }).ToArray();
            values = pivot.DataFields.Select(field => new GoogleSheetsPivotValue {
                SourceColumnOffset = headers[field.FieldName],
                SummarizeFunction = MapAggregate(field.Function),
                Name = field.DisplayName,
            }).ToArray();
            return values.Count > 0;
        }

        private static bool TryGetDestination(string? location, out int row, out int column) {
            row = column = 0;
            if (string.IsNullOrWhiteSpace(location)) return false;
            string first = location!.Split(':')[0].Replace("$", string.Empty);
            (int parsedRow, int parsedColumn) = ExcelA1.ParseCellRef(first);
            if (parsedRow <= 0 || parsedColumn <= 0) return false;
            row = parsedRow - 1;
            column = parsedColumn - 1;
            return true;
        }

        private static string MapAggregate(ExcelPivotDataFunction function) {
            if (function == ExcelPivotDataFunction.Average) return "AVERAGE";
            if (function == ExcelPivotDataFunction.Count) return "COUNTA";
            if (function == ExcelPivotDataFunction.CountNumbers) return "COUNT";
            if (function == ExcelPivotDataFunction.Maximum) return "MAX";
            if (function == ExcelPivotDataFunction.Minimum) return "MIN";
            if (function == ExcelPivotDataFunction.Product) return "PRODUCT";
            if (function == ExcelPivotDataFunction.StandardDeviation) return "STDEV";
            if (function == ExcelPivotDataFunction.StandardDeviationP) return "STDEVP";
            if (function == ExcelPivotDataFunction.Variance) return "VAR";
            if (function == ExcelPivotDataFunction.VarianceP) return "VARP";
            return "SUM";
        }

        // A null mode means LossPolicy is Fail, which refuses the content instead of choosing a fallback.
        private static void HandleAdvancedUnsupported(TranslationReport report, string feature, string code, string target, UnsupportedFeatureMode? mode) {
            OfficeDiagnosticSeverity severity = mode == UnsupportedFeatureMode.Skip ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Error;
            report.Add(severity, feature, $"'{target}' uses {feature} features outside the native Google Sheets matrix.", code: code,
                action: mode == UnsupportedFeatureMode.Skip ? TranslationAction.Skip : TranslationAction.Fail, targetId: target);
        }
    }
}
