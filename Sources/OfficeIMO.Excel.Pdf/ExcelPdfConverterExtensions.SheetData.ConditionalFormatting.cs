using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static ConditionalFillData? ReadConditionalFillData(ExcelSheet? workbookSheet, object?[,] values, ref ExcelCellStyleInfo?[,]? styles, string?[,]? cellReferences, ExcelPdfExportOptions options) {
            if (!options.Uses(ExcelPdfWorksheetFeatures.CellStyles) || workbookSheet == null || cellReferences == null) {
                return null;
            }

            // Each kind is painted from the last rule to the first, so the rule with the best priority stays on top.
            IReadOnlyList<ExcelConditionalFormat> rules = workbookSheet.GetConditionalFormattingRules()
                .OrderBy(static rule => rule.Priority > 0 ? rule.Priority : long.MaxValue).ToArray();
            if (rules.Count == 0) {
                return null;
            }

            var fills = new Dictionary<(int Row, int Column), string>();
            var scalePriorities = new Dictionary<(int Row, int Column), long>();
            var dataBars = new Dictionary<(int Row, int Column), ConditionalDataBarCell>();
            var icons = new Dictionary<(int Row, int Column), ConditionalIconCell>();
            var hiddenValues = new HashSet<(int Row, int Column)>();
            foreach (ExcelConditionalFormat rule in rules
                .Where(rule => rule.Type == ExcelConditionalFormatType.ColorScale && rule.ColorScaleColors.Count >= 2)
                .Reverse()) {
                if (!TryGetRgb(rule.ColorScaleColors[0], out _, out _, out _) ||
                    !TryGetRgb(rule.ColorScaleColors[rule.ColorScaleColors.Count - 1], out _, out _, out _)) {
                    continue;
                }

                ExcelCellAreas areas = ExcelCellAreas.Parse(rule.Range);
                var candidates = new List<(int Row, int Column, double Value)>();
                for (int row = 0; row < values.GetLength(0); row++) {
                    for (int column = 0; column < values.GetLength(1); column++) {
                        string? cellReference = cellReferences[row, column];
                        if (!string.IsNullOrWhiteSpace(cellReference) &&
                            IsCellReferenceInAreas(cellReference!, areas) &&
                            TryGetConditionalNumericValue(values[row, column], out double numericValue)) {
                            candidates.Add((row, column, numericValue));
                        }
                    }
                }

                if (candidates.Count == 0) {
                    continue;
                }

                IReadOnlyList<double> candidateValues = candidates.Select(candidate => candidate.Value).ToArray();
                if (!ExcelConditionalFormatThresholds.TryCreateColorScaleEvaluator(
                        candidateValues,
                        rule.ColorScaleColors,
                        rule.ColorScaleThresholds,
                        out ExcelConditionalFormatThresholds.ColorScaleEvaluator? colorScale) ||
                    colorScale == null) {
                    continue;
                }
                foreach (var candidate in candidates) {
                    fills[(candidate.Row, candidate.Column)] = colorScale.GetRgbHex(candidate.Value);
                    scalePriorities[(candidate.Row, candidate.Column)] = rule.Priority > 0 ? rule.Priority : long.MaxValue;
                }
            }

            foreach (ExcelConditionalFormat rule in rules
                .Where(rule => rule.Type == ExcelConditionalFormatType.DataBar && LiteralArgb(rule.DataBarColor) != null)
                .Reverse()) {
                ExcelCellAreas areas = ExcelCellAreas.Parse(rule.Range);
                var candidates = new List<(int Row, int Column, double Value)>();
                for (int row = 0; row < values.GetLength(0); row++) {
                    for (int column = 0; column < values.GetLength(1); column++) {
                        string? cellReference = cellReferences[row, column];
                        if (!string.IsNullOrWhiteSpace(cellReference) &&
                            IsCellReferenceInAreas(cellReference!, areas) &&
                            TryGetConditionalNumericValue(values[row, column], out double numericValue)) {
                            candidates.Add((row, column, numericValue));
                        }
                    }
                }

                if (candidates.Count == 0) {
                    continue;
                }

                IReadOnlyList<double> candidateValues = candidates.Select(candidate => candidate.Value).ToArray();
                (double min, double max) = ExcelConditionalFormatThresholds.ResolveDataBarRange(candidateValues, rule.DataBarThresholds);
                // Excel paints data bars as a gradient that fades to white, so the value on
                // top stays readable. A flat fill takes the gradient's average tint.
                string dataBarColor = LiteralArgb(rule.DataBarColor)!;
                string barColor = rule.DataBarGradient != false ? BlendTowardWhite(dataBarColor, 0.5D) : dataBarColor;
                foreach (var candidate in candidates) {
                    (double startRatio, double ratio) = ExcelConditionalFormatThresholds.GetDataBarGeometry(candidate.Value, min, max);
                    var key = (candidate.Row, candidate.Column);
                    dataBars[key] = new ConditionalDataBarCell(barColor, startRatio, ratio);
                    if (rule.DataBarShowValue) hiddenValues.Remove(key);
                    else hiddenValues.Add(key);
                }
            }

            foreach (ExcelConditionalFormat rule in rules
                .Where(rule => rule.Type == ExcelConditionalFormatType.IconSet && rule.IconSet.HasValue)
                .Reverse()) {
                ExcelCellAreas areas = ExcelCellAreas.Parse(rule.Range);
                var candidates = new List<(int Row, int Column, double Value)>();
                for (int row = 0; row < values.GetLength(0); row++) {
                    for (int column = 0; column < values.GetLength(1); column++) {
                        string? cellReference = cellReferences[row, column];
                        if (!string.IsNullOrWhiteSpace(cellReference) &&
                            IsCellReferenceInAreas(cellReference!, areas) &&
                            TryGetConditionalNumericValue(values[row, column], out double numericValue)) {
                            candidates.Add((row, column, numericValue));
                        }
                    }
                }

                if (candidates.Count == 0) {
                    continue;
                }

                IReadOnlyList<double> ruleValues = ExcelConditionalVisualEvaluator.GetIconRuleNumericValues(workbookSheet, rule.Range);
                if (ruleValues.Count == 0) ruleValues = candidates.Select(candidate => candidate.Value).ToArray();
                double min = ruleValues.Min();
                double max = ruleValues.Max();
                foreach (var candidate in candidates) {
                    if (!ExcelConditionalVisualEvaluator.TryResolveConditionalIcon(rule, candidate.Value, ruleValues, min, max, out OfficeConditionalIconKind? kind)) continue;
                    var key = (candidate.Row, candidate.Column);
                    // A higher-priority NoIcons substitution also replaces a lower-priority icon.
                    icons.Remove(key);
                    icons[key] = new ConditionalIconCell(kind ?? OfficeConditionalIconKind.None, rule.IconSetShowValue);
                    if (rule.IconSetShowValue) hiddenValues.Remove(key);
                    else hiddenValues.Add(key);
                }
            }

            AddRuleConditionalFormats(workbookSheet, cellReferences, rules, fills, scalePriorities, ref styles, options);

            // Empty strings suppress the value even when the caller supplies custom empty-cell text.
            foreach (var key in hiddenValues) values[key.Row, key.Column] = string.Empty;
            return fills.Count == 0 && dataBars.Count == 0 && icons.Count == 0 ? null : new ConditionalFillData(fills, dataBars, icons);
        }

        /// <summary>
        /// Applies the fills, fonts, borders and number formats of rule-based formats (cell value, text, dates, duplicates, top/bottom,
        /// average and formula rules) through the same evaluator the image exporter uses. A fill
        /// replaces the colour of a scale only when its rule comes first.
        /// </summary>
        private static void AddRuleConditionalFormats(ExcelSheet sheet, string?[,] cellReferences,
            IReadOnlyList<ExcelConditionalFormat> rules, Dictionary<(int Row, int Column), string> fills,
            Dictionary<(int Row, int Column), long> scalePriorities, ref ExcelCellStyleInfo?[,]? styles,
            ExcelPdfExportOptions exportOptions) {
            if (!rules.Any(rule => !IsScaleBarOrIconRule(rule.Type))) return;
            int rows = cellReferences.GetLength(0), columns = cellReferences.GetLength(1);
            int firstRow = int.MaxValue, firstColumn = int.MaxValue, lastRow = 0, lastColumn = 0;
            var positions = new Dictionary<(int Row, int Column), (int Row, int Column)>();
            for (int row = 0; row < rows; row++) {
                for (int column = 0; column < columns; column++) {
                    string? reference = cellReferences[row, column];
                    if (string.IsNullOrWhiteSpace(reference)) continue;
                    (int sourceRow, int sourceColumn) = ExcelA1.ParseCellRef(NormalizeCellReference(reference!));
                    if (sourceRow <= 0 || sourceColumn <= 0) continue;
                    positions[(sourceRow, sourceColumn)] = (row, column);
                    firstRow = Math.Min(firstRow, sourceRow); lastRow = Math.Max(lastRow, sourceRow);
                    firstColumn = Math.Min(firstColumn, sourceColumn); lastColumn = Math.Max(lastColumn, sourceColumn);
                }
            }

            if (positions.Count == 0) return;
            var options = new ExcelImageExportOptions {
                HiddenContent = ExcelHiddenContent.RowsAndColumns,
                Content = ExcelImageExportContent.None
            };
            string range = ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(lastRow, lastColumn);
            if ((long)(lastRow - firstRow + 1) * (lastColumn - firstColumn + 1) > options.MaxRenderedCells) {
                ReportOmission("the printed range has too many cells");
                return;
            }
            ExcelConditionalVisualState state;
            var diagnostics = new List<OfficeDiagnostic>();
            try {
                ExcelRangeVisualInfo snapshot = ExcelRangeVisualSnapshotBuilder.Build(sheet, range, options);
                state = ExcelConditionalVisualEvaluator.Evaluate(sheet, snapshot.Cells, range, DateTime.Today, diagnostics);
            } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidOperationException or ArgumentException or NotSupportedException) {
                ReportOmission(exception.Message);
                return;
            }
            // Scales, bars and icons were drawn above. A rule that finds no numbers or dates to choose from loses nothing.
            foreach (OfficeDiagnostic diagnostic in diagnostics.Where(static item => item.Code is ExcelImageExportDiagnosticCodes.ConditionalReferenceLimitExceeded or
                ExcelImageExportDiagnosticCodes.ConditionalCellIsUnsupported or ExcelImageExportDiagnosticCodes.ConditionalFormulaUnsupported or
                ExcelImageExportDiagnosticCodes.ConditionalAboveAverageUnsupported or ExcelImageExportDiagnosticCodes.ConditionalRuleUnsupported)) {
                string place = diagnostic.Location ?? sheet.Name;
                int more = place.IndexOf(' ', Math.Min(place.Length, sheet.Name.Length));
                AddWarning(exportOptions, sheet.Name, diagnostic.Code, diagnostic.Message + " Place: " + (more < 0 ? place : place.Substring(0, more) + " and more") + ".", diagnostic.LossKind);
            }

            foreach (KeyValuePair<string, ExcelConditionalCellFormat> format in state.CellFormats) {
                string? fill = format.Value.FillColorArgb?.Trim().TrimStart('#');
                if (fill != null && fill.Length != 6 && fill.Length != 8) fill = null;
                if (fill?.Length == 8) fill = fill.Substring(2);
                int separator = format.Key.IndexOf(':');
                if (separator <= 0 ||
                    !int.TryParse(format.Key.Substring(0, separator), NumberStyles.Integer, CultureInfo.InvariantCulture, out int sourceRow) ||
                    !int.TryParse(format.Key.Substring(separator + 1), NumberStyles.Integer, CultureInfo.InvariantCulture, out int sourceColumn) ||
                    !positions.TryGetValue((sourceRow, sourceColumn), out var position)) continue;
                if (fill != null && (!scalePriorities.TryGetValue(position, out long scale) || format.Value.FillPriority < scale)) fills[position] = fill.ToUpperInvariant();
                // The fill is painted on its own, below data bars and icons.
                ExcelConditionalCellFormat look = format.Value;
                look.FillColorArgb = null;
                if (look is { FontColorArgb: null, FontBold: null, FontItalic: null, FontUnderlineStyle: null, FontStrike: null, FontName: null, FontSize: null, NumberFormat: null, Border: null }) continue;
                styles ??= new ExcelCellStyleInfo?[rows, columns];
                styles[position.Row, position.Column] = ExcelRangeVisualSnapshotBuilder.CloneStyleWithConditionalFormat(styles[position.Row, position.Column] ?? new ExcelCellStyleInfo(), look);
            }

            void ReportOmission(string reason) => AddWarning(exportOptions, sheet.Name, ExcelImageExportDiagnosticCodes.ConditionalReferenceLimitExceeded,
                "Conditional formatting was omitted from " + range + ": " + reason.TrimEnd('.') + ".", OfficeConversionLossKind.Omission);
        }

        private static bool IsScaleBarOrIconRule(ExcelConditionalFormatType? type) =>
            type is ExcelConditionalFormatType.ColorScale or ExcelConditionalFormatType.DataBar or ExcelConditionalFormatType.IconSet;

        private static bool IsCellReferenceInAreas(string cellReference, ExcelCellAreas areas) {
            (int row, int column) = ExcelA1.ParseCellRef(NormalizeCellReference(cellReference));
            return row > 0 && column > 0 && areas.Contains(row, column);
        }

        private static bool TryGetConditionalNumericValue(object? value, out double numericValue) {
            if (value is DateTime dateTime) {
                numericValue = dateTime.ToOADate();
                return true;
            }

            if (value is IConvertible convertible) {
                try {
                    numericValue = convertible.ToDouble(CultureInfo.InvariantCulture);
                    return !double.IsNaN(numericValue) && !double.IsInfinity(numericValue);
                } catch (FormatException) {
                } catch (InvalidCastException) {
                } catch (OverflowException) {
                }
            }

            numericValue = 0D;
            return false;
        }

        private static string BlendTowardWhite(string color, double amount) {
            if (!TryGetRgb(color, out byte r, out byte g, out byte b)) return color;
            byte Blend(byte channel) => (byte)Math.Round(channel + (255 - channel) * amount);
            return "#" + Blend(r).ToString("X2", CultureInfo.InvariantCulture) + Blend(g).ToString("X2", CultureInfo.InvariantCulture) + Blend(b).ToString("X2", CultureInfo.InvariantCulture);
        }

        private static bool TryGetRgb(string value, out byte r, out byte g, out byte b) =>
            ExcelConditionalFormatThresholds.TryGetRgb(value, out r, out g, out b);

        private static bool TryGetRgb(OfficeColor? value, out byte r, out byte g, out byte b) =>
            ExcelConditionalFormatThresholds.TryGetRgb(value, out r, out g, out b);

        /// <summary>Native AARRGGBB text for a literal color; null for missing colors and unresolved theme roles.</summary>
        private static string? LiteralArgb(OfficeColor? value) =>
            value is OfficeColor color && !color.IsThemeRole ? color.ToArgbHex() : null;

    }
}
