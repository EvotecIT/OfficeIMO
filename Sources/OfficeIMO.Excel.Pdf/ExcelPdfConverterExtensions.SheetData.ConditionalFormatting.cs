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

            var cells = new ConditionalCellPlaces(cellReferences);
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

                List<(int Row, int Column, double Value)> candidates = cells.FindNumbers(rule.Range, values);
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
                List<(int Row, int Column, double Value)> candidates = cells.FindNumbers(rule.Range, values);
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

            var ruleNumbers = new ExcelConditionalRuleValues(workbookSheet);
            foreach (ExcelConditionalFormat rule in rules
                .Where(rule => rule.Type == ExcelConditionalFormatType.IconSet && rule.IconSet.HasValue)
                .Reverse()) {
                List<(int Row, int Column, double Value)> candidates = cells.FindNumbers(rule.Range, values);
                if (candidates.Count == 0) {
                    continue;
                }

                double[] ruleValues = ruleNumbers.Numbers(rule.Range);
                if (ruleValues.Length == 0) ruleValues = candidates.Select(candidate => candidate.Value).ToArray();
                ExcelConditionalVisualEvaluator.IconResolver resolver = ExcelConditionalVisualEvaluator.CreateIconResolver(rule, ruleValues);
                foreach (var candidate in candidates) {
                    if (!resolver.TryResolve(candidate.Value, out OfficeConditionalIconKind? kind)) continue;
                    var key = (candidate.Row, candidate.Column);
                    // A higher-priority NoIcons substitution also replaces a lower-priority icon.
                    icons.Remove(key);
                    icons[key] = new ConditionalIconCell(kind ?? OfficeConditionalIconKind.None, rule.IconSetShowValue);
                    if (rule.IconSetShowValue) hiddenValues.Remove(key);
                    else hiddenValues.Add(key);
                }
            }

            AddRuleConditionalFormats(workbookSheet, cells, rules, fills, scalePriorities, ref styles, options);

            // Empty strings suppress the value even when the caller supplies custom empty-cell text.
            foreach (var key in hiddenValues) values[key.Row, key.Column] = string.Empty;
            return fills.Count == 0 && dataBars.Count == 0 && icons.Count == 0 ? null : new ConditionalFillData(fills, dataBars, icons);
        }

        /// <summary>
        /// Applies the fills, fonts, borders and number formats of rule-based formats (cell value, text, dates, duplicates, top/bottom,
        /// average and formula rules) through the same evaluator the image exporter uses. A fill
        /// replaces the colour of a scale only when its rule comes first.
        /// </summary>
        private static void AddRuleConditionalFormats(ExcelSheet sheet, ConditionalCellPlaces cells,
            IReadOnlyList<ExcelConditionalFormat> rules, Dictionary<(int Row, int Column), string> fills,
            Dictionary<(int Row, int Column), long> scalePriorities, ref ExcelCellStyleInfo?[,]? styles,
            ExcelPdfExportOptions exportOptions) {
            if (cells.Count == 0 || !rules.Any(rule => !IsScaleBarOrIconRule(rule.Type))) return;
            var diagnostics = new List<OfficeDiagnostic>();
            IReadOnlyList<ExcelConditionalCellFormat?>? formats = ExcelConditionalVisualEvaluator.EvaluateFormats(sheet, cells.WithoutMerged(sheet), cells.Range, DateTime.Today, diagnostics);
            // Scales, bars and icons were drawn above. A rule that finds no numbers or dates to choose from loses nothing.
            foreach (OfficeDiagnostic diagnostic in diagnostics.Where(static item => item.Code is ExcelImageExportDiagnosticCodes.ConditionalReferenceLimitExceeded or
                ExcelImageExportDiagnosticCodes.ConditionalCellIsUnsupported or ExcelImageExportDiagnosticCodes.ConditionalFormulaUnsupported or
                ExcelImageExportDiagnosticCodes.ConditionalAboveAverageUnsupported or ExcelImageExportDiagnosticCodes.ConditionalRuleUnsupported)) {
                string place = diagnostic.Location ?? sheet.Name;
                int more = place.IndexOf(' ', Math.Min(place.Length, sheet.Name.Length));
                AddWarning(exportOptions, sheet.Name, diagnostic.Code, diagnostic.Message + " Place: " + (more < 0 ? place : place.Substring(0, more) + " and more") + ".", diagnostic.LossKind);
            }

            if (formats == null) return;
            // Cells with the same rules share a format, and cells with the same style and format share the new style.
            var looks = new Dictionary<ExcelConditionalCellFormat, (string? Fill, ExcelConditionalCellFormat? Look)>();
            var resolved = new Dictionary<(ExcelCellStyleInfo Style, ExcelConditionalCellFormat Look), ExcelCellStyleInfo>();
            var plain = new ExcelCellStyleInfo();
            for (int index = 0; index < formats.Count; index++) {
                if (formats[index] is not { } format) continue;
                if (!looks.TryGetValue(format, out (string? Fill, ExcelConditionalCellFormat? Look) known)) looks.Add(format, known = SplitFill(format));
                (int Row, int Column) position = cells.Position(index);
                if (known.Fill != null && (!scalePriorities.TryGetValue(position, out long scale) || format.FillPriority < scale)) fills[position] = known.Fill;
                if (known.Look == null) continue;
                styles ??= new ExcelCellStyleInfo?[cells.Rows, cells.Columns];
                ExcelCellStyleInfo style = styles[position.Row, position.Column] ?? plain;
                if (!resolved.TryGetValue((style, known.Look), out ExcelCellStyleInfo? changed)) {
                    resolved.Add((style, known.Look), changed = ExcelRangeVisualSnapshotBuilder.CloneStyleWithConditionalFormat(style, known.Look));
                }
                styles[position.Row, position.Column] = changed;
            }
        }

        /// <summary>Takes the fill out of a format, since it is painted on its own, below data bars and icons. The rest is null when nothing else changes.</summary>
        private static (string? Fill, ExcelConditionalCellFormat? Look) SplitFill(ExcelConditionalCellFormat format) {
            string? fill = format.FillColorArgb?.Trim().TrimStart('#');
            fill = fill?.Length == 8 ? fill.Substring(2) : fill?.Length == 6 ? fill : null;
            if (format is { FontColorArgb: null, FontBold: null, FontItalic: null, FontUnderlineStyle: null, FontStrike: null, FontName: null, FontSize: null, NumberFormat: null, Border: null }) return (fill?.ToUpperInvariant(), null);
            ExcelConditionalCellFormat look = format.Copy();
            look.FillColorArgb = null;
            return (fill?.ToUpperInvariant(), look);
        }

        /// <summary>The worksheet cells of the exported rows and columns, one row after the other.</summary>
        private sealed class ConditionalCellPlaces {
            private readonly int[] _positions, _sourceRows, _sourceColumns;
            private readonly ExcelConditionalCells _cells;

            internal ConditionalCellPlaces(string?[,] references) {
                Rows = references.GetLength(0);
                Columns = references.GetLength(1);
                var places = new List<(int Row, int Column, int Position)>(references.Length);
                bool ordered = true;
                for (int row = 0; row < Rows; row++) {
                    for (int column = 0; column < Columns; column++) {
                        string? reference = references[row, column];
                        if (string.IsNullOrWhiteSpace(reference)) continue;
                        (int sourceRow, int sourceColumn) = ExcelA1.ParseCellRef(NormalizeCellReference(reference!));
                        if (sourceRow <= 0 || sourceColumn <= 0) continue;
                        ordered &= places.Count == 0 || places[places.Count - 1].Row <= sourceRow;
                        places.Add((sourceRow, sourceColumn, row * Columns + column));
                    }
                }
                // Repeated title rows can come before rows above them.
                if (!ordered) places = places.OrderBy(static place => place.Row).ToList();
                _positions = places.Select(static place => place.Position).ToArray();
                _sourceRows = places.Select(static place => place.Row).ToArray();
                _sourceColumns = places.Select(static place => place.Column).ToArray();
                _cells = new ExcelConditionalCells(_sourceRows, _sourceColumns, static _ => string.Empty);
            }

            internal int Rows { get; }

            internal int Columns { get; }

            internal int Count => _positions.Length;

            /// <summary>The worksheet range around all cells.</summary>
            internal string Range => ExcelA1.CellReference(_sourceRows[0], _sourceColumns.Min()) + ":" + ExcelA1.CellReference(_sourceRows[Count - 1], _sourceColumns.Max());

            /// <summary>The exported row and column of a cell.</summary>
            internal (int Row, int Column) Position(int index) => (_positions[index] / Columns, _positions[index] % Columns);

            internal List<(int Row, int Column, double Value)> FindNumbers(string range, object?[,] values) {
                var numbers = new List<(int Row, int Column, double Value)>();
                foreach (int index in _cells.In(range)) {
                    (int row, int column) = Position(index);
                    if (TryGetConditionalNumericValue(values[row, column], out double number)) numbers.Add((row, column, number));
                }
                return numbers;
            }

            /// <summary>The cells for rules, which do not reach the hidden cells of merged areas.</summary>
            internal ExcelConditionalCells WithoutMerged(ExcelSheet sheet) {
                IReadOnlyList<ExcelMergedRangeInfo> merges = sheet.GetMergedRanges();
                int[] columns = _sourceColumns;
                if (merges.Count > 0) {
                    var origins = new HashSet<(int Row, int Column)>(merges.Select(static merge => (merge.StartRow, merge.StartColumn)));
                    var areas = new ExcelCellAreas();
                    areas.Add(merges.Select(static merge => (merge.StartRow, merge.StartColumn, merge.EndRow, merge.EndColumn)));
                    columns = (int[])columns.Clone();
                    for (int index = 0; index < columns.Length; index++) {
                        if (areas.Contains(_sourceRows[index], columns[index]) && !origins.Contains((_sourceRows[index], columns[index]))) columns[index] = 0;
                    }
                }
                Func<int, int, string> readText = ExcelRangeVisualSnapshotBuilder.CreateRuleTextReader(sheet);
                return new ExcelConditionalCells(_sourceRows, columns, index => readText(_sourceRows[index], columns[index]));
            }
        }

        private static bool IsScaleBarOrIconRule(ExcelConditionalFormatType? type) =>
            type is ExcelConditionalFormatType.ColorScale or ExcelConditionalFormatType.DataBar or ExcelConditionalFormatType.IconSet;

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
