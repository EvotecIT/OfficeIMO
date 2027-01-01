using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    internal static partial class ExcelConditionalVisualEvaluator {
        // Every exported cell can be in a hundred rules, and on smaller sheets in more. Beyond that single rules are left out.
        private const long RuleCellsPerCell = 100L;
        private const long MinimumRuleCells = 50_000_000L;

        /// <summary>Finds the formats, data bars and icons that the conditional formats of a sheet give the drawn cells.</summary>
        internal static ExcelConditionalVisualState Evaluate(
            ExcelSheet sheet,
            IReadOnlyList<ExcelVisualCell> cells,
            string range,
            DateTime conditionalFormattingDate,
            List<OfficeDiagnostic> diagnostics) {
            if (cells.Count == 0) return ExcelConditionalVisualState.Empty;
            Evaluation? evaluation = EvaluateRules(sheet, ExcelConditionalCells.From(cells), sheet.GetConditionalFormattingRules(range), conditionalFormattingDate, diagnostics);
            return evaluation == null
                ? ExcelConditionalVisualState.Empty
                : new ExcelConditionalVisualState(evaluation.Formats, BuildConditionalDataBars(evaluation, cells), BuildConditionalIcons(evaluation, cells, diagnostics));
        }

        /// <summary>Finds the format of every cell by its index, without data bars and icons. Null when no rule applies to the range.</summary>
        internal static IReadOnlyList<ExcelConditionalCellFormat?>? EvaluateFormats(
            ExcelSheet sheet,
            ExcelConditionalCells cells,
            string range,
            DateTime conditionalFormattingDate,
            List<OfficeDiagnostic> diagnostics) => EvaluateRules(sheet, cells,
                sheet.GetConditionalFormattingRules(range).Where(static rule => rule.Type is not (ExcelConditionalFormatType.DataBar or ExcelConditionalFormatType.IconSet)).ToArray(),
                conditionalFormattingDate, diagnostics)?.Formats;

        private static Evaluation? EvaluateRules(ExcelSheet sheet, ExcelConditionalCells cells, IReadOnlyList<ExcelConditionalFormat> rules, DateTime date, List<OfficeDiagnostic> diagnostics) {
            if (rules.Count == 0) return null;
            var evaluation = new Evaluation(sheet, cells);
            evaluation.SetRules(rules, diagnostics);
            if (evaluation.Rules.Count == 0) return null;

            ReportUnsupportedConditionalRules(evaluation, date, diagnostics);
            BuildConditionalCellFormats(evaluation, date);
            ReportUndecidedComparisons(evaluation, diagnostics);
            evaluation.ClearUnsureFillPriorities();
            return evaluation;
        }

        private static List<ExcelVisualConditionalDataBar> BuildConditionalDataBars(Evaluation evaluation, IReadOnlyList<ExcelVisualCell> cells) {
            var dataBars = new List<ExcelVisualConditionalDataBar>();
            foreach (ExcelConditionalFormat rule in evaluation.OrderedRules) {
                if (rule.Type != ExcelConditionalFormatType.DataBar ||
                    !TryNormalizeArgb(rule.DataBarColor, out string? colorArgb) || colorArgb == null) {
                    continue;
                }

                List<(int Index, double Value)> candidates = evaluation.GetNumbersNotStoppedBefore(rule);
                if (candidates.Count == 0) {
                    continue;
                }

                (double min, double max) = ExcelConditionalFormatThresholds.ResolveDataBarRange(evaluation.GetRuleNumbers(rule, candidates), rule.DataBarThresholds);
                foreach ((int index, double value) in candidates) {
                    ExcelVisualCell cell = cells[index];
                    (double startRatio, double ratio) = ExcelConditionalFormatThresholds.GetDataBarGeometry(rule, value, min, max);
                    dataBars.Add(new ExcelVisualConditionalDataBar(
                        cell.Row,
                        cell.Column,
                        cell.X,
                        cell.Y,
                        cell.Width,
                        cell.Height,
                        colorArgb,
                        startRatio,
                        ratio,
                        rule.DataBarShowValue));
                }
            }

            return dataBars;
        }

        private static void ReportUnsupportedConditionalRules(Evaluation evaluation, DateTime conditionalFormattingDate, List<OfficeDiagnostic> diagnostics) {
            foreach (ExcelConditionalFormat rule in evaluation.Rules) {
                string source = evaluation.Sheet.Name + "!" + rule.Range;
                if (rule.Source == ExcelConditionalFormattingSource.Office2010Extension) {
                    diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                        OfficeDiagnosticSeverity.Information,
                        ExcelImageExportDiagnosticCodes.ConditionalExtensionApproximation,
                        "Office extension conditional formatting is projected through the dependency-free renderer; Excel-specific extension details such as advanced data-bar geometry, custom icons, and inline extension styling may be approximated.",
                        source));
                }
                if (rule.Type == ExcelConditionalFormatType.IconSet) {
                    if (CanRenderIconSet(rule)) {
                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Information,
                            ExcelImageExportDiagnosticCodes.ConditionalIconSetApproximation,
                            "Conditional formatting icon set is rendered as a deterministic dependency-free approximation; Excel-specific icon artwork and threshold semantics may differ.",
                            source));
                    } else {
                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.ConditionalIconSetUnsupported,
                            "Conditional formatting icon set could not be rendered because this icon-set family is not supported yet.",
                            source));
                    }

                    continue;
                }

                if (rule.Type == ExcelConditionalFormatType.ColorScale) {
                    if (rule.ColorScaleColors.Count < 2 ||
                        !TryNormalizeArgb(rule.ColorScaleColors[0], out _) ||
                        !TryNormalizeArgb(rule.ColorScaleColors[rule.ColorScaleColors.Count - 1], out _)) {
                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.ConditionalColorScaleUnsupported,
                            "Conditional formatting color scale could not be rendered because its color stops are missing or unsupported.",
                            source));
                    }

                    if (ExcelConditionalFormatThresholds.HasUnsupportedFormulaThresholds(rule.ColorScaleThresholds)) {
                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.ConditionalFormulaThresholdApproximation,
                            "Conditional formatting color-scale formula thresholds are not evaluated; threshold fallback positions were used.",
                            source));
                    }

                    continue;
                }

                if (rule.Type == ExcelConditionalFormatType.DataBar) {
                    if (!TryNormalizeArgb(rule.DataBarColor, out _)) {
                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.ConditionalDataBarUnsupported,
                            "Conditional formatting data bar could not be rendered because its fill color is missing or unsupported.",
                            source));
                    }

                    if (ExcelConditionalFormatThresholds.HasUnsupportedFormulaThresholds(rule.DataBarThresholds)) {
                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.ConditionalFormulaThresholdApproximation,
                            "Conditional formatting data-bar formula thresholds are not evaluated; threshold fallback positions were used.",
                            source));
                    }

                    continue;
                }

                if (rule.Type is ExcelConditionalFormatType.CellIs or ExcelConditionalFormatType.Expression) {
                    // The evaluation finds the cells that such a rule cannot decide.
                    ReportUnsupportedDifferentialFormat(rule, diagnostics, source);
                    continue;
                }

                if (rule.Type == ExcelConditionalFormatType.Top10) {
                    if (ReportUnsupportedDifferentialFormat(rule, diagnostics, source)) {
                        continue;
                    }

                    if (HasSupportedDifferentialFormat(rule) &&
                        !CanEvaluateTopBottomRule(evaluation, rule)) {
                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.ConditionalTopBottomUnsupported,
                            "Conditional formatting top/bottom rule was not rendered because it has no valid numeric candidates or rank.",
                            source));
                    }

                    continue;
                }

                if (rule.Type == ExcelConditionalFormatType.DuplicateValues ||
                    rule.Type == ExcelConditionalFormatType.UniqueValues) {
                    if (ReportUnsupportedDifferentialFormat(rule, diagnostics, source)) {
                        continue;
                    }

                    continue;
                }

                if (rule.Type == ExcelConditionalFormatType.AboveAverage) {
                    if (ReportUnsupportedDifferentialFormat(rule, diagnostics, source)) {
                        continue;
                    }

                    if (HasSupportedDifferentialFormat(rule) &&
                        !CanEvaluateAboveAverageRule(evaluation, rule) && evaluation.Cells.In(rule.Range).Any(index => evaluation.Cells.Text(index).Length > 0)) {
                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.ConditionalAboveAverageUnsupported,
                            "Conditional formatting above/below-average rule was not rendered because only numeric average rules without standard-deviation thresholds are supported.",
                            source));
                    }

                    continue;
                }

                if (IsTextRule(rule)) {
                    if (ReportUnsupportedDifferentialFormat(rule, diagnostics, source)) {
                        continue;
                    }

                    if (HasSupportedDifferentialFormat(rule) &&
                        !CanEvaluateTextRule(rule)) {
                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.ConditionalTextRuleUnsupported,
                            "Conditional formatting text rule was not rendered because its comparison text is missing.",
                            source));
                    }

                    continue;
                }

                if (IsTimePeriodRule(rule)) {
                    if (ReportUnsupportedDifferentialFormat(rule, diagnostics, source)) {
                        continue;
                    }

                    if (HasSupportedDifferentialFormat(rule) &&
                        !CanEvaluateTimePeriodRule(evaluation, rule, conditionalFormattingDate)) {
                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.ConditionalTimePeriodUnsupported,
                            "Conditional formatting time-period rule was not rendered because its time period is missing, unsupported, or no valid date cells were found.",
                            source));
                    }

                    continue;
                }

                diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    ExcelImageExportDiagnosticCodes.ConditionalRuleUnsupported,
                    "Conditional formatting rule type is not rendered yet.",
                    source));
            }
        }

        private static bool ReportUnsupportedDifferentialFormat(
            ExcelConditionalFormat rule,
            List<OfficeDiagnostic> diagnostics,
            string source) {
            if (!rule.DifferentialFormatId.HasValue || HasSupportedDifferentialFormat(rule)) {
                return false;
            }

            diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                OfficeDiagnosticSeverity.Warning,
                ExcelImageExportDiagnosticCodes.ConditionalDifferentialFormatUnsupported,
                "Conditional formatting differential format does not contain a supported solid fill, font effect, or border; number-format and other differential effects are not rendered yet.",
                source));
            return true;
        }

        private static void BuildConditionalCellFormats(Evaluation evaluation, DateTime conditionalFormattingDate) {
            foreach (ExcelConditionalFormat rule in evaluation.OrderedRules) {
                evaluation.StartRule();
                switch (rule.Type) {
                    case ExcelConditionalFormatType.ColorScale:
                        ApplyColorScaleFill(evaluation, rule);
                        break;
                    case ExcelConditionalFormatType.DataBar:
                    case ExcelConditionalFormatType.IconSet:
                        break;
                    case ExcelConditionalFormatType.Top10:
                        ApplyTopBottomFormat(evaluation, rule);
                        break;
                    case ExcelConditionalFormatType.DuplicateValues:
                        ApplyDistinctValueFormat(evaluation, rule, selectDuplicates: true);
                        break;
                    case ExcelConditionalFormatType.UniqueValues:
                        ApplyDistinctValueFormat(evaluation, rule, selectDuplicates: false);
                        break;
                    case ExcelConditionalFormatType.AboveAverage:
                        if (rule.AboveAverageStdDev.HasValue) LeaveUndecided(evaluation, rule);
                        else ApplyAboveAverageFormat(evaluation, rule);
                        break;
                    case ExcelConditionalFormatType.CellIs:
                    case ExcelConditionalFormatType.Expression:
                        ApplyComparison(evaluation, rule);
                        break;
                    default:
                        if (IsTextRule(rule)) ApplyTextRuleFormat(evaluation, rule);
                        else if (IsTimePeriodRule(rule)) ApplyTimePeriodFormat(evaluation, rule, conditionalFormattingDate);
                        else LeaveUndecided(evaluation, rule);
                        break;
                }
            }
        }

        private static void LeaveUndecided(Evaluation evaluation, ExcelConditionalFormat rule) {
            foreach (int index in evaluation.Cells.In(rule.Range)) evaluation.AddUndecided(rule, index);
        }

        private static void ApplyComparison(Evaluation evaluation, ExcelConditionalFormat rule) {
            RuleComparison? comparison = RuleComparison.Create(evaluation.Sheet, rule);
            foreach (int index in evaluation.GetOpenCells(rule)) {
                bool? holds = comparison?.Holds(evaluation.Cells.Row(index), evaluation.Cells.Column(index));
                if (holds == null) evaluation.AddUndecided(rule, index);
                if (holds == true) evaluation.Apply(rule, index);
            }
        }

        private static void ApplyColorScaleFill(Evaluation evaluation, ExcelConditionalFormat rule) {
            if (rule.ColorScaleColors.Count < 2 ||
                !ExcelConditionalFormatThresholds.TryGetRgb(rule.ColorScaleColors[0], out _, out _, out _) ||
                !ExcelConditionalFormatThresholds.TryGetRgb(rule.ColorScaleColors[rule.ColorScaleColors.Count - 1], out _, out _, out _)) {
                return;
            }

            List<(int Index, double Value)> candidates = evaluation.GetOpenNumbers(rule);
            if (candidates.Count == 0 ||
                !ExcelConditionalFormatThresholds.TryCreateColorScaleEvaluator(
                    evaluation.GetRuleNumbers(rule, candidates),
                    rule.ColorScaleColors,
                    rule.ColorScaleThresholds,
                    out ExcelConditionalFormatThresholds.ColorScaleEvaluator? colorScale) ||
                colorScale == null) {
                return;
            }

            foreach ((int index, double value) in candidates) evaluation.ApplyScale(rule, index, colorScale, value);
        }

        private static bool CanEvaluateTopBottomRule(Evaluation evaluation, ExcelConditionalFormat rule) =>
            rule.TopBottomRank.HasValue && rule.TopBottomRank.Value != 0U && evaluation.HasNumbers(rule);

        private static void ApplyTopBottomFormat(Evaluation evaluation, ExcelConditionalFormat rule) {
            if (!rule.TopBottomRank.HasValue || rule.TopBottomRank.Value == 0U) {
                return;
            }

            List<(int Index, double Value)> candidates = evaluation.GetOpenNumbers(rule);
            if (candidates.Count == 0) {
                return;
            }

            var ordered = (double[])evaluation.GetRuleNumbers(rule, candidates).Clone();
            Array.Sort(ordered);
            int rank = CalculateTopBottomSelectionCount(rule, ordered.Length);
            double cutoff = ordered[rule.TopBottomBottom ? rank - 1 : ordered.Length - rank];
            foreach ((int index, double value) in candidates) {
                if (rule.TopBottomBottom ? value <= cutoff : value >= cutoff) evaluation.Apply(rule, index);
            }
        }

        private static int CalculateTopBottomSelectionCount(ExcelConditionalFormat rule, int candidateCount) {
            if (candidateCount <= 0 || !rule.TopBottomRank.HasValue || rule.TopBottomRank.Value == 0U) {
                return 0;
            }

            if (!rule.TopBottomPercent) {
                return (int)Math.Min(rule.TopBottomRank.Value, (uint)candidateCount);
            }

            double percent = Math.Min(100D, rule.TopBottomRank.Value);
            int count = (int)Math.Ceiling(candidateCount * (percent / 100D));
            return Math.Max(1, Math.Min(candidateCount, count));
        }

        private static bool CanEvaluateAboveAverageRule(Evaluation evaluation, ExcelConditionalFormat rule) =>
            !rule.AboveAverageStdDev.HasValue && evaluation.HasNumbers(rule);

        private static void ApplyAboveAverageFormat(Evaluation evaluation, ExcelConditionalFormat rule) {
            List<(int Index, double Value)> candidates = evaluation.GetNumbers(rule);
            if (candidates.Count == 0) {
                return;
            }

            double average = evaluation.GetRuleNumbers(rule, candidates).Average();
            foreach ((int index, double value) in candidates) {
                bool selected = rule.AboveAverageAbove
                    ? rule.AboveAverageEqual ? value >= average : value > average
                    : rule.AboveAverageEqual ? value <= average : value < average;
                if (selected && !evaluation.IsStopped(index)) evaluation.Apply(rule, index);
            }
        }

        private static void ApplyDistinctValueFormat(Evaluation evaluation, ExcelConditionalFormat rule, bool selectDuplicates) {
            var candidates = new List<(int Index, string Value)>();
            foreach (int index in evaluation.GetOpenCells(rule)) {
                string text = evaluation.Cells.Text(index);
                if (string.IsNullOrWhiteSpace(text)) continue;
                candidates.Add((index, TryGetCellTextValue(evaluation.Sheet, evaluation.Cells.Row(index), evaluation.Cells.Column(index), out string rawValue) ? rawValue : text.Trim()));
            }
            if (candidates.Count == 0) return;

            IReadOnlyDictionary<string, int> counts = evaluation.Values.Texts(rule.Range);
            if (counts.Count == 0) {
                counts = candidates.GroupBy(static candidate => candidate.Value, StringComparer.OrdinalIgnoreCase)
                    .ToDictionary(static group => group.Key, static group => group.Count(), StringComparer.OrdinalIgnoreCase);
            }
            foreach ((int index, string value) in candidates) {
                if (counts.TryGetValue(value, out int count) && count > 1 == selectDuplicates) evaluation.Apply(rule, index);
            }
        }

        private static int NormalizePriority(int priority) => priority <= 0 ? int.MaxValue : priority;

        internal static bool TryGetCellNumericValue(ExcelSheet sheet, int row, int column, out double value) =>
            TryGetCellNumericValue(sheet.GetCellValueSnapshot(row, column), out value);

        private static bool TryGetCellNumericValue(ExcelCellData data, out double value) {
            if (data.Value is double doubleValue) {
                value = doubleValue;
                return true;
            }

            if (data.Value is IConvertible convertible &&
                OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(Convert.ToString(convertible, CultureInfo.InvariantCulture), NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out value)) {
                return true;
            }

            return TryGetConditionalNumericValue(data.CachedText, out value);
        }

        internal static bool TryGetCellTextValue(ExcelSheet sheet, int row, int column, out string value) {
            ExcelCellData data = sheet.GetCellValueSnapshot(row, column);
            string? text = data.CachedText;
            if (string.IsNullOrWhiteSpace(text) && data.Value != null) {
                text = Convert.ToString(data.Value, CultureInfo.InvariantCulture);
            }

            if (!string.IsNullOrWhiteSpace(text)) {
                value = text!.Trim();
                return true;
            }

            value = string.Empty;
            return false;
        }

        private static string StripSheetPrefix(string reference) {
            int bang = reference.LastIndexOf('!');
            return bang >= 0 && bang + 1 < reference.Length ? reference.Substring(bang + 1) : reference;
        }

        private static bool TryGetConditionalNumericValue(string? text, out double numericValue) {
            if (!string.IsNullOrWhiteSpace(text) &&
                OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text!.Trim(), NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out numericValue) &&
                !double.IsNaN(numericValue) &&
                !double.IsInfinity(numericValue)) {
                return true;
            }

            numericValue = 0D;
            return false;
        }

        private static bool TryNormalizeArgb(string? value, out string? argb) =>
            ExcelConditionalFormatThresholds.TryNormalizeArgb(value, out argb);

        private static bool TryNormalizeArgb(OfficeColor? value, out string? argb) =>
            ExcelConditionalFormatThresholds.TryNormalizeArgb(ToLiteralArgb(value), out argb);

        /// <summary>Native AARRGGBB text for a literal color; null for missing colors and unresolved theme roles.</summary>
        private static string? ToLiteralArgb(OfficeColor? value) =>
            value is OfficeColor color && !color.IsThemeRole ? color.ToArgbHex() : null;

        private static bool HasSupportedDifferentialFormat(ExcelConditionalFormat rule) =>
            rule.DifferentialFillColor.HasValue ||
            rule.DifferentialFontColor.HasValue ||
            rule.DifferentialFontBold.HasValue ||
            rule.DifferentialFontItalic.HasValue ||
            rule.DifferentialFontStrikethrough.HasValue ||
            rule.DifferentialFontUnderline.HasValue ||
            !string.IsNullOrWhiteSpace(rule.DifferentialFontName) ||
            rule.DifferentialFontSize.HasValue ||
            rule.DifferentialNumberFormat.HasValue ||
            rule.DifferentialBorder != null;

        /// <summary>Adds what a rule sets and the rules before it left open.</summary>
        private static ExcelConditionalCellFormat Combine(ExcelConditionalCellFormat? current, ExcelConditionalFormat rule) {
            ExcelConditionalCellFormat format = current?.Copy() ?? new ExcelConditionalCellFormat();
            if (string.IsNullOrWhiteSpace(format.FillColorArgb) && ToLiteralArgb(rule.DifferentialFillColor) is string fill) {
                format.FillColorArgb = fill;
                format.FillPriority = NormalizePriority(rule.Priority);
            }

            if (string.IsNullOrWhiteSpace(format.FontColorArgb) && ToLiteralArgb(rule.DifferentialFontColor) is string font) {
                format.FontColorArgb = font;
            }

            format.FontBold ??= rule.DifferentialFontBold;
            format.FontItalic ??= rule.DifferentialFontItalic;
            format.FontStrike ??= rule.DifferentialFontStrikethrough;
            format.FontUnderlineStyle ??= rule.DifferentialFontUnderlineStyle;

            if (string.IsNullOrWhiteSpace(format.FontName) && !string.IsNullOrWhiteSpace(rule.DifferentialFontName)) {
                format.FontName = rule.DifferentialFontName;
            }

            format.FontSize ??= rule.DifferentialFontSize;
            format.NumberFormat ??= rule.DifferentialNumberFormat;
            format.Border = MergeDifferentialBorder(format.Border, rule.DifferentialBorder);
            return format;
        }

        private static ExcelCellBorderInfo? MergeDifferentialBorder(ExcelCellBorderInfo? current, ExcelCellBorderInfo? incoming) {
            if (incoming == null) {
                return current;
            }

            if (current == null) {
                return incoming;
            }

            return new ExcelCellBorderInfo {
                Left = current.Left ?? incoming.Left,
                Right = current.Right ?? incoming.Right,
                Top = current.Top ?? incoming.Top,
                Bottom = current.Bottom ?? incoming.Bottom,
                Diagonal = current.Diagonal ?? incoming.Diagonal,
                DiagonalUp = current.DiagonalUp || (current.Diagonal == null && incoming.DiagonalUp),
                DiagonalDown = current.DiagonalDown || (current.Diagonal == null && incoming.DiagonalDown)
            };
        }
    }

    internal sealed class ExcelConditionalVisualState {
        internal static readonly ExcelConditionalVisualState Empty = new ExcelConditionalVisualState(
            Array.Empty<ExcelConditionalCellFormat?>(),
            Array.Empty<ExcelVisualConditionalDataBar>(),
            Array.Empty<ExcelVisualConditionalIcon>());

        internal ExcelConditionalVisualState(
            IReadOnlyList<ExcelConditionalCellFormat?> cellFormats,
            IReadOnlyList<ExcelVisualConditionalDataBar> dataBars,
            IReadOnlyList<ExcelVisualConditionalIcon> icons) {
            CellFormats = cellFormats;
            DataBars = dataBars;
            Icons = icons;
        }

        /// <summary>The format of every cell by its index in the evaluated list, null for a cell without one. Cells share formats. Empty when no rule was evaluated.</summary>
        internal IReadOnlyList<ExcelConditionalCellFormat?> CellFormats { get; }

        internal IReadOnlyList<ExcelVisualConditionalDataBar> DataBars { get; }

        internal IReadOnlyList<ExcelVisualConditionalIcon> Icons { get; }
    }

    /// <summary>What conditional formats change about a cell. Cells to which the same rules apply share one, so it stays as it is once a cell has it.</summary>
    internal sealed class ExcelConditionalCellFormat {
        internal ExcelConditionalCellFormat Copy() => (ExcelConditionalCellFormat)MemberwiseClone();

        internal string? FillColorArgb { get; set; }

        /// <summary>The priority of the rule that set the fill; null when a color scale did, or when a rule before it could not be decided.</summary>
        internal int? FillPriority { get; set; }

        internal string? FontColorArgb { get; set; }

        internal bool? FontBold { get; set; }

        internal bool? FontItalic { get; set; }

        internal OfficeTextDecorationStyle? FontUnderlineStyle { get; set; }
        internal bool? FontStrike { get; set; }

        internal string? FontName { get; set; }

        internal OfficeLength? FontSize { get; set; }

        internal (uint Id, string Code)? NumberFormat { get; set; }

        internal ExcelCellBorderInfo? Border { get; set; }
    }
}
