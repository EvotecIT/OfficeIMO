using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    internal static partial class ExcelConditionalVisualEvaluator {
        private static List<ExcelVisualConditionalIcon> BuildConditionalIcons(Evaluation evaluation, IReadOnlyList<ExcelVisualCell> cells, List<OfficeDiagnostic> diagnostics) {
            var icons = new List<ExcelVisualConditionalIcon>();
            var resolvedCells = new HashSet<int>();
            foreach (ExcelConditionalFormat rule in evaluation.OrderedRules) {
                if (rule.Type != ExcelConditionalFormatType.IconSet || !TryGetIconCount(rule, out int iconCount) || !TryResolveIconSetFamily(rule, iconCount, out _)) {
                    continue;
                }

                List<(int Index, double Value)> candidates = evaluation.GetNumbersNotStoppedBefore(rule);
                if (candidates.Count == 0) {
                    diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                        OfficeDiagnosticSeverity.Warning,
                        ExcelImageExportDiagnosticCodes.ConditionalIconSetUnsupported,
                        "Conditional formatting icon set could not be rendered because no numeric cells were found in the formatted range.",
                        evaluation.Sheet.Name + "!" + rule.Range));
                    continue;
                }

                IconResolver resolver = CreateIconResolver(rule, evaluation.GetRuleNumbers(rule, candidates));
                foreach ((int index, double value) in candidates) {
                    if (!resolver.TryResolve(value, out OfficeConditionalIconKind? kind)) continue;
                    if (!resolvedCells.Add(index)) continue;

                    ExcelVisualCell cell = cells[index];
                    icons.Add(new ExcelVisualConditionalIcon(
                        cell.Row,
                        cell.Column,
                        cell.X,
                        cell.Y,
                        cell.Width,
                        cell.Height,
                        kind ?? OfficeConditionalIconKind.None,
                        rule.IconSetShowValue));
                }
            }

            return icons;
        }

        /// <summary>Resolves the thresholds and icons of a rule once. PDF and image export must choose the same icons, custom ones included.</summary>
        internal static IconResolver CreateIconResolver(ExcelConditionalFormat rule, IReadOnlyList<double> values) => new(rule, values);

        internal sealed class IconResolver {
            private readonly (double Threshold, bool Above)[] _steps;
            // By step: whether the icon is known, and the icon, null for none.
            private readonly (bool Known, OfficeConditionalIconKind? Kind)[] _icons;

            internal IconResolver(ExcelConditionalFormat rule, IReadOnlyList<double> values) {
                if (values.Count == 0 || !TryGetIconCount(rule, out int count) || !TryResolveIconSetFamily(rule, count, out ExcelConditionalIconFamily family)) {
                    _steps = Array.Empty<(double, bool)>();
                    _icons = new (bool, OfficeConditionalIconKind?)[1];
                    return;
                }

                double min = values.Min(), max = values.Max();
                IReadOnlyList<ExcelConditionalIconSetThreshold> thresholds = rule.IconSetThresholds;
                _steps = new (double, bool)[count - 1];
                for (int index = 1; index < count; index++) {
                    _steps[index - 1] = (ResolveIconThreshold(values, min, max, count, thresholds, index), thresholds.Count == count && !thresholds[index].GreaterThanOrEqual);
                }
                _icons = new (bool, OfficeConditionalIconKind?)[count];
                for (int index = 0; index < count; index++) _icons[index] = FindIcon(rule, family, count, rule.IconSetReverse ? count - 1 - index : index);
            }

            /// <summary>False when the icon is not known. The icon is null where the rule shows none.</summary>
            internal bool TryResolve(double value, out OfficeConditionalIconKind? kind) {
                int resolved = 0;
                for (int index = 0; index < _steps.Length; index++) {
                    if (_steps[index].Above ? value > _steps[index].Threshold : value >= _steps[index].Threshold) resolved = index + 1;
                }
                (bool known, kind) = _icons[resolved];
                return known;
            }

            private static (bool Known, OfficeConditionalIconKind? Kind) FindIcon(ExcelConditionalFormat rule, ExcelConditionalIconFamily family, int count, int index) {
                if (rule.CustomIcons.Count != count) return (true, MapIconKind(family, index, count));
                ExcelConditionalFormatIcon custom = rule.CustomIcons[index];
                if (custom.IconSet == ExcelIconSet.NoIcons) return (true, null);
                var customRule = new ExcelConditionalFormat { IconSet = custom.IconSet };
                return !TryGetIconCount(customRule, out int customCount) || custom.IconId >= customCount || !TryResolveIconSetFamily(customRule, customCount, out family)
                    ? (false, null)
                    : (true, MapIconKind(family, (int)custom.IconId, customCount));
            }
        }

        private static bool CanRenderIconSet(ExcelConditionalFormat rule) =>
            TryGetIconCount(rule, out int count) && count >= 3 && count <= 5 && TryResolveIconSetFamily(rule, count, out _);

        private static bool TryResolveIconSetFamily(ExcelConditionalFormat rule, int iconCount, out ExcelConditionalIconFamily family) {
            string name = rule.IconSet?.ToString() ?? string.Empty;
            if (name.IndexOf("Arrow", StringComparison.OrdinalIgnoreCase) >= 0) {
                family = ExcelConditionalIconFamily.Arrows;
                return true;
            }

            if (name.IndexOf("Rating", StringComparison.OrdinalIgnoreCase) >= 0) {
                family = ExcelConditionalIconFamily.Ratings;
                return true;
            }

            if (name.IndexOf("Quarters", StringComparison.OrdinalIgnoreCase) >= 0) {
                family = ExcelConditionalIconFamily.Quarters;
                return true;
            }

            if (name.IndexOf("Traffic", StringComparison.OrdinalIgnoreCase) >= 0) {
                family = ExcelConditionalIconFamily.Circles;
                return true;
            }

            if (name.IndexOf("Flag", StringComparison.OrdinalIgnoreCase) >= 0) {
                family = ExcelConditionalIconFamily.Flags;
                return true;
            }

            if (name.IndexOf("Signs", StringComparison.OrdinalIgnoreCase) >= 0 ||
                name.IndexOf("Symbols", StringComparison.OrdinalIgnoreCase) >= 0) {
                family = ExcelConditionalIconFamily.Symbols;
                return true;
            }

            family = ExcelConditionalIconFamily.Symbols;
            return string.IsNullOrWhiteSpace(name);
        }

        private static bool TryGetIconCount(ExcelConditionalFormat rule, out int count) {
            string name = rule.IconSet?.ToString() ?? string.Empty;
            if (name.StartsWith("Four", StringComparison.OrdinalIgnoreCase) ||
                name.StartsWith("4", StringComparison.OrdinalIgnoreCase)) {
                count = 4;
                return true;
            }

            if (name.StartsWith("Five", StringComparison.OrdinalIgnoreCase) ||
                name.StartsWith("5", StringComparison.OrdinalIgnoreCase)) {
                count = 5;
                return true;
            }

            count = 3;
            return true;
        }

        private static double ResolveIconThreshold(IReadOnlyList<double> values, double min, double max, int iconCount, IReadOnlyList<ExcelConditionalIconSetThreshold> thresholds, int index) {
            if (thresholds.Count == iconCount && index < thresholds.Count) {
                ExcelConditionalIconSetThreshold threshold = thresholds[index];
                if (threshold.Type == ExcelConditionalFormatThresholdType.Number) {
                    if (ExcelConditionalFormatThresholds.TryParseThresholdNumber(threshold.Value, out double numeric)) {
                        return numeric;
                    }
                }

                if ((threshold.Type == ExcelConditionalFormatThresholdType.Percent) &&
                    ExcelConditionalFormatThresholds.TryParseThresholdNumber(threshold.Value, out double percent)) {
                    return min + ((max - min) * Math.Max(0D, Math.Min(100D, percent)) / 100D);
                }

                if (threshold.Type == ExcelConditionalFormatThresholdType.Percentile &&
                    ExcelConditionalFormatThresholds.TryParseThresholdNumber(threshold.Value, out double percentile)) {
                    return ExcelConditionalFormatThresholds.CalculatePercentile(values, Math.Max(0D, Math.Min(100D, percentile)));
                }
            }

            double fallbackPercent = iconCount == 3
                ? index == 1 ? 33D : 67D
                : (100D / iconCount) * index;
            return min + ((max - min) * fallbackPercent / 100D);
        }

        private static OfficeConditionalIconKind MapIconKind(ExcelConditionalIconFamily family, int index, int iconCount) {
            int normalized = Math.Max(0, Math.Min(iconCount - 1, index));
            if (family == ExcelConditionalIconFamily.Arrows) {
                if (iconCount >= 5) {
                    return normalized == 0
                        ? OfficeConditionalIconKind.RedDownArrow
                        : normalized == 1
                            ? OfficeConditionalIconKind.YellowDownArrow
                            : normalized == 2
                                ? OfficeConditionalIconKind.YellowSideArrow
                                : normalized == 3
                                    ? OfficeConditionalIconKind.YellowUpArrow
                                    : OfficeConditionalIconKind.GreenUpArrow;
                }

                if (iconCount == 4) {
                    return normalized == 0
                        ? OfficeConditionalIconKind.RedDownArrow
                        : normalized == 1
                            ? OfficeConditionalIconKind.YellowDownArrow
                            : normalized == 2
                                ? OfficeConditionalIconKind.YellowSideArrow
                                : OfficeConditionalIconKind.GreenUpArrow;
                }

                return normalized == 0
                    ? OfficeConditionalIconKind.RedDownArrow
                    : normalized == 1
                        ? OfficeConditionalIconKind.YellowSideArrow
                        : OfficeConditionalIconKind.GreenUpArrow;
            }

            if (family == ExcelConditionalIconFamily.Circles) {
                if (iconCount >= 5) {
                    return normalized == 0
                        ? OfficeConditionalIconKind.RedCircle
                        : normalized == 1
                            ? OfficeConditionalIconKind.OrangeCircle
                            : normalized == 2
                                ? OfficeConditionalIconKind.YellowCircle
                                : normalized == 3
                                    ? OfficeConditionalIconKind.LightGreenCircle
                                    : OfficeConditionalIconKind.GreenCircle;
                }

                if (iconCount == 4) {
                    return normalized == 0
                        ? OfficeConditionalIconKind.RedCircle
                        : normalized == 1
                            ? OfficeConditionalIconKind.OrangeCircle
                            : normalized == 2
                                ? OfficeConditionalIconKind.YellowCircle
                                : OfficeConditionalIconKind.GreenCircle;
                }

                return normalized == 0
                    ? OfficeConditionalIconKind.RedCircle
                    : normalized == 1
                        ? OfficeConditionalIconKind.YellowCircle
                        : OfficeConditionalIconKind.GreenCircle;
            }

            if (family == ExcelConditionalIconFamily.Ratings) {
                if (iconCount >= 5) {
                    return normalized == 0
                        ? OfficeConditionalIconKind.RatingOne
                        : normalized == 1
                            ? OfficeConditionalIconKind.RatingTwo
                            : normalized == 2
                                ? OfficeConditionalIconKind.RatingThree
                                : normalized == 3
                                    ? OfficeConditionalIconKind.RatingFour
                                    : OfficeConditionalIconKind.RatingFive;
                }

                return normalized == 0
                    ? OfficeConditionalIconKind.RatingOne
                    : normalized == 1
                        ? OfficeConditionalIconKind.RatingTwo
                        : normalized == 2
                            ? OfficeConditionalIconKind.RatingThree
                            : OfficeConditionalIconKind.RatingFour;
            }

            if (family == ExcelConditionalIconFamily.Quarters) {
                return normalized == 0
                    ? OfficeConditionalIconKind.QuarterEmpty
                    : normalized == 1
                        ? OfficeConditionalIconKind.QuarterOne
                        : normalized == 2
                            ? OfficeConditionalIconKind.QuarterTwo
                            : normalized == 3
                                ? OfficeConditionalIconKind.QuarterThree
                                : OfficeConditionalIconKind.QuarterFull;
            }

            if (family == ExcelConditionalIconFamily.Flags) {
                return normalized == 0
                    ? OfficeConditionalIconKind.RedFlag
                    : normalized == 1
                        ? OfficeConditionalIconKind.YellowFlag
                        : OfficeConditionalIconKind.GreenFlag;
            }

            return normalized == 0
                ? OfficeConditionalIconKind.RedCross
                : normalized == 1
                    ? OfficeConditionalIconKind.YellowExclamation
                    : OfficeConditionalIconKind.GreenCheck;
        }

        private enum ExcelConditionalIconFamily {
            Symbols,
            Arrows,
            Circles,
            Ratings,
            Quarters,
            Flags
        }
    }
}
