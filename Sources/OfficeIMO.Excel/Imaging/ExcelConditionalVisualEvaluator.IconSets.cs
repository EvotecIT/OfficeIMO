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
                    if (!resolver.TryResolve(value, out OfficeConditionalIcon icon)) continue;
                    if (!resolvedCells.Add(index)) continue;

                    ExcelVisualCell cell = cells[index];
                    icons.Add(new ExcelVisualConditionalIcon(
                        cell.Row,
                        cell.Column,
                        cell.X,
                        cell.Y,
                        cell.Width,
                        cell.Height,
                        icon,
                        rule.IconSetShowValue,
                        cell.Style));
                }
            }

            return icons;
        }

        /// <summary>Resolves the thresholds and icons of a rule once. PDF and image export must choose the same icons, custom ones included.</summary>
        internal static IconResolver CreateIconResolver(ExcelConditionalFormat rule, IReadOnlyList<double> values) => new(rule, values);

        internal sealed class IconResolver {
            private readonly (double Threshold, bool Above)[] _steps;
            // By step: the icon, or null where it is not known.
            private readonly OfficeConditionalIcon?[] _icons;

            internal IconResolver(ExcelConditionalFormat rule, IReadOnlyList<double> values) {
                OfficeConditionalIcon[] icons = values.Count > 0 && GetIconSet(rule) is { } set ? GetIcons(set) : Array.Empty<OfficeConditionalIcon>();
                int count = icons.Length;
                if (count == 0) {
                    _steps = Array.Empty<(double, bool)>();
                    _icons = new OfficeConditionalIcon?[1];
                    return;
                }

                double min = values.Min(), max = values.Max();
                IReadOnlyList<ExcelConditionalIconSetThreshold> thresholds = rule.IconSetThresholds;
                _steps = new (double, bool)[count - 1];
                for (int index = 1; index < count; index++) {
                    _steps[index - 1] = (ResolveIconThreshold(values, min, max, count, thresholds, index), thresholds.Count == count && !thresholds[index].GreaterThanOrEqual);
                }
                _icons = new OfficeConditionalIcon?[count];
                for (int index = 0; index < count; index++) _icons[index] = FindIcon(rule, icons, rule.IconSetReverse ? count - 1 - index : index);
            }

            /// <summary>False when the icon is not known. The icon is none where the rule shows none.</summary>
            internal bool TryResolve(double value, out OfficeConditionalIcon icon) {
                int resolved = 0;
                for (int index = 0; index < _steps.Length; index++) {
                    if (_steps[index].Above ? value > _steps[index].Threshold : value >= _steps[index].Threshold) resolved = index + 1;
                }
                icon = _icons[resolved] ?? OfficeConditionalIcon.None;
                return _icons[resolved].HasValue;
            }

            private static OfficeConditionalIcon? FindIcon(ExcelConditionalFormat rule, OfficeConditionalIcon[] icons, int index) {
                if (rule.CustomIcons.Count != icons.Length) return icons[index];
                ExcelConditionalFormatIcon custom = rule.CustomIcons[index];
                if (custom.IconSet == ExcelIconSet.NoIcons) return OfficeConditionalIcon.None;
                OfficeConditionalIcon[] others = GetIcons(custom.IconSet);
                return custom.IconId < others.Length ? others[custom.IconId] : null;
            }
        }

        internal static double GetIconFontSize(ExcelCellStyleInfo? style) => style?.FontSize?.ToPoints() ?? 11D;

        internal static OfficeTextVerticalAlignment GetIconAlignment(ExcelCellStyleInfo? style) => style?.VerticalAlignment switch {
            ExcelVerticalAlignment.Top => OfficeTextVerticalAlignment.Top,
            null or ExcelVerticalAlignment.Bottom => OfficeTextVerticalAlignment.Bottom,
            _ => OfficeTextVerticalAlignment.Center
        };

        /// <summary>The icon set of a rule. A file that names none means three traffic lights.</summary>
        private static ExcelIconSet? GetIconSet(ExcelConditionalFormat rule) =>
            rule.IconSet ?? (rule.UnrecognizedIconSetToken == null ? ExcelIconSet.ThreeTrafficLights1 : null);

        private static bool CanRenderIconSet(ExcelConditionalFormat rule) => GetIconSet(rule) is { } set && GetIcons(set).Length > 0;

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

        /// <summary>The icons of a set from the lowest value to the highest, or none for a set without icons.</summary>
        private static OfficeConditionalIcon[] GetIcons(ExcelIconSet set) => set switch {
            ExcelIconSet.ThreeArrows => new OfficeConditionalIcon[] { OfficeConditionalIconKind.RedDownArrow, OfficeConditionalIconKind.YellowSideArrow, OfficeConditionalIconKind.GreenUpArrow },
            ExcelIconSet.FourArrows => new OfficeConditionalIcon[] { OfficeConditionalIconKind.RedDownArrow, OfficeConditionalIconKind.YellowDownArrow, OfficeConditionalIconKind.YellowUpArrow, OfficeConditionalIconKind.GreenUpArrow },
            ExcelIconSet.FiveArrows => new OfficeConditionalIcon[] { OfficeConditionalIconKind.RedDownArrow, OfficeConditionalIconKind.YellowDownArrow, OfficeConditionalIconKind.YellowSideArrow, OfficeConditionalIconKind.YellowUpArrow, OfficeConditionalIconKind.GreenUpArrow },
            ExcelIconSet.ThreeArrowsGray => Recolor(GetIcons(ExcelIconSet.ThreeArrows), OfficeConditionalIconColor.Gray),
            ExcelIconSet.FourArrowsGray => Recolor(GetIcons(ExcelIconSet.FourArrows), OfficeConditionalIconColor.Gray),
            ExcelIconSet.FiveArrowsGray => Recolor(GetIcons(ExcelIconSet.FiveArrows), OfficeConditionalIconColor.Gray),
            ExcelIconSet.ThreeFlags => new OfficeConditionalIcon[] { OfficeConditionalIconKind.RedFlag, OfficeConditionalIconKind.YellowFlag, OfficeConditionalIconKind.GreenFlag },
            ExcelIconSet.ThreeTrafficLights1 => new OfficeConditionalIcon[] { OfficeConditionalIconKind.RedCircle, OfficeConditionalIconKind.YellowCircle, OfficeConditionalIconKind.GreenCircle },
            ExcelIconSet.ThreeTrafficLights2 => new OfficeConditionalIcon[] {
                new(OfficeConditionalIconKind.RedCircle, OfficeConditionalIconShape.RimmedCircle, OfficeConditionalIconColor.Red),
                new(OfficeConditionalIconKind.YellowCircle, OfficeConditionalIconShape.RimmedCircle, OfficeConditionalIconColor.Gold),
                new(OfficeConditionalIconKind.GreenCircle, OfficeConditionalIconShape.RimmedCircle, OfficeConditionalIconColor.Green)
            },
            ExcelIconSet.FourTrafficLights => new OfficeConditionalIcon[] { BlackLight, OfficeConditionalIconKind.RedCircle, OfficeConditionalIconKind.YellowCircle, OfficeConditionalIconKind.GreenCircle },
            ExcelIconSet.FourRedToBlack => new OfficeConditionalIcon[] {
                BlackLight,
                new(OfficeConditionalIconKind.QuarterEmpty, OfficeConditionalIconShape.Circle, OfficeConditionalIconColor.LightGray),
                new(OfficeConditionalIconKind.OrangeCircle, OfficeConditionalIconShape.Circle, OfficeConditionalIconColor.Pink),
                new(OfficeConditionalIconKind.RedCircle, OfficeConditionalIconShape.Circle, OfficeConditionalIconColor.LightRed)
            },
            ExcelIconSet.ThreeSigns => new OfficeConditionalIcon[] {
                new(OfficeConditionalIconKind.RedCross, OfficeConditionalIconShape.Diamond, OfficeConditionalIconColor.Red),
                new(OfficeConditionalIconKind.YellowExclamation, OfficeConditionalIconShape.Triangle, OfficeConditionalIconColor.Gold),
                OfficeConditionalIconKind.GreenCircle
            },
            ExcelIconSet.ThreeSymbols => new OfficeConditionalIcon[] {
                new(OfficeConditionalIconKind.RedCross, OfficeConditionalIconShape.CircledCross, OfficeConditionalIconColor.Red),
                new(OfficeConditionalIconKind.YellowExclamation, OfficeConditionalIconShape.CircledExclamation, OfficeConditionalIconColor.Gold),
                new(OfficeConditionalIconKind.GreenCheck, OfficeConditionalIconShape.CircledCheck, OfficeConditionalIconColor.Green)
            },
            ExcelIconSet.ThreeSymbols2 => new OfficeConditionalIcon[] { OfficeConditionalIconKind.RedCross, OfficeConditionalIconKind.YellowExclamation, OfficeConditionalIconKind.GreenCheck },
            ExcelIconSet.ThreeTriangles => new OfficeConditionalIcon[] {
                new(OfficeConditionalIconKind.RedDownArrow, OfficeConditionalIconShape.SmallDownTriangle, OfficeConditionalIconColor.Red),
                new(OfficeConditionalIconKind.YellowSideArrow, OfficeConditionalIconShape.Dash, OfficeConditionalIconColor.Gold),
                new(OfficeConditionalIconKind.GreenUpArrow, OfficeConditionalIconShape.SmallUpTriangle, OfficeConditionalIconColor.Green)
            },
            // Four ratings start with one filled bar, five with none.
            ExcelIconSet.FourRating => Levels(OfficeConditionalIconKind.RatingOne, OfficeConditionalIconShape.Bars, 4, firstLevel: 1),
            ExcelIconSet.FiveRating => Levels(OfficeConditionalIconKind.RatingOne, OfficeConditionalIconShape.Bars, 5),
            ExcelIconSet.FiveQuarters => Levels(OfficeConditionalIconKind.QuarterEmpty, OfficeConditionalIconShape.Quarters, 5),
            ExcelIconSet.FiveBoxes => Levels(OfficeConditionalIconKind.QuarterEmpty, OfficeConditionalIconShape.Boxes, 5),
            ExcelIconSet.ThreeStars => Levels(OfficeConditionalIconKind.RatingOne, OfficeConditionalIconShape.Star, 3, kindStep: 2),
            _ => Array.Empty<OfficeConditionalIcon>()
        };

        private static OfficeConditionalIcon BlackLight =>
            new(OfficeConditionalIconKind.QuarterFull, OfficeConditionalIconShape.Circle, OfficeConditionalIconColor.Charcoal);

        private static OfficeConditionalIcon[] Recolor(OfficeConditionalIcon[] icons, OfficeConditionalIconColor color) =>
            icons.Select(icon => new OfficeConditionalIcon(icon.Kind, icon.Shape, color, icon.Level)).ToArray();

        private static OfficeConditionalIcon[] Levels(OfficeConditionalIconKind first, OfficeConditionalIconShape shape, int count, int firstLevel = 0, int kindStep = 1) =>
            Enumerable.Range(0, count).Select(index => new OfficeConditionalIcon(first + index * kindStep, shape, level: firstLevel + index)).ToArray();
    }
}
