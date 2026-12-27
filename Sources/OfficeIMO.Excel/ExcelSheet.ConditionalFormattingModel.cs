using System.Globalization;
using System.Xml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static void ValidateConditionalFormattingDefinition(
            ExcelConditionalFormat definition,
            bool validateFormulas,
            bool validateVisual,
            bool validateStyle,
            bool allowUnknownType,
            bool updatingExisting) {
            IReadOnlyList<string> formulas = definition.Formulas;
            IReadOnlyList<OfficeColor?> colorScaleColors = definition.ColorScaleColors;
            IReadOnlyList<ExcelConditionalFormatThreshold> colorScaleThresholds = definition.ColorScaleThresholds;
            IReadOnlyList<ExcelConditionalFormatThreshold> dataBarThresholds = definition.DataBarThresholds;
            IReadOnlyList<ExcelConditionalIconSetThreshold> iconSetThresholds = definition.IconSetThresholds;
            IReadOnlyList<ExcelConditionalFormatIcon> customIcons = definition.CustomIcons;
            bool preservingExistingVisual = updatingExisting &&
                string.Equals(definition.ProjectedType, definition.TypeToken, StringComparison.Ordinal);
            if (definition.Type is not ExcelConditionalFormatType type) {
                if (!allowUnknownType || definition.UnrecognizedTypeToken == null) {
                    throw new ArgumentException("A conditional-formatting rule type is required.", nameof(definition));
                }
            } else if (!Enum.IsDefined(typeof(ExcelConditionalFormatType), type)) {
                throw new ArgumentException($"Conditional-formatting rule type '{type}' is not supported.", nameof(definition));
            }
            if (definition.Priority < 0) {
                throw new ArgumentOutOfRangeException(nameof(definition), "Conditional-formatting priority cannot be negative.");
            }
            if (!string.IsNullOrEmpty(definition.Text)) XmlConvert.VerifyXmlChars(definition.Text);
            if (definition.Operator is { } op && !Enum.IsDefined(typeof(ExcelConditionalFormattingOperator), op)) {
                throw new ArgumentException($"Conditional-formatting operator '{op}' is not supported.", nameof(definition));
            }
            if (definition.TimePeriod is { } period && !Enum.IsDefined(typeof(ExcelConditionalTimePeriod), period)) {
                throw new ArgumentException($"Conditional-formatting time period '{period}' is not supported.", nameof(definition));
            }
            if (validateStyle) {
                if (!string.IsNullOrWhiteSpace(definition.DifferentialFontName)) XmlConvert.VerifyXmlChars(definition.DifferentialFontName!);
                ValidateConditionalFormattingBorder(definition.DifferentialBorder);
                if (definition.DifferentialFontSize is OfficeLength fontSize &&
                    (fontSize < OfficeLength.Points(1) || fontSize > OfficeLength.Points(409))) {
                    throw new ArgumentOutOfRangeException(nameof(definition), "Conditional-formatting font size must be finite and between 1 and 409 points.");
                }
            }

            if (validateFormulas) {
                foreach (string formula in formulas) {
                    if (string.IsNullOrWhiteSpace(formula)) {
                        throw new ArgumentException("Conditional-formatting formulas cannot be empty.", nameof(definition));
                    }
                    XmlConvert.VerifyXmlChars(formula);
                }
                if (definition.Type == ExcelConditionalFormatType.Expression && formulas.Count == 0) {
                    throw new ArgumentException("Expression conditional-formatting rules require a formula.", nameof(definition));
                }
                if (definition.Type == ExcelConditionalFormatType.CellIs &&
                    (!definition.Operator.HasValue ||
                     (IsBetweenConditionalFormattingOperator(definition.Operator) ? formulas.Count != 2 : formulas.Count != 1))) {
                    throw new ArgumentException("Cell-is conditional-formatting rules require a supported operator and one formula, or two formulas for between/not-between.", nameof(definition));
                }
            }

            if (definition.Type == ExcelConditionalFormatType.Top10 && definition.TopBottomRank is null or 0U) {
                throw new ArgumentException("Top/bottom conditional-formatting rules require a positive rank.", nameof(definition));
            }
            if (IsTextConditionalFormattingType(definition.Type) && string.IsNullOrEmpty(definition.Text)) {
                throw new ArgumentException("Text conditional-formatting rules require text.", nameof(definition));
            }
            if (definition.Type == ExcelConditionalFormatType.TimePeriod && !definition.TimePeriod.HasValue) {
                throw new ArgumentException("Time-period conditional-formatting rules require a supported time period.", nameof(definition));
            }
            if (definition.AboveAverageStdDev.HasValue && definition.AboveAverageStdDev.Value < 0) {
                throw new ArgumentOutOfRangeException(nameof(definition), "Above-average standard deviation cannot be negative.");
            }

            if (!validateVisual) return;
            if (definition.Type == ExcelConditionalFormatType.ColorScale) {
                if (colorScaleThresholds.Count < 2 || colorScaleThresholds.Count > 3 ||
                    colorScaleColors.Count != colorScaleThresholds.Count && !(preservingExistingVisual && colorScaleColors.Count == 0) ||
                    !preservingExistingVisual && colorScaleColors.Any(color => !color.HasValue)) {
                    throw new ArgumentException("Color-scale rules require matching sets of two or three thresholds and colors.", nameof(definition));
                }
                ValidateConditionalFormattingThresholds(colorScaleThresholds.Select(item => (item.Type, item.Value)), definition.Source);
            } else if (definition.Type == ExcelConditionalFormatType.DataBar) {
                if (dataBarThresholds.Count != 2 || !definition.DataBarColor.HasValue && !preservingExistingVisual) {
                    throw new ArgumentException("Data-bar rules require exactly two thresholds and a fill color.", nameof(definition));
                }
                ValidateConditionalFormattingThresholds(dataBarThresholds.Select(item => (item.Type, item.Value)), definition.Source);
                if (definition.DataBarMinimumLength > 100U || definition.DataBarMaximumLength > 100U ||
                    definition.DataBarMinimumLength.HasValue && definition.DataBarMaximumLength.HasValue &&
                    definition.DataBarMinimumLength.Value > definition.DataBarMaximumLength.Value) {
                    throw new ArgumentOutOfRangeException(nameof(definition), "Data-bar lengths must be between 0 and 100 with minimum not greater than maximum.");
                }
                if (definition.DataBarDirection is { } direction && !Enum.IsDefined(typeof(ExcelDataBarDirection), direction) ||
                    definition.DataBarAxisPosition is { } axis && !Enum.IsDefined(typeof(ExcelDataBarAxisPosition), axis)) {
                    throw new ArgumentException("Data-bar direction or axis position is not supported.", nameof(definition));
                }
            } else if (definition.Type == ExcelConditionalFormatType.IconSet) {
                int count = iconSetThresholds.Count;
                ExcelIconSet? iconSet = definition.IconSet;
                bool knownIconSet = definition.Source == ExcelConditionalFormattingSource.Office2010Extension
                    ? IsKnownOffice2010ConditionalIconSet(iconSet)
                    : IsKnownStandardConditionalIconSet(iconSet);
                int expectedCount = GetConditionalIconSetCount(iconSet);
                if (!knownIconSet || count != expectedCount) {
                    throw new ArgumentException("Icon-set rules require an icon-set family and three to five thresholds.", nameof(definition));
                }
                if (definition.Source == ExcelConditionalFormattingSource.Standard &&
                    (definition.IconSetCustom == true || customIcons.Count > 0)) {
                    throw new ArgumentException("Custom icon-set rules require the Office 2010 extension surface.", nameof(definition));
                }
                ValidateConditionalFormattingThresholds(iconSetThresholds.Select(item => (item.Type, item.Value)), definition.Source);
                if (definition.IconSetCustom == true && customIcons.Count != count) {
                    throw new ArgumentException("Custom icon-set rules require one custom icon for each threshold.", nameof(definition));
                }
                foreach (ExcelConditionalFormatIcon icon in customIcons) {
                    int iconCount = GetConditionalIconSetCount(icon.IconSet);
                    if (!IsKnownOffice2010ConditionalIconSet(icon.IconSet) || icon.IconId >= (uint)iconCount) {
                        throw new ArgumentException("Custom icons require a supported icon-set family and an icon id between zero and four.", nameof(definition));
                    }
                }
            }
        }

        private static void ValidateConditionalFormattingThresholds(
            IEnumerable<(ExcelConditionalFormatThresholdType Type, string? Value)> thresholds,
            ExcelConditionalFormattingSource source) {
            foreach ((ExcelConditionalFormatThresholdType type, string? value) in thresholds) {
                bool known = type is ExcelConditionalFormatThresholdType.Minimum or ExcelConditionalFormatThresholdType.Maximum
                        or ExcelConditionalFormatThresholdType.Number or ExcelConditionalFormatThresholdType.Percent
                        or ExcelConditionalFormatThresholdType.Percentile or ExcelConditionalFormatThresholdType.Formula
                    || source == ExcelConditionalFormattingSource.Office2010Extension
                        && type is ExcelConditionalFormatThresholdType.AutoMinimum or ExcelConditionalFormatThresholdType.AutoMaximum;
                if (!known) {
                    throw new ArgumentException($"Conditional-formatting threshold type '{type}' is not supported.");
                }
                if (type is ExcelConditionalFormatThresholdType.Number or ExcelConditionalFormatThresholdType.Percent
                    or ExcelConditionalFormatThresholdType.Percentile or ExcelConditionalFormatThresholdType.Formula) {
                    if (string.IsNullOrWhiteSpace(value)) {
                        throw new ArgumentException($"Conditional-formatting threshold type '{type}' requires a value.");
                    }
                    XmlConvert.VerifyXmlChars(value!);
                }
            }
        }

        private static bool IsKnownStandardConditionalIconSet(ExcelIconSet? value) =>
            value.HasValue && value.Value <= ExcelIconSet.FiveQuarters && value.Value >= ExcelIconSet.ThreeArrows;

        private static bool IsKnownOffice2010ConditionalIconSet(ExcelIconSet? value) =>
            IsKnownStandardConditionalIconSet(value)
            || value is ExcelIconSet.ThreeStars or ExcelIconSet.ThreeTriangles or ExcelIconSet.FiveBoxes;

        private static int GetConditionalIconSetCount(ExcelIconSet? value) => value switch {
            ExcelIconSet.ThreeArrows or ExcelIconSet.ThreeArrowsGray or ExcelIconSet.ThreeFlags or ExcelIconSet.ThreeTrafficLights1
                or ExcelIconSet.ThreeTrafficLights2 or ExcelIconSet.ThreeSigns or ExcelIconSet.ThreeSymbols or ExcelIconSet.ThreeSymbols2
                or ExcelIconSet.ThreeStars or ExcelIconSet.ThreeTriangles => 3,
            ExcelIconSet.FourArrows or ExcelIconSet.FourArrowsGray or ExcelIconSet.FourRedToBlack or ExcelIconSet.FourRating
                or ExcelIconSet.FourTrafficLights => 4,
            ExcelIconSet.FiveArrows or ExcelIconSet.FiveArrowsGray or ExcelIconSet.FiveRating or ExcelIconSet.FiveQuarters
                or ExcelIconSet.FiveBoxes => 5,
            _ => 0
        };

        private static bool IsBetweenConditionalFormattingOperator(ExcelConditionalFormattingOperator? value) =>
            value is ExcelConditionalFormattingOperator.Between or ExcelConditionalFormattingOperator.NotBetween;

        private static bool IsTextConditionalFormattingType(ExcelConditionalFormatType? value) =>
            value is ExcelConditionalFormatType.ContainsText or ExcelConditionalFormatType.NotContainsText
                or ExcelConditionalFormatType.BeginsWith or ExcelConditionalFormatType.EndsWith;

        private static void ValidateConditionalFormattingBorder(ExcelCellBorderInfo? border) {
            if (border == null) return;
            ValidateConditionalFormattingBorderSide(border.Left);
            ValidateConditionalFormattingBorderSide(border.Right);
            ValidateConditionalFormattingBorderSide(border.Top);
            ValidateConditionalFormattingBorderSide(border.Bottom);
            ValidateConditionalFormattingBorderSide(border.Diagonal);
        }

        private static void ValidateConditionalFormattingBorderSide(ExcelBorderSideInfo? side) {
            if (side == null) return;
            if (NormalizeConditionalFormattingBorderStyle(side.Style) == null) {
                throw new ArgumentException($"Conditional-formatting border style '{side.Style}' is not supported.");
            }
            if (!string.IsNullOrWhiteSpace(side.ColorArgb)) NormalizeHexColor(side.ColorArgb!);
        }

        private static string? NormalizeConditionalFormattingBorderStyle(string? value) =>
            value?.Trim().ToLowerInvariant() switch {
                "none" => "none",
                "thin" => "thin",
                "medium" => "medium",
                "dashed" => "dashed",
                "dotted" => "dotted",
                "thick" => "thick",
                "double" => "double",
                "hair" => "hair",
                "mediumdashed" => "mediumDashed",
                "dashdot" => "dashDot",
                "mediumdashdot" => "mediumDashDot",
                "dashdotdot" => "dashDotDot",
                "mediumdashdotdot" => "mediumDashDotDot",
                "slantdashdot" => "slantDashDot",
                _ => null
            };

        private static void CaptureConditionalFormattingProjectionSignatures(ExcelConditionalFormat info) {
            info.ProjectedType = info.TypeToken;
            info.ProjectedFormulaSignature = CreateConditionalFormattingFormulaSignature(info);
            info.ProjectedVisualSignature = CreateConditionalFormattingVisualSignature(info);
            info.ProjectedStyleSignature = CreateConditionalFormattingStyleSignature(info);
            info.ProjectedPriority = info.Priority;
        }

        private static string CreateConditionalFormattingFormulaSignature(ExcelConditionalFormat info) =>
            string.Join("\u001f", info.Formulas.Select(formula => formula ?? string.Empty));

        private static string CreateConditionalFormattingVisualSignature(ExcelConditionalFormat info) {
            var values = new List<string> {
                info.TypeToken ?? string.Empty,
                string.Join("\u001e", info.ColorScaleColors.Select(ColorSignature)),
                JoinConditionalFormattingThresholds(info.ColorScaleThresholds),
                ColorSignature(info.DataBarColor),
                JoinConditionalFormattingThresholds(info.DataBarThresholds),
                info.DataBarShowValue.ToString(),
                info.DataBarMinimumLength?.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
                info.DataBarMaximumLength?.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
                info.DataBarBorder?.ToString() ?? string.Empty,
                info.DataBarGradient?.ToString() ?? string.Empty,
                info.DataBarDirection?.ToString() ?? string.Empty,
                info.DataBarAxisPosition?.ToString() ?? string.Empty,
                info.DataBarNegativeColorSameAsPositive?.ToString() ?? string.Empty,
                info.DataBarNegativeBorderColorSameAsPositive?.ToString() ?? string.Empty,
                ColorSignature(info.DataBarBorderColor),
                ColorSignature(info.DataBarNegativeColor),
                ColorSignature(info.DataBarNegativeBorderColor),
                ColorSignature(info.DataBarAxisColor),
                info.IconSet?.ToString() ?? info.UnrecognizedIconSetToken ?? string.Empty,
                info.IconSetShowValue.ToString(),
                info.IconSetReverse.ToString(),
                info.IconSetPercent?.ToString() ?? string.Empty,
                info.IconSetCustom?.ToString() ?? string.Empty,
                string.Join("\u001e", info.IconSetThresholds.Select(threshold =>
                    threshold.Type + "\u001d" + (threshold.Value ?? string.Empty) + "\u001d" + threshold.GreaterThanOrEqual)),
                string.Join("\u001e", info.CustomIcons.Select(icon =>
                    icon.IconSet + "\u001d" + icon.IconId.ToString(CultureInfo.InvariantCulture)))
            };
            return string.Join("\u001f", values);
        }

        private static string JoinConditionalFormattingThresholds(
            IReadOnlyList<ExcelConditionalFormatThreshold> thresholds) =>
            string.Join("\u001e", thresholds.Select(threshold =>
                threshold.Type + "\u001d" + (threshold.Value ?? string.Empty)));

        private static string ColorSignature(OfficeColor? color) => color?.ToString() ?? string.Empty;

        private static string CreateConditionalFormattingStyleSignature(ExcelConditionalFormat info) =>
            string.Join("\u001f", new[] {
                ColorSignature(info.DifferentialFillColor),
                ColorSignature(info.DifferentialFontColor),
                info.DifferentialFontBold?.ToString() ?? string.Empty,
                info.DifferentialFontItalic?.ToString() ?? string.Empty,
                info.DifferentialFontStrikethrough?.ToString() ?? string.Empty,
                info.DifferentialFontUnderlineStyle?.ToString() ?? string.Empty,
                info.DifferentialFontName ?? string.Empty,
                info.DifferentialFontSize?.ToPoints().ToString(CultureInfo.InvariantCulture) ?? string.Empty,
                CreateConditionalFormattingBorderSignature(info.DifferentialBorder)
            });

        private static string CreateConditionalFormattingBorderSignature(ExcelCellBorderInfo? border) {
            if (border == null) return string.Empty;
            return string.Join("\u001e", new[] {
                CreateConditionalFormattingBorderSideSignature(border.Left),
                CreateConditionalFormattingBorderSideSignature(border.Right),
                CreateConditionalFormattingBorderSideSignature(border.Top),
                CreateConditionalFormattingBorderSideSignature(border.Bottom),
                CreateConditionalFormattingBorderSideSignature(border.Diagonal),
                border.DiagonalUp.ToString(),
                border.DiagonalDown.ToString()
            });
        }

        private static string CreateConditionalFormattingBorderSideSignature(ExcelBorderSideInfo? side) =>
            side == null ? string.Empty : (side.Style ?? string.Empty) + "\u001d" + (side.ColorArgb ?? string.Empty);
    }
}
