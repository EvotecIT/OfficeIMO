using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Creates Excel image-export diagnostics with an explicit fidelity-loss classification.
    /// </summary>
    internal static class ExcelImageExportDiagnosticClassifier {
        internal static OfficeDiagnostic Create(
            OfficeDiagnosticSeverity severity,
            string code,
            string message,
            string? source = null) =>
            OfficeImageExportDiagnostics.Create(
                severity,
                code,
                message,
                source,
                Classify(code));

        internal static OfficeConversionLossKind Classify(string code) {
            ArgumentException.ThrowIfNullOrWhiteSpace(code);

            switch (code) {
                case ExcelImageExportDiagnosticCodes.PrintAreaMultipleAreasSplit:
                case ExcelImageExportDiagnosticCodes.ManualPageBreaksSplit:
                    return OfficeConversionLossKind.None;

                case ExcelImageExportDiagnosticCodes.CellTextRotationApproximation:
                case ExcelImageExportDiagnosticCodes.CellStackedTextRotationUnsupported:
                case ExcelImageExportDiagnosticCodes.CellTextRotationUnsupported:
                case ExcelImageExportDiagnosticCodes.CellRichTextLayoutApproximation:
                case ExcelImageExportDiagnosticCodes.FillPatternApproximation:
                case ExcelImageExportDiagnosticCodes.ConditionalIconSetApproximation:
                case ExcelImageExportDiagnosticCodes.ConditionalExtensionApproximation:
                case ExcelImageExportDiagnosticCodes.ConditionalFormulaThresholdApproximation:
                case ExcelImageExportDiagnosticCodes.CellCommentBodyApproximation:
                case ExcelImageExportDiagnosticCodes.ThreadedCommentBodyApproximation:
                case ExcelImageExportDiagnosticCodes.DrawingShapeTextRotationApproximation:
                case ExcelImageExportDiagnosticCodes.DrawingShapeTextAutoFitUnsupported:
                case ExcelImageExportDiagnosticCodes.DrawingShapeTextVerticalOrientationUnsupported:
                case ExcelImageExportDiagnosticCodes.ChartBubbleSettingsApproximated:
                case OfficeDiagnosticCodes.ChartFlattened:
                case OfficeDiagnosticCodes.ChartApproximation:
                case ExcelImageExportDiagnosticCodes.ChartDataLabelPointOverridesApproximated:
                case ExcelImageExportDiagnosticCodes.ChartAreaStyleApproximation:
                case ExcelImageExportDiagnosticCodes.ChartGridlineStyleApproximation:
                case ExcelImageExportDiagnosticCodes.ChartAxisStyleApproximation:
                case ExcelImageExportDiagnosticCodes.ChartAxisTickLabelPositionApproximation:
                case ExcelImageExportDiagnosticCodes.ChartAxisMinorTickMarkPlacementApproximation:
                case ExcelImageExportDiagnosticCodes.ChartAxisCrossingApproximation:
                case ExcelImageExportDiagnosticCodes.ChartAxisScaleApproximation:
                case ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation:
                case ExcelImageExportDiagnosticCodes.ChartCategoryAxisNumberFormatUnsupported:
                case ExcelImageExportDiagnosticCodes.ChartSecondaryAxisUnsupported:
                case ExcelImageExportDiagnosticCodes.ChartTextStyleApproximation:
                case ExcelImageExportDiagnosticCodes.ChartSeriesStyleApproximation:
                case ExcelImageExportDiagnosticCodes.PrintAreaMissing:
                case ExcelImageExportDiagnosticCodes.PrintAreaMultipleAreasUnsupported:
                case ExcelImageExportDiagnosticCodes.PrintAreaUnsupported:
                case ExcelImageExportDiagnosticCodes.ManualPageBreaksSingleImageUnsupported:
                case ExcelImageExportDiagnosticCodes.PageSetupUnsupported:
                case ExcelImageExportDiagnosticCodes.PageSetupPaperSizeDefaulted:
                case ExcelImageExportDiagnosticCodes.PageSetupPaperSizeUnsupported:
                case ExcelImageExportDiagnosticCodes.HeaderFooterFormattingApproximation:
                case ExcelImageExportDiagnosticCodes.HeaderFooterImageApproximation:
                case ExcelImageExportDiagnosticCodes.SparklineRenderingApproximation:
                    return OfficeConversionLossKind.Approximation;

                case ExcelImageExportDiagnosticCodes.CellTextClipped:
                case ExcelImageExportDiagnosticCodes.CellTextOccludedByDrawing:
                case ExcelImageExportDiagnosticCodes.MergedCellBorderOmitted:
                case ExcelImageExportDiagnosticCodes.FillGradientUnsupported:
                case ExcelImageExportDiagnosticCodes.ConditionalRuleUnsupported:
                case ExcelImageExportDiagnosticCodes.ConditionalReferenceLimitExceeded:
                case ExcelImageExportDiagnosticCodes.ConditionalIconSetUnsupported:
                case ExcelImageExportDiagnosticCodes.ConditionalColorScaleUnsupported:
                case ExcelImageExportDiagnosticCodes.ConditionalDataBarUnsupported:
                case ExcelImageExportDiagnosticCodes.ConditionalCellIsUnsupported:
                case ExcelImageExportDiagnosticCodes.ConditionalFormulaUnsupported:
                case ExcelImageExportDiagnosticCodes.ConditionalTopBottomUnsupported:
                case ExcelImageExportDiagnosticCodes.ConditionalAboveAverageUnsupported:
                case ExcelImageExportDiagnosticCodes.ConditionalTextRuleUnsupported:
                case ExcelImageExportDiagnosticCodes.ConditionalTimePeriodUnsupported:
                case ExcelImageExportDiagnosticCodes.ConditionalDifferentialFormatUnsupported:
                case ExcelImageExportDiagnosticCodes.ImageHyperlinkUnsupported:
                case ExcelImageExportDiagnosticCodes.ImageBytesMissing:
                case ExcelImageExportDiagnosticCodes.ImageFormatUnknown:
                case ExcelImageExportDiagnosticCodes.ImageAnchorHidden:
                case ExcelImageExportDiagnosticCodes.ChartAnchorHidden:
                case ExcelImageExportDiagnosticCodes.DrawingShapeAnchorHidden:
                case ExcelImageExportDiagnosticCodes.HiddenRowsOmitted:
                case ExcelImageExportDiagnosticCodes.HiddenColumnsOmitted:
                case ExcelImageExportDiagnosticCodes.CellCommentUnsupported:
                case ExcelImageExportDiagnosticCodes.ThreadedCommentUnsupported:
                case ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported:
                case ExcelImageExportDiagnosticCodes.ChartSnapshotUnavailable:
                case ExcelImageExportDiagnosticCodes.ChartBubbleNegativeSizesUnsupported:
                case OfficeDiagnosticCodes.UnsupportedChart:
                case OfficeDiagnosticCodes.FormControlsOmitted:
                case OfficeDiagnosticCodes.ContentOmitted:
                case ExcelImageExportDiagnosticCodes.ChartAxisUnitUnsupported:
                case ExcelImageExportDiagnosticCodes.ChartTrendlineUnsupported:
                case ExcelImageExportDiagnosticCodes.ChartDataLabelLeaderLinesUnsupported:
                case ExcelImageExportDiagnosticCodes.PrintTitlesUnsupported:
                case ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported:
                case ExcelImageExportDiagnosticCodes.SparklineKindUnsupported:
                case ExcelImageExportDiagnosticCodes.SparklineRangeUnsupported:
                case ExcelImageExportDiagnosticCodes.SparklineExternalRangeUnsupported:
                case ExcelImageExportDiagnosticCodes.SparklineDataMissing:
                    return OfficeConversionLossKind.Omission;

                default:
                    throw new ArgumentOutOfRangeException(
                        nameof(code),
                        code,
                        "Excel image-export diagnostic codes require an explicit fidelity-loss classification.");
            }
        }
    }
}
