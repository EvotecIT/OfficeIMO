using OfficeIMO.GoogleWorkspace;

namespace OfficeIMO.Excel.GoogleSheets {
    internal static class GoogleSheetsPlanBuilder {
        internal static GoogleSheetsTranslationPlan Build(ExcelDocument document, GoogleSheetsSaveOptions options) {
            var report = new TranslationReport();
            var plan = new GoogleSheetsTranslationPlan(report) {
                SheetCount = document.Sheets.Count,
                TableCount = document.GetTables().Count,
                PivotTableCount = document.GetPivotTables().Count,
                NamedRangeCount = 0,
            };
            var unsupportedFunctions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var inspection = document.Inspect(new ExcelReaderOptions {
                UseCachedFormulaResult = true,
                TreatDatesUsingNumberFormat = true,
            });
            foreach (ExcelCellInfo cell in inspection.Worksheets.SelectMany(sheet => sheet.Cells)) {
                if (string.IsNullOrWhiteSpace(cell.Formula)) continue;
                plan.FormulaCount++;
                GoogleSheetsFormulaTranslation translation = GoogleSheetsFormulaCatalog.Translate(cell.Formula!, options.Formulas);
                if (!translation.IsSupported) {
                    plan.UnsupportedFormulaCount++;
                    foreach (string function in translation.UnsupportedFunctions) unsupportedFunctions.Add(function);
                }
            }

            UnsupportedFeatureMode? omitted = options.FallbackFor(UnsupportedFeatureMode.Skip);
            foreach (var sheet in document.Sheets) {
                ReportOmitted(report, omitted, "Drawings", sheet.GetShapeTexts().Count, "shape, text box or SmartArt text(s)", sheet.Name);
                ReportOmitted(report, omitted, "FormControls", sheet.CountFormControls(), "form or ActiveX control(s) with their captions", sheet.Name);
                ReportOmitted(report, omitted, "Charts", sheet.ClassicCharts.Count(chart =>
                    chart.GetAxisAndTrendlineWords().Count > 0 || chart.GetUndrawnWords().Count > 0),
                    "chart(s) with axis titles, trendline names, custom labels or text boxes", sheet.Name);
                plan.ChartCount += sheet.ClassicCharts.Count();

                ExcelSheetPageSetup pageSetup = sheet.PageSetup;
                if (HasText(pageSetup.Header) || HasText(pageSetup.Footer)
                    || pageSetup.DifferentFirstPage
                    || pageSetup.DifferentOddAndEvenPages) {
                    plan.HeaderFooterSheetCount++;
                }

                if (HasPicture(pageSetup)) {
                    plan.HeaderFooterImageSheetCount++;
                }
            }

            ReportOmitted(report, omitted, "ChartSheets", document.ChartSheets.Count(), "chart sheet(s)", null);

            if (plan.ChartCount > 0) {
                report.Add(OfficeDiagnosticSeverity.Information, "Charts", $"{plan.ChartCount} chart(s) will be evaluated against the code-owned chart support matrix.",
                    code: "SHEETS.CHART.PREFLIGHT", action: TranslationAction.Preserve, count: plan.ChartCount);
            }

            if (plan.PivotTableCount > 0) {
                report.Add(OfficeDiagnosticSeverity.Information, "PivotTables", $"{plan.PivotTableCount} pivot table(s) will be evaluated against the code-owned pivot support matrix.",
                    code: "SHEETS.PIVOT_TABLE.PREFLIGHT", action: TranslationAction.Preserve, count: plan.PivotTableCount);
            }

            if (plan.HeaderFooterSheetCount > 0) {
                plan.HasPrintLayoutRisk = true;
                AddUnsupported(report, "PrintLayout", "SHEETS.PRINT_LAYOUT", plan.HeaderFooterSheetCount, options.FallbackFor(options.UnsupportedFeatures.PrintLayout), "worksheets with print header/footer metadata");
            }

            if (plan.HeaderFooterImageSheetCount > 0) {
                report.Add(OfficeDiagnosticSeverity.Warning, "HeaderFooterImages", "Header/footer images are present and should be considered unsupported until a Google Sheets path is verified.");
            }

            plan.HasFormulaTranslationRisk = plan.UnsupportedFormulaCount > 0;
            if (plan.FormulaCount > 0 && plan.UnsupportedFormulaCount == 0) {
                report.Add(
                    OfficeDiagnosticSeverity.Information,
                    "Formulas",
                    $"All {plan.FormulaCount} formulas use functions recognized by the OfficeIMO Google Sheets compatibility catalog.",
                    code: "SHEETS.FORMULA.SUPPORTED",
                    action: TranslationAction.Preserve,
                    count: plan.FormulaCount);
            } else if (plan.UnsupportedFormulaCount > 0) {
                OfficeDiagnosticSeverity severity = options.Formulas.UnsupportedFormulaMode == GoogleSheetsUnsupportedFormulaMode.Error
                    ? OfficeDiagnosticSeverity.Error
                    : OfficeDiagnosticSeverity.Warning;
                TranslationAction action = options.Formulas.UnsupportedFormulaMode == GoogleSheetsUnsupportedFormulaMode.UseCachedValue
                    ? TranslationAction.Flatten
                    : options.Formulas.UnsupportedFormulaMode == GoogleSheetsUnsupportedFormulaMode.Error
                        ? TranslationAction.Fail
                        : TranslationAction.Preserve;
                report.Add(
                    severity,
                    "Formulas",
                    $"{plan.UnsupportedFormulaCount} formulas use functions not in the compatibility catalog: {string.Join(", ", unsupportedFunctions.OrderBy(name => name, StringComparer.OrdinalIgnoreCase))}.",
                    code: "SHEETS.FORMULA.UNSUPPORTED",
                    action: action,
                    count: plan.UnsupportedFormulaCount);
            }

            report.Add(OfficeDiagnosticSeverity.Information, "NamedRanges", "Named range counting is left conservative for now because the current public workbook API does not expose a named-range enumerator.");

            return plan;
        }

        private static void ReportOmitted(TranslationReport report, UnsupportedFeatureMode? mode, string feature, int count,
            string description, string? sheetName) {
            if (count == 0) return;
            report.Add(
                mode == null ? OfficeDiagnosticSeverity.Error : OfficeDiagnosticSeverity.Warning,
                feature,
                $"{count} {description}{(sheetName == null ? string.Empty : $" on worksheet '{sheetName}'")} cannot be carried into Google Sheets by this exporter.",
                action: mode == null ? TranslationAction.Fail : TranslationAction.Skip,
                targetId: sheetName,
                count: count);
        }

        private static void AddUnsupported(
            TranslationReport report,
            string feature,
            string codePrefix,
            int count,
            UnsupportedFeatureMode? mode,
            string description) {
            switch (mode) {
                case null:
                    report.Add(
                        OfficeDiagnosticSeverity.Error,
                        feature,
                        $"The workbook contains {count} {description}, and LossPolicy is Fail, which refuses content Google Sheets cannot hold natively.",
                        code: codePrefix + ".UNSUPPORTED",
                        action: TranslationAction.Fail,
                        count: count);
                    break;
                case UnsupportedFeatureMode.Skip:
                    report.Add(
                        OfficeDiagnosticSeverity.Warning,
                        feature,
                        $"The workbook contains {count} {description}; the current Google Sheets exporter will skip them.",
                        code: codePrefix + ".SKIPPED",
                        action: TranslationAction.Skip,
                        count: count);
                    break;
                case UnsupportedFeatureMode.Flatten:
                case UnsupportedFeatureMode.Rasterize:
                    report.Add(
                        OfficeDiagnosticSeverity.Error,
                        feature,
                        $"The selected {mode} policy for {description} cannot execute because no compatible adapter is configured.",
                        code: codePrefix + ".FALLBACK_UNAVAILABLE",
                        action: TranslationAction.Fail,
                        count: count);
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(mode));
            }
        }

        private static bool HasText(ExcelHeaderFooter headerFooter) =>
            headerFooter.Left.Text.Length > 0 || headerFooter.Center.Text.Length > 0 || headerFooter.Right.Text.Length > 0;

        private static bool HasPicture(ExcelSheetPageSetup pageSetup) {
            foreach (ExcelHeaderFooter headerFooter in new[] {
                pageSetup.Header, pageSetup.Footer, pageSetup.FirstPageHeader, pageSetup.FirstPageFooter, pageSetup.EvenPageHeader, pageSetup.EvenPageFooter
            }) {
                foreach (ExcelHeaderFooterSection section in new[] { headerFooter.Left, headerFooter.Center, headerFooter.Right }) {
                    if (section.Text.IndexOf("&G", StringComparison.Ordinal) >= 0 || section.Image != null) return true;
                }
            }

            return false;
        }
    }
}
