using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>Streams workbook images to a consumer without retaining earlier payloads.</summary>
        private void ExportImages(
            OfficeImageExportFormat format,
            OfficeImageExportConsumer consumer,
            ExcelImageExportOptions resolved,
            CancellationToken cancellationToken) {
            ArgumentNullException.ThrowIfNull(consumer);
            IReadOnlyList<ExcelSheet.ExcelWorksheetImagePage>? pages = null;
            OfficeImageExportBatchProcessor.RunWithPreflight(
                resolved,
                operationCancellationToken => {
                    pages = PlanImagePages(resolved, operationCancellationToken);
                    return pages.Count;
                },
                (accept, operationCancellationToken) => ExcelSheet.RenderImagePages(
                    format, pages!, resolved, accept, operationCancellationToken),
                consumer,
                cancellationToken);
        }

        /// <summary>Streams workbook images for converters that wrap the workbook, such as the ODS bridge.</summary>
        internal void StreamImages(
            OfficeImageExportFormat format,
            OfficeImageExportConsumer consumer,
            ExcelImageExportOptions? options,
            CancellationToken cancellationToken) =>
            ExportImages(format, consumer, NormalizeWorkbookOptions(options), cancellationToken);

        /// <summary>
        /// Picks the worksheets to render and resolves their pages. Without a page selector, hidden worksheets render only
        /// with <see cref="ExcelHiddenContent.Sheets"/>; a selector renders exactly the worksheets it picks.
        /// </summary>
        private IReadOnlyList<ExcelSheet.ExcelWorksheetImagePage> PlanImagePages(
            ExcelImageExportOptions resolved,
            CancellationToken cancellationToken) {
            IReadOnlyList<ExcelSheet> allSheets = Sheets;
            IEnumerable<ExcelSheet> sheets;
            if (resolved.PageSelector == null) {
                sheets = allSheets.Where(sheet => !sheet.Hidden || resolved.IncludesHidden(ExcelHiddenContent.Sheets));
            } else {
                if (allSheets.Count == 0) throw new ArgumentException("The workbook has no worksheets to select.", nameof(resolved));
                string[] names = allSheets.Select(sheet => sheet.Name).ToArray();
                sheets = resolved.PageSelector.ResolveOutputs(names, resolved.MaxOutputs).Select(number => allSheets[number - 1]);
            }

            ExcelImageExportOptions sheetOptions = resolved.Clone();
            sheetOptions.PageSelector = null;
            var pages = new List<ExcelSheet.ExcelWorksheetImagePage>();
            foreach (ExcelSheet sheet in sheets) {
                cancellationToken.ThrowIfCancellationRequested();
                pages.AddRange(sheet.PlanImagePages(sheetOptions, applyPageSelector: false, cancellationToken));
            }
            if (resolved.PageSelector == null && pages.Count > 0) {
                List<OfficeDiagnostic> chartSheets = ChartSheets
                    .Where(chartSheet => !chartSheet.Hidden || resolved.IncludesHidden(ExcelHiddenContent.Sheets))
                    .Select(chartSheet => ExcelImageExportDiagnosticClassifier.Create(OfficeDiagnosticSeverity.Warning,
                        OfficeDiagnosticCodes.UnsupportedChart, "Chart sheet '" + chartSheet.Name + "' is not drawn.", chartSheet.Name)).ToList();
                if (chartSheets.Count > 0) {
                    ExcelSheet.ExcelWorksheetImagePage first = pages[0];
                    pages[0] = new ExcelSheet.ExcelWorksheetImagePage(first.Sheet, first.Range.WithDiagnostics(chartSheets), first.Options,
                        first.HeaderFooter, first.PageNumber, first.PageCount);
                }
            }
            return pages.AsReadOnly();
        }

        private static ExcelImageExportOptions NormalizeWorkbookOptions(ExcelImageExportOptions? options) {
            ExcelImageExportOptions resolved = (options ?? new ExcelImageExportOptions()).CreateEffectiveImageExportOptions<ExcelImageExportOptions>();
            resolved.ConditionalFormattingDate ??= DateTime.Today;
            resolved.HeaderFooterDateTime ??= DateTime.Now;
            return resolved;
        }
    }
}
