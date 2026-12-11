using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public sealed partial class ExcelRange {
        /// <summary>
        /// Creates a format-neutral visual snapshot for this range.
        /// </summary>
        public ExcelRangeVisualInfo CreateVisualSnapshot(ExcelImageExportOptions? options = null) =>
            ExcelRangeVisualSnapshotBuilder.Build(Sheet, SingleArea("Image export"), NormalizeOptions(options));

        /// <summary>Renders this range from options the caller's entry point already resolved.</summary>
        private OfficeImageExportResult RenderImage(
            OfficeImageExportFormat format,
            ExcelImageExportOptions resolved,
            CancellationToken cancellationToken) {
            return OfficeImageExportExecutionScope.Run(
                resolved,
                cancellationToken,
                token => {
                    ExcelRangeVisualInfo snapshot = ExcelRangeVisualSnapshotBuilder.Build(
                        Sheet,
                        SingleArea("Image export"),
                        resolved,
                        cancellationToken: token);
                    return ExcelRangeImageRenderer.Render(snapshot, format, resolved, token);
                });
        }

        /// <summary>
        /// Copies and validates the options for a range export, which renders its own cells: a page selector, a scope other than
        /// the used range and page breaks are rejected.
        /// </summary>
        private static ExcelImageExportOptions NormalizeOptions(ExcelImageExportOptions? options) {
            ExcelImageExportOptions resolved = (options ?? new ExcelImageExportOptions()).CreateEffectiveImageExportOptions<ExcelImageExportOptions>();
            resolved.RejectWorksheetScope();
            resolved.ConditionalFormattingDate ??= System.DateTime.Today;
            return resolved;
        }

    }
}
