using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public sealed partial class ExcelRange {
        private OfficeImageExportOperation<ExcelImageExportOptions> CreateImageExportOperation(ExcelImageExportOptions resolved) =>
            new OfficeImageExportOperation<ExcelImageExportOptions>(resolved, resolved.Format,
                resolved.FileConflict,
                (encoding, effective) => OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => RenderImage(encoding, effective, CancellationToken.None)),
                (encoding, effective, token) => OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => RenderImage(encoding, effective, token)));
    }
    public partial class ExcelSheet {
        private OfficeImageExportOperation<ExcelImageExportOptions> CreateImageExportOperation(ExcelImageExportOptions resolved) =>
            new OfficeImageExportOperation<ExcelImageExportOptions>(resolved, resolved.Format,
                resolved.FileConflict,
                (encoding, effective) => OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => RenderImage(encoding, effective, CancellationToken.None)),
                (encoding, effective, token) => OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => RenderImage(encoding, effective, token)));

        private OfficeImageExportBatchOperation<ExcelImageExportOptions> CreateImageExportBatchOperation(ExcelImageExportOptions resolved) =>
            new OfficeImageExportBatchOperation<ExcelImageExportOptions>(resolved, resolved.Format,
                resolved.FileConflict,
                (encoding, effective) => OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => {
                    var results = new List<OfficeImageExportResult>();
                    ExportImages(encoding, results.Add, effective, CancellationToken.None);
                    return results.AsReadOnly();
                }),
                exportEach: (encoding, effective, consumer, token) => OfficeInvalidFile.ConvertImages(OfficeLimitOwners.Excel, consumer,
                    guarded => ExportImages(encoding, guarded, effective, token)));
    }
    public partial class ExcelDocument {
        /// <summary>Saves selected worksheets with per-image metadata for in-process consumers.</summary>
        internal IReadOnlyList<OfficeImageExportResult> SaveImageResults(string folderPath, ExcelImageExportOptions options) =>
            CreateImageExportBatchOperation(NormalizeWorkbookOptions(options)).Save(folderPath);

        private OfficeImageExportBatchOperation<ExcelImageExportOptions> CreateImageExportBatchOperation(ExcelImageExportOptions resolved) =>
            new OfficeImageExportBatchOperation<ExcelImageExportOptions>(resolved, resolved.Format,
                resolved.FileConflict,
                (encoding, effective) => OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => {
                    var results = new List<OfficeImageExportResult>();
                    ExportImages(encoding, results.Add, effective, CancellationToken.None);
                    return results.AsReadOnly();
                }),
                exportEach: (encoding, effective, consumer, token) => OfficeInvalidFile.ConvertImages(OfficeLimitOwners.Excel, consumer,
                    guarded => ExportImages(encoding, guarded, effective, token)));
    }
}
