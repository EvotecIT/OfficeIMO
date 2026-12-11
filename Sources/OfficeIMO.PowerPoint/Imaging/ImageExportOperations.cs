using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private OfficeImageExportOperation<PowerPointImageExportOptions> CreateImageExportOperation(
            PowerPointImageExportOptions? options) {
            PowerPointImageExportOptions snapshot = options?.Clone() ?? new PowerPointImageExportOptions();
            return new OfficeImageExportOperation<PowerPointImageExportOptions>(snapshot, snapshot.Format,
                snapshot.FileConflict,
                (encoding, effective) => PowerPointPageImageExport.Render(this, encoding, effective, CancellationToken.None),
                (encoding, effective, token) => PowerPointPageImageExport.Render(this, encoding, effective, token));
        }
    }
    public sealed partial class PowerPointDocument {
        /// <summary>Saves selected slides with per-image metadata for in-process consumers.</summary>
        internal IReadOnlyList<OfficeImageExportResult> SaveImageResults(string folderPath, PowerPointImageExportOptions options) =>
            CreateImageExportBatchOperation(options).Save(folderPath);

        private OfficeImageExportBatchOperation<PowerPointImageExportOptions> CreateImageExportBatchOperation(
            PowerPointImageExportOptions? options) {
            PowerPointImageExportOptions snapshot = options?.Clone() ?? new PowerPointImageExportOptions();
            return new OfficeImageExportBatchOperation<PowerPointImageExportOptions>(snapshot, snapshot.Format,
                snapshot.FileConflict,
                (encoding, effective) => {
                    var results = new List<OfficeImageExportResult>();
                    PowerPointPageImageExport.RenderPages(this, encoding, effective, results.Add, CancellationToken.None);
                    return results.AsReadOnly();
                },
                exportEach: (encoding, effective, consumer, token) =>
                    PowerPointPageImageExport.RenderPages(this, encoding, effective, consumer, token));
        }
    }
}
