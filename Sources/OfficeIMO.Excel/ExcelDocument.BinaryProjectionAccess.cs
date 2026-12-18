using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Reopens an in-memory binary-workbook projection through the normal read-only Open XML path.
        /// Projection itself requires a writable package, but callers that requested read-only access must
        /// receive the same package access and save guards as callers loading an Open XML workbook.
        /// </summary>
        private static ExcelDocument ReopenProjectedWorkbookReadOnly(ExcelDocument projectedDocument) {
            ArgumentNullException.ThrowIfNull(projectedDocument);

            byte[] packageBytes;
            try {
                // The reopened copy is the same imported workbook, so it keeps the source's last-modified time.
                projectedDocument._keepModifiedTimestampOnSave = true;
                packageBytes = projectedDocument.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx, LossPolicy = OfficeLossPolicy.Report });
            } finally {
                projectedDocument.Dispose();
            }

            return LoadFromByteArray(
                packageBytes,
                new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly },
                filePath: null);
        }
    }
}
