#pragma warning disable RS0026 // The required path or stream keeps the save overloads unambiguous.
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // What the save in progress can't carry. A save that runs another one, such as a Strict save, shares its report.
        private SaveReportScope? _saveReport;

        /// <summary>Saves the workbook back to the file or stream it was opened from.</summary>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        public OfficeConversionReport Save(ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
            if (string.IsNullOrEmpty(FilePath) && _sourceStream != null) return Save(_sourceStream, options, cancellationToken);
            using SaveReportScope saved = BeginSaveReport(cancellationToken);
            SaveFile(FilePath, options, cancellationToken);
            return saved.Report.ToPath(FilePath!, SavedSheetCount);
        }

        /// <summary>Saves the workbook to an Excel file and makes it the associated file.</summary>
        /// <param name="path">Destination path. Its extension selects the Excel file type.</param>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        /// <exception cref="OfficeConversionException">The Excel file type can't carry content the workbook holds and <see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>, or, under either policy, an XLS save meets content the writer can't leave out; the exception's report lists every such item, and the destination is not changed.</exception>
        public OfficeConversionReport Save(string path, ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            using SaveReportScope saved = BeginSaveReport(cancellationToken);
            SaveFile(path, options, cancellationToken);
            return saved.Report.ToPath(path, SavedSheetCount);
        }

        /// <summary>Saves the workbook to a stream, which stays open. The associated destination does not change.</summary>
        /// <param name="stream">Writable destination stream.</param>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        /// <exception cref="OfficeConversionException">The Excel file type can't carry content the workbook holds and <see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>, or, under either policy, an XLS save meets content the writer can't leave out; the exception's report lists every such item, and the destination is not changed.</exception>
        public OfficeConversionReport Save(Stream stream, ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
            using SaveReportScope saved = BeginSaveReport(cancellationToken);
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            options = CopyForSave(options);
            ExcelFileFormat format = options?.Format ?? ExcelFileFormat.Xlsx;
            if (format == ExcelFileFormat.SpreadsheetMl2003) SaveSpreadsheetXmlToStream(stream, options, cancellationToken);
            else if (SavesStrict(options)) SaveStrictToStream(stream, options ?? new ExcelSaveOptions(), cancellationToken);
            else if (ResolveSavePassword(options) is string password) SaveEncrypted(stream, password, format, options, cancellationToken);
            else Save(stream, format, options, cancellationToken);
            signatures.Complete();
            return saved.Report.ToStream(StreamTarget(format), SavedSheetCount);
        }

        /// <summary>Asynchronously saves the workbook back to the file or stream it was opened from.</summary>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        public async Task<OfficeConversionReport> SaveAsync(ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
            if (string.IsNullOrEmpty(FilePath) && _sourceStream != null)
                return await SaveAsync(_sourceStream, options, cancellationToken).ConfigureAwait(false);
            using SaveReportScope saved = BeginSaveReport(cancellationToken);
            await SaveFileAsync(FilePath, options, cancellationToken).ConfigureAwait(false);
            return saved.Report.ToPath(FilePath!, SavedSheetCount);
        }

        /// <summary>Asynchronously saves the workbook to an Excel file and makes it the associated file.</summary>
        /// <param name="path">Destination path. Its extension selects the Excel file type.</param>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        public async Task<OfficeConversionReport> SaveAsync(string path, ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            using SaveReportScope saved = BeginSaveReport(cancellationToken);
            await SaveFileAsync(path, options, cancellationToken).ConfigureAwait(false);
            return saved.Report.ToPath(path, SavedSheetCount);
        }

        /// <summary>Asynchronously saves the workbook to a stream, which stays open. The associated destination does not change.</summary>
        /// <param name="stream">Writable destination stream.</param>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        public async Task<OfficeConversionReport> SaveAsync(Stream stream, ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
            using SaveReportScope saved = BeginSaveReport(cancellationToken);
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            options = CopyForSave(options);
            await SaveToStreamAsync(stream, options, cancellationToken).ConfigureAwait(false);
            signatures.Complete();
            return saved.Report.ToStream(StreamTarget(options?.Format ?? ExcelFileFormat.Xlsx), SavedSheetCount);
        }

        /// <summary>Saves an independent copy without changing this workbook's associated destination.</summary>
        /// <param name="path">Destination path. Its extension selects the Excel file type.</param>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        public OfficeConversionReport SaveCopy(string path, ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
            using SaveReportScope saved = BeginSaveReport(cancellationToken);
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ExcelFinishedPackage package = CreateCopy(path, ref options, cancellationToken);
            try {
                CommitPreparedPackageToFile(path, package, options, cancellationToken);
            } finally {
                package.EndHold();
            }
            signatures.Complete();
            return saved.Report.ToPath(path, SavedSheetCount);
        }

        /// <summary>Asynchronously saves an independent copy without changing this workbook's associated destination.</summary>
        /// <param name="path">Destination path. Its extension selects the Excel file type.</param>
        /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        /// <returns>What was written and what the file type could not carry.</returns>
        public async Task<OfficeConversionReport> SaveCopyAsync(string path, ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
            using SaveReportScope saved = BeginSaveReport(cancellationToken);
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ExcelFinishedPackage package = CreateCopy(path, ref options, cancellationToken);
            try {
                await CommitPreparedPackageToFileAsync(path, package, options, cancellationToken).ConfigureAwait(false);
            } finally {
                package.EndHold();
            }
            signatures.Complete();
            return saved.Report.ToPath(path, SavedSheetCount);
        }

        /// <summary>Encodes the workbook in the format and with the settings the options select.</summary>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the encoding.</param>
        /// <exception cref="OfficeConversionException">The Excel file type can't carry content the workbook holds and <see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>, or, under either policy, an XLS save meets content the writer can't leave out; the exception's report lists every such item, and the destination is not changed.</exception>
        public byte[] ToBytes(ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
            if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
            using var stream = new MemoryStream();
            Save(stream, options, cancellationToken);
            // A package written in one piece fills the stream's buffer exactly, so the buffer is the result.
            return stream.TryGetBuffer(out ArraySegment<byte> buffer) && buffer.Offset == 0 && buffer.Count == buffer.Array!.Length
                ? buffer.Array
                : stream.ToArray();
        }

        private static string StreamTarget(ExcelFileFormat format) =>
            format == ExcelFileFormat.SpreadsheetMl2003 ? "XML" : format.ToString().ToUpperInvariant();

        private ExcelFinishedPackage CreateCopy(string path, ref ExcelSaveOptions? options, CancellationToken cancellationToken) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            options = CopyForSave(options);
            SaveConflictPolicy(options, path);
            EnsureEarlyBiffOutputPath(path);
            ExcelFileFormat format = GetSaveCopyFormat(path);
            EnsureDestinationFileWritable(path);
            EnsureDirectoryWritable(path);
            return PrepareSaveCopy(path, format, options, cancellationToken);
        }

        /// <summary>Adds the content of the imported file that this workbook doesn't hold, which the save in progress can't write.</summary>
        private void ReportSourceLoss(bool vbaProjectKept = false) {
            if (_saveReport is not { SourceLossAdded: false } saving) return;
            saving.SourceLossAdded = true;
            saving.Report.Add(Volatile.Read(ref _sourceLoadDiagnostics).Where(finding => finding.LossKind != OfficeConversionLossKind.None
                && !(vbaProjectKept && finding.Code == "XLS-COMPOUND-VBAPROJECT")));
        }

        private OfficeConversionException RefuseSourceLoss(string message, bool vbaProjectKept = false) {
            using SaveReportScope refused = BeginSaveReport(CancellationToken.None);
            ReportSourceLoss(vbaProjectKept);
            return refused.Report.Refused(message);
        }

        private SaveReportScope BeginSaveReport(CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            KeepPooledCellsForSave();
            return new SaveReportScope(this);
        }

        private sealed class SaveReportScope : IDisposable {
            private readonly ExcelDocument _document;
            private readonly SaveReportScope? _outer;
            private bool _sourceLossAdded;

            internal SaveReportScope(ExcelDocument document) {
                _document = document;
                _outer = document._saveReport;
                Report = _outer?.Report ?? new OfficeSaveReport("Excel");
                document._saveReport = this;
            }

            internal OfficeSaveReport Report { get; }

            internal bool SourceLossAdded {
                get => _outer?.SourceLossAdded ?? _sourceLossAdded;
                set {
                    if (_outer != null) _outer.SourceLossAdded = value;
                    else _sourceLossAdded = value;
                }
            }

            private Action? _atEnd;

            /// <summary>Runs an action when the whole save is over, also when it failed.</summary>
            internal void RunAtEnd(Action action) {
                if (_outer != null) _outer.RunAtEnd(action);
                else _atEnd += action;
            }

            public void Dispose() {
                _document._saveReport = _outer;
                _atEnd?.Invoke();
                _document.EndPooledCellsSave();
            }
        }
    }
}
