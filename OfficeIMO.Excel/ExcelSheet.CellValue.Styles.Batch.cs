namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    private static readonly AsyncLocal<StyleBatch?> CurrentStyleBatch = new();

    /// <summary>Completes the required style tables for a converter that is about to apply styles.</summary>
    internal IDisposable BeginStyleBatch() {
        var batch = new StyleBatch(_excelDocument, saveOnDispose: true);
        try {
            _excelDocument.EditCellStyles(styles => {
                styles.EnsureStylePrimitives();
                return true;
            });
            return batch;
        } catch {
            batch.Dispose();
            throw;
        }
    }

    private IDisposable TryBeginStyleBatch() {
        // Materialize the workbook while its batch holds the write lock, before another
        // thread can try to record a cell edit against the deferred package.
        _ = OfficeIMO.Excel.OpenXml.ExcelPartRef.Workbook(_excelDocument);
        return new StyleBatch(_excelDocument);
    }

    /// <summary>Applies a range edit within a write lock and a style commit scope.</summary>
    internal void RangeEdit(Action edit) {
        WriteLockConditional(() => {
            using (TryBeginStyleBatch()) edit();
        });
    }

    internal static bool OwnsStyleBatch(ExcelDocument document) {
        for (StyleBatch? batch = CurrentStyleBatch.Value; batch != null; batch = batch.Parent) {
            if (ReferenceEquals(batch.Document, document) && batch.IsActiveOnCurrentThread) return true;
        }
        return false;
    }

    private static void RequestWrapStyleBatchSave(ExcelDocument document) {
        if (CurrentStyleBatch.Value is { } batch && ReferenceEquals(batch.Document, document) && batch.IsActiveOnCurrentThread) {
            batch.SaveOnDispose = true;
        }
    }

    private sealed class StyleBatch : IDisposable {
        private readonly int _threadId = Environment.CurrentManagedThreadId;
        internal bool SaveOnDispose { get; set; }
        private bool _disposed;

        internal StyleBatch(ExcelDocument document, bool saveOnDispose = false) {
            Document = document;
            SaveOnDispose = saveOnDispose;
            Parent = CurrentStyleBatch.Value;
            CurrentStyleBatch.Value = this;
        }

        internal ExcelDocument Document { get; }
        internal StyleBatch? Parent { get; }
        internal bool IsActiveOnCurrentThread => !_disposed && _threadId == Environment.CurrentManagedThreadId;

        public void Dispose() {
            if (_disposed) return;
            if (!ReferenceEquals(CurrentStyleBatch.Value, this) || _threadId != Environment.CurrentManagedThreadId)
                throw new InvalidOperationException("Style batches must be disposed in their creation order on the owning thread.");
            _disposed = true;
            CurrentStyleBatch.Value = Parent;
            if (!Document.IsOpenXmlDocumentExposed) return;
            if (Parent is { } parent && ReferenceEquals(parent.Document, Document)) {
                parent.SaveOnDispose |= SaveOnDispose;
            } else if (!OwnsStyleBatch(Document)) {
                Document.CommitPendingStylesheet(SaveOnDispose);
            }
        }
    }
}
