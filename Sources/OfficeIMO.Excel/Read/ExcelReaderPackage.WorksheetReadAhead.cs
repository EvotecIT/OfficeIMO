using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelReaderPackage {
        // Larger worksheets already overlap their own inflation; the smallest cost less than starting a pool thread.
        private const int MaximumReadAheadBytes = OpenXmlPackagePartBufferReader.MinimumPipelinedBytes;
        private const int MinimumReadAheadBytes = 32 * 1024;
        private readonly object _readAheadGate = new();
        private string[]? _worksheetOrder;
        private int _lastWorksheetRead = -1;
        private string? _readAheadName;
        private ExcelBackgroundWork<InflatedWorksheet?>? _readAhead;
        private bool _readAheadClosed;

        /// <summary>The worksheet part chosen to be read ahead, whether or not a thread was free to read it.</summary>
        internal string? ReadAheadPartName {
            get {
                lock (_readAheadGate) return _readAheadName;
            }
        }

        /// <summary>
        /// Reads a whole worksheet part into an <see cref="OpenXmlPartBufferPool"/> buffer. Once two worksheets are read
        /// in workbook order, the following one is inflated on a pool thread while the caller works on this one. At most
        /// one worksheet of less than <see cref="MaximumReadAheadBytes"/> waits; one that fails to read ahead is read
        /// again here, so its error belongs to the read that asked for it.
        /// </summary>
        internal bool TryReadWorksheet(OpenXmlPackagePartBufferReader parts, string partName, int maximumBytes, ExcelReaderOptions options,
            CancellationToken cancellationToken, out byte[]? buffer, out int length, out bool validatedIndexedXml) {
            if (options.Execution.AllowsBackgroundProcessing && options.A1Range == null && !parts.HoldsReadBuffer(partName)) {
                cancellationToken.ThrowIfCancellationRequested();
                ExcelBackgroundWork<InflatedWorksheet?>? ready = ExchangeReadAhead(partName);
                if (ready != null && FinishReadAhead(ready) is { } inflated) {
                    if (inflated.Length <= maximumBytes && !cancellationToken.IsCancellationRequested) {
                        buffer = inflated.Buffer;
                        length = inflated.Length;
                        validatedIndexedXml = false;
                        return true;
                    }
                    OpenXmlPartBufferPool.Return(inflated.Buffer);
                }
            }
            return parts.TryRead(partName, maximumBytes, cancellationToken, out buffer, out length, out validatedIndexedXml,
                ExcelSheetReader.CanBufferUtf8WorksheetPrefix);
        }

        /// <summary>Takes the worksheet if it was read ahead, and starts on the next one when this read continues a run.</summary>
        private ExcelBackgroundWork<InflatedWorksheet?>? ExchangeReadAhead(string partName) {
            ExcelBackgroundWork<InflatedWorksheet?>? ready = null;
            ExcelBackgroundWork<InflatedWorksheet?>? unused = null;
            lock (_readAheadGate) {
                if (_readAheadClosed) return null;
                if (string.Equals(_readAheadName, partName, StringComparison.Ordinal)) {
                    ready = _readAhead;
                    _readAhead = null;
                    _readAheadName = null;
                }
                string[] order = _worksheetOrder ??= ReadWorksheetOrder();
                int previous = _lastWorksheetRead;
                int current = previous + 1 < order.Length && string.Equals(order[previous + 1], partName, StringComparison.Ordinal)
                    ? previous + 1 : Array.IndexOf(order, partName);
                _lastWorksheetRead = current;
                if (current > 0 && current == previous + 1 && current + 1 < order.Length
                    && !string.Equals(_readAheadName, order[current + 1], StringComparison.Ordinal)) {
                    unused = _readAhead;
                    _readAheadName = order[current + 1];
                    _readAhead = StartReadAhead(_readAheadName);
                }
            }
            if (unused != null) DiscardReadAhead(unused);
            return ready;
        }

        private ExcelBackgroundWork<InflatedWorksheet?>? StartReadAhead(string partName) {
            if (!Parts.TryGetLength(partName, out long declared) || declared is < MinimumReadAheadBytes or >= MaximumReadAheadBytes
                || ExcelParallelReadBudget.Reserve(1) == 0) return null;
            return new ExcelBackgroundWork<InflatedWorksheet?>(() => {
                try {
                    using OpenXmlPackagePartBufferReader? parts = Parts.TryOpenSibling();
                    return parts != null && parts.TryRead(partName, MaximumReadAheadBytes, CancellationToken.None,
                        out byte[]? buffer, out int length, ExcelSheetReader.CanBufferUtf8WorksheetPrefix)
                            ? new InflatedWorksheet(buffer!, length) : null;
                } finally {
                    ExcelParallelReadBudget.Release(1);
                }
            });
        }

        /// <summary>Returns null when no pool thread has started the work or when it failed.</summary>
        private static InflatedWorksheet? FinishReadAhead(ExcelBackgroundWork<InflatedWorksheet?> work) {
            if (!work.TryWithdraw()) return work.Join();
            ExcelParallelReadBudget.Release(1);
            return null;
        }

        private static void DiscardReadAhead(ExcelBackgroundWork<InflatedWorksheet?> work) =>
            OpenXmlPartBufferPool.Return(FinishReadAhead(work)?.Buffer);

        private void CloseReadAhead() {
            ExcelBackgroundWork<InflatedWorksheet?>? unused;
            lock (_readAheadGate) {
                _readAheadClosed = true;
                unused = _readAhead;
                _readAhead = null;
                _readAheadName = null;
            }
            if (unused != null) DiscardReadAhead(unused);
        }

        private string[] ReadWorksheetOrder() {
            var names = new List<string>();
            foreach (OfficeXmlNode sheet in Workbook.Child(Spreadsheet, "sheets").Children(Spreadsheet, "sheet")) {
                string? id = sheet.Attribute(OfficeXmlNamespaces.Relationships, "id");
                if (string.IsNullOrEmpty(id)) continue;
                (string? type, string? target, _) = FindWorkbookRelationship(id!);
                if (type == ExcelReadWorkbookParts.WorksheetRelationship && target != null) names.Add(target);
            }
            return names.ToArray();
        }

        private sealed class InflatedWorksheet {
            internal InflatedWorksheet(byte[] buffer, int length) {
                Buffer = buffer;
                Length = length;
            }

            internal byte[] Buffer { get; }

            internal int Length { get; }
        }
    }
}
