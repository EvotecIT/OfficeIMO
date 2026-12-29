using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelReaderPackage {
        // Larger worksheets already overlap their own inflation; the smallest cost less than starting a pool thread.
        private const int MaximumReadAheadBytes = OpenXmlPackagePartBufferReader.MinimumPipelinedBytes - 1;
        private const int MinimumReadAheadBytes = 32 * 1024;
        private readonly object _readAheadGate = new();
        private string[]? _worksheetOrder;
        private int _lastWorksheetRead = -1;
        private string? _readAheadName;
        private ReadAhead? _readAhead;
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
        /// one worksheet of up to <see cref="MaximumReadAheadBytes"/> waits; one that fails to read ahead is read
        /// again here, so its error belongs to the read that asked for it.
        /// </summary>
        internal bool TryReadWorksheet(OpenXmlPackagePartBufferReader parts, string partName, int maximumBytes, ExcelReaderOptions options,
            CancellationToken cancellationToken, out byte[]? buffer, out int length, out bool validatedIndexedXml) {
            if (options.Execution.AllowsBackgroundProcessing && options.A1Range == null && !parts.HoldsReadBuffer(partName)) {
                cancellationToken.ThrowIfCancellationRequested();
                ReadAhead? ready = ExchangeReadAhead(partName);
                if (ready != null && ready.Finish(cancellationToken) is { } inflated) {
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
        private ReadAhead? ExchangeReadAhead(string partName) {
            ReadAhead? ready = null;
            ReadAhead? unused = null;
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
            unused?.Discard();
            return ready;
        }

        private ReadAhead? StartReadAhead(string partName) {
            if (!Parts.HasOrdinarySize(partName, MinimumReadAheadBytes, MaximumReadAheadBytes)
                || ExcelParallelReadBudget.Reserve(1) == 0) return null;
            return new ReadAhead(Parts, partName);
        }

        private void CloseReadAhead() {
            ReadAhead? unused;
            lock (_readAheadGate) {
                _readAheadClosed = true;
                unused = _readAhead;
                _readAhead = null;
                _readAheadName = null;
            }
            unused?.Discard();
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

        /// <summary>One worksheet inflated through its own archive cursor on a pool thread.</summary>
        private sealed class ReadAhead {
            private readonly CancellationTokenSource _cancellation = new();
            private readonly ExcelBackgroundWork<InflatedWorksheet?> _work;

            /// <summary>The caller has reserved one helper from <see cref="ExcelParallelReadBudget"/>.</summary>
            internal ReadAhead(OpenXmlPackagePartBufferReader package, string partName) {
                CancellationToken token = _cancellation.Token;
                _work = new ExcelBackgroundWork<InflatedWorksheet?>(() => {
                    try {
                        using OpenXmlPackagePartBufferReader? parts = package.TryOpenSibling();
                        return parts != null && parts.TryRead(partName, MaximumReadAheadBytes, token,
                            out byte[]? buffer, out int length, ExcelSheetReader.CanBufferUtf8WorksheetPrefix)
                                ? new InflatedWorksheet(buffer!, length) : null;
                    } finally {
                        ExcelParallelReadBudget.Release(1);
                    }
                });
            }

            /// <summary>Returns null when no pool thread has started the work, when it failed or when the caller cancels.</summary>
            internal InflatedWorksheet? Finish(CancellationToken cancellationToken) {
                if (_work.TryWithdraw()) {
                    ExcelParallelReadBudget.Release(1);
                    return null;
                }
                using (cancellationToken.Register(static state => ((CancellationTokenSource)state!).Cancel(), _cancellation)) return _work.Join();
            }

            /// <summary>Stops the work and returns its buffer.</summary>
            internal void Discard() {
                _cancellation.Cancel();
                OpenXmlPartBufferPool.Return(Finish(CancellationToken.None)?.Buffer);
            }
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
