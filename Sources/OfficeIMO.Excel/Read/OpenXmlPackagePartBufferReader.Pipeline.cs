#nullable enable

using System.Buffers;

namespace OfficeIMO.Excel {
    internal sealed partial class OpenXmlPackagePartBufferReader {
        // Smaller worksheets are read faster on one thread and with half the processor time. The first one read in a
        // process would also pay over ten milliseconds to compile and start the workers.
        internal const int MinimumPipelinedBytes = 1024 * 1024;

        /// <summary>Allows overlap only on a worksheet archive independent of metadata cursors.</summary>
        internal bool AllowsPipelining { get; }

        /// <summary>
        /// Inflates on the calling thread while one worker indexes published row
        /// prefixes. Both phases finish before ownership leaves this method. Package
        /// decompression/length errors retain precedence over indexing errors.
        /// </summary>
        internal bool TryReadPipelined(
            string partName, int maximumBytes, CancellationToken ct,
            Func<byte[], int, WorksheetInflationProgress, bool> consume,
            out byte[]? buffer, out int length, out bool consumed) {
            buffer = null;
            length = 0;
            consumed = false;
            if (!AllowsPipelining) return false;
            if (_disposed) throw new ObjectDisposedException(nameof(OpenXmlPackagePartBufferReader));
            ct.ThrowIfCancellationRequested();
            string normalized = NormalizePartName(partName);
            if (!_entries.TryGetValue(normalized, out var entry)
                || entry.Length < MinimumPipelinedBytes || entry.Length > maximumBytes || entry.Length > int.MaxValue
                || entry.CompressedLength >= entry.Length) return false;
            int total = checked((int)entry.Length);
            // The indexing worker counts against the process-wide read budget. When concurrent readers
            // already use it, this reader inflates and indexes on its own thread instead.
            if (ExcelParallelReadBudget.Reserve(1) == 0) return false;
            try {
                return TryReadPipelinedCore(entry, normalized, total, ct, consume, out buffer, out length, out consumed);
            } finally {
                ExcelParallelReadBudget.Release(1);
            }
        }

        private bool TryReadPipelinedCore(
            PartEntry entry, string normalized, int total, CancellationToken ct,
            Func<byte[], int, WorksheetInflationProgress, bool> consume,
            out byte[]? buffer, out int length, out bool consumed) {
            buffer = null;
            length = 0;
            consumed = false;
            using Stream input = OpenEntry(entry, ct);
            byte[] prefix = ArrayPool<byte>.Shared.Rent(256);
            byte[]? output = null;
            ExcelBackgroundWork<bool>? consumer = null;
            var progress = new WorksheetInflationProgress();
            try {
                ReadPartPrefix(input, prefix, 256, normalized, ct);
                if (!ExcelSheetReader.CanBufferUtf8WorksheetPrefix(prefix, 256)) return false;
#if NET8_0_OR_GREATER
                if (TryReadManagedPipelined(entry, total, ct, consume, out buffer, out consumed)) {
                    length = total;
                    return true;
                }
#endif
                output = OpenXmlPartBufferPool.Rent(total);
                Buffer.BlockCopy(prefix, 0, output, 0, 256);
                byte[] bytes = output;
                consumer = new ExcelBackgroundWork<bool>(() => consume(bytes, total, progress));
                ReadPartContents(input, output, total, normalized, ct, 256,
                    written => progress.PublishRows(bytes, written));
                progress.Complete(total);
                consumed = consumer.GetResult();
                ct.ThrowIfCancellationRequested();
                buffer = output;
                length = total;
                output = null;
                return true;
            } finally {
                // A failing producer must wake and join its worker before the
                // shared byte array can be cleared or returned to its pool.
                progress.Abort();
                consumer?.Join();
                if (output != null) OpenXmlPartBufferPool.Return(output);
                ArrayPool<byte>.Shared.Return(prefix, clearArray: true);
            }
        }
    }

}
