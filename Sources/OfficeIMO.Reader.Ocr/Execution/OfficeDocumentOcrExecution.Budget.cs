using System.Diagnostics;
using OfficeIMO.Ocr;

namespace OfficeIMO.Reader;

public static partial class OfficeDocumentOcrExecutionExtensions {
    // One budget belongs to one public operation, never to an individual attachment.
    private sealed class ExecutionBudget {
        private readonly Stopwatch _elapsed = Stopwatch.StartNew();
        private readonly ExecutionOptionsSnapshot _options;
        private int _deadlineExpired;
        private int _timeoutsInARow;

        /// <summary>An engine that stops answering is given up after this many calls, so a long scan does not wait for every page.</summary>
        internal const int MaxTimeoutsInARow = 3;

        internal ExecutionBudget(ExecutionOptionsSnapshot options) {
            _options = options;
            RemainingCharacters = options.MaxTotalRecognizedCharacters;
            RemainingSpans = options.MaxTotalSpans;
            RemainingSpanCharacters = options.MaxTotalSpanCharacters;
        }

        internal int SelectedCandidates { get; set; }
        internal long ReservedInputBytes { get; set; }
        private readonly object _inputLock = new();

        /// <summary>Takes bytes for a changed picture or a second call. Calls can run side by side.</summary>
        internal bool TryReserveInputBytes(long bytes) {
            lock (_inputLock) {
                if (bytes > _options.MaxTotalInputBytes - ReservedInputBytes) return false;
                ReservedInputBytes += bytes;
                return true;
            }
        }

        internal int RemainingCharacters { get; private set; }
        internal int RemainingSpans { get; private set; }
        internal int RemainingSpanCharacters { get; private set; }
        internal TimeSpan RemainingTime => Volatile.Read(ref _deadlineExpired) != 0 ? TimeSpan.Zero : _options.TotalTimeout - _elapsed.Elapsed;
        internal void MarkDeadlineExpired() => Interlocked.Exchange(ref _deadlineExpired, 1);
        internal bool EngineStoppedAnswering => Volatile.Read(ref _timeoutsInARow) >= MaxTimeoutsInARow;
        internal void MarkTimeout() => Interlocked.Increment(ref _timeoutsInARow);
        internal void MarkAnswered() => Interlocked.Exchange(ref _timeoutsInARow, 0);
        internal bool CanRecognize => RemainingCharacters > 0 && RemainingTime > TimeSpan.Zero && !EngineStoppedAnswering;

        internal void Consume(OcrResult result) {
            RemainingCharacters -= result.Text.Length;
            RemainingSpans -= result.Spans.Count;
            foreach (OcrTextSpan span in result.Spans) {
                RemainingSpanCharacters -= span.Text.Length + (span.Language?.Length ?? 0)
                    + (span.BlockId?.Length ?? 0) + (span.ParagraphId?.Length ?? 0) + (span.LineId?.Length ?? 0);
            }
        }
    }
}
