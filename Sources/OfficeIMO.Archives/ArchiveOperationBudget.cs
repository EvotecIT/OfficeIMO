namespace OfficeIMO.Archives {

    /// <summary>Thread-safe cumulative budget shared explicitly by related archive operations.
    /// Pass CreateNested() to a child container. Reservations are never refunded; this bounds cumulative work,
    /// not live retained memory. Reusing this object deliberately continues the same operation.</summary>
    public sealed class ArchiveOperationBudget {
        private readonly State _state;
        private readonly int _depth;
        /// <summary>Creates a root budget and snapshots its nonnegative limits.</summary>
        public ArchiveOperationBudget(ArchiveOperationLimits? limits = null) { _state = new State(limits ?? new ArchiveOperationLimits()); }
        private ArchiveOperationBudget(State state, int depth) { _state = state; _depth = depth; }
        /// <summary>Returns a child view sharing all counters. Child input admission enforces the depth limit.</summary>
        public ArchiveOperationBudget CreateNested() => new(_state, checked(_depth + 1));
        /// <summary>Returns a detached snapshot of the entire tree's charges.</summary>
        public ArchiveResourceUsage Usage { get { lock (_state) return new(_state.Input, _state.Entries, _state.Expanded,
            _state.Selected, _state.Work, _state.Depth); } }
        internal long RemainingInputBytes {
            get { lock (_state) return _state.InputLimit - _state.Input; }
        }
        internal long RemainingWorkBytes {
            get { lock (_state) return _state.WorkLimit - _state.Work; }
        }
        /// <summary>Whether no limit on reading is below its default and half of each is left after <paramref name="bytes"/> more.</summary>
        internal bool HasAmpleReadCapacity(long bytes) {
            lock (_state) {
                var defaults = new ArchiveOperationLimits();
                return IsAmple(_state.SelectedLimit, _state.Selected, defaults.MaxSelectedBytes)
                    && IsAmple(_state.ExpandedLimit, _state.Expanded, defaults.MaxExpandedBytes)
                    && IsAmple(_state.WorkLimit, _state.Work, defaults.MaxDecompressionWorkBytes);
            }
            bool IsAmple(long limit, long used, long usual) => limit >= usual && bytes <= limit / 2 - used;
        }
        internal long WorkLimitBytes => _state.WorkLimit;
        internal void AdmitInput(long bytes) { lock (_state) {
            Check(_depth, _state.DepthLimit, "MaxDepth");
            Add(ref _state.Input, bytes, _state.InputLimit, "MaxInputBytes");
            _state.Depth = Math.Max(_state.Depth, _depth);
        } }
        internal void AdmitEntries(long count) { lock (_state) Add(ref _state.Entries, count, _state.EntryLimit, "MaxEntryCount"); }
        internal void Select(long bytes) { lock (_state) Add(ref _state.Selected, bytes, _state.SelectedLimit, "MaxSelectedBytes"); }
        internal void ReserveRead(long selected, long expanded, long work) { lock (_state) {
            CheckRead(selected, expanded, work);
            _state.Selected += selected; _state.Expanded += expanded; _state.Work += work;
        } }
        /// <summary>Checks a read without charging it. The ratio comes last, because input that is still to come can change it.</summary>
        internal void CheckRead(long selected, long expanded, long work, bool checksRatio = true) { lock (_state) {
            Check(selected, _state.SelectedLimit - _state.Selected, "MaxSelectedBytes", _state.SelectedLimit);
            Check(expanded, _state.ExpandedLimit - _state.Expanded, "MaxExpandedBytes", _state.ExpandedLimit);
            Check(work, _state.WorkLimit - _state.Work, "MaxDecompressionWorkBytes", _state.WorkLimit);
            if (checksRatio) CheckRatio(expanded);
        } }
        internal void Decode(long expanded, long work) { lock (_state) {
            Check(expanded, _state.ExpandedLimit - _state.Expanded, "MaxExpandedBytes", _state.ExpandedLimit);
            CheckRatio(expanded);
            Check(work, _state.WorkLimit - _state.Work, "MaxDecompressionWorkBytes", _state.WorkLimit);
            _state.Expanded += expanded; _state.Work += work;
        } }
        /// <summary>Counts work that was done before a read was refused or failed, up to the limit. It never throws.</summary>
        internal void Spend(long work) { lock (_state) _state.Work += Math.Min(work, _state.WorkLimit - _state.Work); }
        /// <summary>Applies a decoded-to-input ratio limit to the whole operation. A stricter existing limit is kept.</summary>
        internal void LimitCompressionRatio(double? ratio) {
            if (ratio == null) return;
            if (double.IsNaN(ratio.Value) || ratio.Value <= 0) throw new ArgumentOutOfRangeException(nameof(ratio));
            lock (_state) _state.Ratio = _state.Ratio is { } current ? Math.Min(current, ratio.Value) : ratio.Value;
        }
        /// <summary>How many more input bytes <paramref name="expanded"/> decoded bytes need to stay within the ratio. Zero when they
        /// already do.</summary>
        internal long MissingInput(long expanded) { lock (_state) {
            if (_state.Ratio is not { } ratio) return 0;
            double total = _state.Expanded + (double)expanded, input = Math.Max(1, _state.Input);
            return total <= ratio * input ? 0 : (long)Math.Min(long.MaxValue / 2, Math.Max(1, Math.Ceiling(total / ratio - input)));
        } }
        private void CheckRatio(long expanded) {
            if (_state.Ratio is not { } ratio) return;
            double allowed = ratio * Math.Max(1, _state.Input);
            if (_state.Expanded + (double)expanded > allowed)
                throw ArchiveLimits.Exceeded("Operation.MaxCompressionRatio", (long)Math.Min(ratio, long.MaxValue));
        }
        private static void Add(ref long used, long amount, long maximum, string name) {
            Check(amount, maximum - used, name, maximum); used += amount;
        }
        private static void Check(long amount, long remaining, string name, long? maximum = null) {
            ArgumentOutOfRangeException.ThrowIfNegative(amount);
            if (amount > remaining) throw ArchiveLimits.Exceeded("Operation." + name, maximum ?? remaining);
        }
        private sealed class State {
            internal State(ArchiveOperationLimits limits) {
                if (limits.MaxCompressionRatio is { } ratio && (double.IsNaN(ratio) || ratio <= 0))
                    throw new ArgumentOutOfRangeException(nameof(ArchiveOperationLimits));
                Ratio = limits.MaxCompressionRatio;
                InputLimit = Valid(limits.MaxInputBytes); EntryLimit = Valid(limits.MaxEntryCount);
                ExpandedLimit = Valid(limits.MaxExpandedBytes); SelectedLimit = Valid(limits.MaxSelectedBytes);
                WorkLimit = Valid(limits.MaxDecompressionWorkBytes); DepthLimit = checked((int)Valid(limits.MaxDepth));
            }
            private static long Valid(long value) => value >= 0 ? value : throw new ArgumentOutOfRangeException(nameof(ArchiveOperationLimits));
            internal readonly long InputLimit, EntryLimit, ExpandedLimit, SelectedLimit, WorkLimit;
            internal readonly int DepthLimit;
            internal long Input, Entries, Expanded, Selected, Work;
            internal int Depth;
            internal double? Ratio;
        }
    }
}
