namespace OfficeIMO.Archives.Rar5;

internal sealed partial class Rar5Archive {
    /// <summary>Plans source-order reads, including the verified prefix for each selected solid continuation.</summary>
    internal ReadSelection PlanSelection(IReadOnlyList<int> ordinals, CancellationToken token) {
        var selected = new HashSet<int>();
        var required = new HashSet<int>();
        long selectedBytes = 0;
        foreach (int ordinal in ordinals) {
            token.ThrowIfCancellationRequested();
            selected.Add(ordinal);
            Member member = _members[ordinal];
            _limits.CheckEntry(member.Fields.Size);
            ArchiveLimits.Add(ref selectedBytes, member.Fields.Size, long.MaxValue, "MaxSelectedBytes");
            // The read applies the per-entry cap to its selection. Required predecessors still decode and verify under aggregate limits.
            for (Member? next = member; next != null && required.Add(next.Ordinal); next = next.SolidPrevious)
                token.ThrowIfCancellationRequested();
        }

        int[] ordered = required.ToArray();
        Array.Sort(ordered);
        var windows = new Dictionary<int, int>();
        foreach (int ordinal in ordered) {
            token.ThrowIfCancellationRequested();
            Member member = _members[ordinal];
            if (member.SolidStart is not { } starter) continue;
            long maximum = starter.Fields.Dictionary;
            if (!windows.TryGetValue(starter.Ordinal, out int capacity))
                capacity = (int)Math.Min(maximum, starter.Fields.Size);
            windows[starter.Ordinal] = capacity + (int)Math.Min(maximum - capacity, member.Fields.Size);
        }

        var steps = new ReadStep[ordered.Length];
        long expanded = 0, packed = 0, minimumWork = 0;
        for (int i = 0; i < ordered.Length; i++) {
            token.ThrowIfCancellationRequested();
            int ordinal = ordered[i];
            Member member = _members[ordinal], source = member.CopySource ?? member;
            int? historyBytes = windows.TryGetValue(ordinal, out int window) ? window : null;
            int? retainedHistory = member.SolidPrevious == null ? historyBytes : 0;
            long work = member.Kind == ArchiveEntryKind.Directory ? 0 : PayloadWork(source, retainedHistory);
            if (member.CopySource != null)
                ArchiveLimits.Add(ref work, CopyRecordWork(member), long.MaxValue, nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes));
            ArchiveLimits.Add(ref expanded, source.Fields.Size, long.MaxValue, nameof(ArchiveDecompressionOptions.MaxExpandedBytes));
            ArchiveLimits.Add(ref packed, source.PackedLength, long.MaxValue, nameof(ArchiveDecompressionOptions.MaxInputBytes));
            ArchiveLimits.Add(ref minimumWork, work, long.MaxValue, nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes));
            steps[i] = new ReadStep(ordinal, selected.Contains(ordinal), historyBytes, work);
        }
        return new ReadSelection(steps, selectedBytes, expanded, packed, minimumWork);
    }

    internal void AdmitSelection(ReadSelection plan, CancellationToken token, bool buffered = false) {
        foreach (ReadStep step in plan.Steps) {
            token.ThrowIfCancellationRequested();
            Member member = _members[step.Ordinal];
            if (member.Kind != ArchiveEntryKind.Directory) CheckReadable(member);
            if (buffered && step.Selected)
                ArchiveLimits.Check(member.Fields.Size, int.MaxValue, nameof(ArchiveDecompressionOptions.MaxEntryBytes));
        }
        ArchiveLimits.Check(plan.Expanded, _limits.Expanded - Expanded, nameof(ArchiveDecompressionOptions.MaxExpandedBytes));
        ArchiveLimits.Check(plan.MinimumWork, _limits.DecompressionWork.MaximumBytes - Work,
            nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes));
        _limits.Operation.CheckRead(plan.Selected, plan.Expanded, plan.MinimumWork);
        _limits.Operation.Select(plan.Selected);
    }

    internal void ReadSelectedPayloads(ReadSelection plan, Action<int, byte[]> consume, CancellationToken token) {
        CopySelectedPayloads(plan, (ordinal, copy) => {
            long size = _members[ordinal].Fields.Size;
            byte[] data = size == 0 ? Array.Empty<byte>() : new byte[(int)size];
            using var sink = new MemoryStream(data, writable: true);
            copy(sink);
            consume(ordinal, data);
        }, token);
    }

    /// <summary>Verifies required members in source order. A failed operation discards its decoder state.</summary>
    internal void CopySelectedPayloads(ReadSelection plan, Action<int, Action<Stream>> consume, CancellationToken token) {
        Rar5Decoder.SolidState? solidState = null;
        foreach (ReadStep step in plan.Steps) {
            token.ThrowIfCancellationRequested();
            Member member = _members[step.Ordinal];
            if (member.Kind == ArchiveEntryKind.Directory) {
                consume(step.Ordinal, static _ => { });
                continue;
            }
            Member source = AdmitPayload(member, step.MinimumWork, token);
            Rar5Decoder.SolidState? state = null;
            if (ReferenceEquals(member, source) && source.Fields.Method != 0) {
                if (source.SolidPrevious == null)
                    solidState = step.HistoryBytes is int window ? new Rar5Decoder.SolidState(window) : null;
                state = solidState;
            }
            if (step.Selected)
                consume(step.Ordinal, sink => CopyPayload(source, sink, token, state));
            else
                CopyPayload(source, Stream.Null, token, state);
        }
        token.ThrowIfCancellationRequested();
    }

    internal sealed class ReadSelection {
        internal ReadSelection(ReadStep[] steps, long selected, long expanded, long packed, long minimumWork) {
            Steps = steps;
            Selected = selected;
            Expanded = expanded;
            Packed = packed;
            MinimumWork = minimumWork;
        }

        internal ReadStep[] Steps { get; }
        internal long Selected { get; }
        internal long Expanded { get; }
        internal long Packed { get; }
        internal long MinimumWork { get; }
    }

    internal readonly struct ReadStep {
        internal ReadStep(int ordinal, bool selected, int? historyBytes, long minimumWork) {
            Ordinal = ordinal;
            Selected = selected;
            HistoryBytes = historyBytes;
            MinimumWork = minimumWork;
        }

        internal int Ordinal { get; }
        internal bool Selected { get; }
        internal int? HistoryBytes { get; }
        internal long MinimumWork { get; }
    }
}
