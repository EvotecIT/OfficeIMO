namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class RarLegacyArchive {
    /// <summary>Plans the requested output and the necessary LZ prefixes, without allocating payload buffers or charging quotas.</summary>
    internal ReadSelection PlanSelection(IReadOnlyList<int> ordinals, CancellationToken token) {
        var selected = new HashSet<int>();
        var required = new HashSet<int>();
        long selectedBytes = 0;
        foreach (int ordinal in ordinals) {
            token.ThrowIfCancellationRequested();
            if ((uint)ordinal >= (uint)_members.Count) throw new ArgumentOutOfRangeException(nameof(ordinals));
            if (!selected.Add(ordinal)) throw new ArgumentException("A legacy RAR source ordinal is repeated.", nameof(ordinals));
            Member member = _members[ordinal];
            _limits.CheckEntry(member.Length);
            ArchiveLimits.Add(ref selectedBytes, member.Length, long.MaxValue, "MaxSelectedBytes");
            for (int previous = ordinal; previous >= 0 && required.Add(previous); previous = _members[previous].SolidPreviousOrdinal)
                token.ThrowIfCancellationRequested();
        }

        int[] ordered = required.ToArray();
        Array.Sort(ordered);
        long expanded = 0, packed = 0, minimumWork = ordered.Length == 0 ? 0 : PendingFooterWork;
        var history = new Dictionary<int, long>();
        var plannedKeys = new HashSet<string>(StringComparer.Ordinal);
        var steps = new ReadStep[ordered.Length];
        for (int i = 0; i < ordered.Length; i++) {
            token.ThrowIfCancellationRequested();
            int ordinal = ordered[i];
            Member member = _members[ordinal];
            ArchiveLimits.Add(ref expanded, member.Length, long.MaxValue, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            ArchiveLimits.Add(ref packed, member.PackedLength, long.MaxValue, nameof(ArchiveExtractionOptions.MaxInputBytes));
            ArchiveLimits.Add(ref minimumWork, member.ReadWork + KeyWork(ordinal, plannedKeys), long.MaxValue, nameof(ArchiveExtractionOptions.MaxDecompressionWorkBytes));
            if (member.SolidGroupOrdinal >= 0) {
                history.TryGetValue(member.SolidGroupOrdinal, out long total);
                ArchiveLimits.Add(ref total, member.Length, long.MaxValue, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
                history[member.SolidGroupOrdinal] = total;
            }
            steps[i] = new ReadStep(ordinal, selected.Contains(ordinal));
        }
        return new ReadSelection(steps, history, selectedBytes, expanded, packed, minimumWork);
    }

    internal Dictionary<int, byte[]> ReadSelectedPayloads(ReadSelection plan, CancellationToken token) {
        var payloads = new Dictionary<int, byte[]>();
        ReadSelectedPayloads(plan, payloads.Add, token);
        return payloads;
    }

    internal void ReadSelectedPayloads(ReadSelection plan, Action<int, byte[]> consume, CancellationToken token) {
        foreach (ReadStep step in plan.Steps) {
            token.ThrowIfCancellationRequested();
            if (step.Selected) ArchiveLimits.Check(_members[step.Ordinal].Length, int.MaxValue, nameof(ArchiveDecompressionOptions.MaxEntryBytes));
        }
        CopySelectedPayloads(plan, (ordinal, copy) => {
            var bytes = new byte[(int)_members[ordinal].Length];
            using var output = new MemoryStream(bytes, writable: true);
            copy(output);
            consume(ordinal, bytes);
        }, token);
    }

    /// <summary>Verifies reads in physical order. The selected writer invokes the copy synchronously into a private destination.</summary>
    internal void CopySelectedPayloads(ReadSelection plan, Action<int, Action<Stream>> writeSelected, CancellationToken token,
        bool skipUnsupportedProfiles = false) {
        token.ThrowIfCancellationRequested();
        if (plan.Steps.Length == 0) return;
        foreach (ReadStep step in plan.Steps) {
            token.ThrowIfCancellationRequested();
            EnsureReadable(_members[step.Ordinal]);
        }
        RejectInvalidFooter();
        ArchiveLimits.Check(plan.Expanded, _limits.Expanded - Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
        ArchiveLimits.Check(plan.MinimumWork, _limits.DecompressionWork.MaxBytes - Work,
            nameof(ArchiveExtractionOptions.MaxDecompressionWorkBytes));
        _limits.Operation.CheckRead(plan.Selected, plan.Expanded, plan.MinimumWork);
        EnsureFooterChecks(token);

        int activeGroup = -1, failedGroup = -1;
        Rar29Decoder.SolidState? state = null;
        foreach (ReadStep step in plan.Steps) {
            token.ThrowIfCancellationRequested();
            int group = ReadGroup(step.Ordinal);
            if (group == failedGroup) continue;
            Member member = _members[step.Ordinal];
            Rar29Decoder.SolidState? stepState = null;
            if (member.SolidGroupOrdinal >= 0) {
                if (activeGroup != group) {
                    activeGroup = group;
                    state = new Rar29Decoder.SolidState(_members[group].Identity.DictionaryBytes, plan.History[group], _budget.MaximumWindow);
                }
                stepState = state;
            }
            _budget.Charge(member.Length, member.ReadWork, selected: step.Selected ? member.Length : null);
            try {
                if (step.Selected) writeSelected(step.Ordinal, Copy);
                else Copy(Stream.Null);
            } catch (Rar29Decoder.UnsupportedProfileException error) when (error.KeepsHistory && (skipUnsupportedProfiles || !step.Selected)) {
                // Later members copy raw bytes, so an unsupported filter ends only its own member. Their checksums cover what they copy.
            } catch (Rar29Decoder.UnsupportedProfileException) when (skipUnsupportedProfiles) {
                failedGroup = group;
                if (activeGroup == group) state = null;
            } catch (Rar29Decoder.UnsupportedProfileException error) when (!step.Selected) {
                int next = plan.Steps.First(later => later.Selected && later.Ordinal > step.Ordinal && ReadGroup(later.Ordinal) == group).Ordinal;
                throw new Rar29Decoder.UnsupportedProfileException(SolidDependency(_members[next], member, error.Message));
            }

            void Copy(Stream output) {
                if (stepState == null) Transfer(member, output, token);
                else CopySolidVersion29Member(member, stepState, output, token);
            }
        }
        token.ThrowIfCancellationRequested();
    }

    internal sealed class ReadSelection(ReadStep[] steps, IReadOnlyDictionary<int, long> history, long selected, long expanded,
        long packed, long minimumWork) {
        internal ReadStep[] Steps { get; } = steps;
        /// <summary>The decoded bytes of each group that the selection needs.</summary>
        internal IReadOnlyDictionary<int, long> History { get; } = history;
        internal long Selected { get; } = selected;
        internal long Expanded { get; } = expanded;
        internal long Packed { get; } = packed;
        internal long MinimumWork { get; } = minimumWork;
    }

    internal readonly record struct ReadStep(int Ordinal, bool Selected);
}
