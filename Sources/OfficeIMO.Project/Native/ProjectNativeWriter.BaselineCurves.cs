namespace OfficeIMO.Project;

internal sealed partial class ProjectNativeWriter {
    private ILookup<int, ProjectAssignment>? _baselineAssignments;
    private readonly SortedSet<int> _writtenBaselineSlots = new();

    // Patch only the two accumulators in a source pair already exposed by the reader.
    // Other interval edits remain unhandled and are rejected by the native save assessment.
    private void EditBaselineCosts(IProjectNativeTableEditor editor, ProjectEntity owner, string path,
        ProjectCollection<ProjectBaseline> slots, ProjectCollection<ProjectTimephasedValue> values) {
        if (_new || !_profile.HasExtendedRecords || editor is not ProjectNativeTableEditor table ||
            !ChangedTree(path + "/Timephased") || Changed(path + "/Timephased/Count") || slots.Count > 11) return;
        for (int i = 0; i < slots.Count; i++) {
            var slot = slots[i];
            string key = path + "/Baseline[" + i + "]";
            if (slot.Number is not int number || (uint)number > 10 || Changed(key + "/Number") ||
                !Changed(key + "/Cost") || !_original.TryGetValue(key + "/Cost", out var previous) ||
                previous is not decimal oldCost || slot.Cost is not decimal amount ||
                amount < 0 || amount > decimal.MaxValue / 100 || slot.Work is not ProjectWork work) continue;
            var ids = ProjectNativeSchedulingProfile.BaselineFields(owner, number);
            if (table.SourceValue(owner.Uid, ids.Field) is not ProjectNativeValue hours || hours.Length != 88 ||
                table.SourceValue(owner.Uid, ids.Field + 1) is not ProjectNativeValue money ||
                !ProjectNativeSchedulingProfile.MatchesBaseline(hours, money, work.Minutes, oldCost, owner, slot)) continue;
            for (int j = 0; j < values.Count; j++) {
                _token.ThrowIfCancellationRequested();
                var item = values[j];
                if (item.Type != ids.Cost) continue;
                string row = path + "/Timephased[" + j + "]";
                if (item.Start is not DateTime start || item.Finish is not DateTime finish ||
                    !ProjectNativeSchedulingProfile.MatchesBaselineDates(owner, slot, start, finish) ||
                    !Changed(row + "/Value") || Changed(row + "/Type") || Changed(row + "/Start") ||
                    Changed(row + "/Finish") || Changed(row + "/Uid") || Changed(row + "/Unit") ||
                    !decimal.TryParse(item.Value, System.Globalization.NumberStyles.AllowDecimalPoint | System.Globalization.NumberStyles.AllowLeadingSign | System.Globalization.NumberStyles.AllowLeadingWhite | System.Globalization.NumberStyles.AllowTrailingWhite,
                        System.Globalization.CultureInfo.InvariantCulture, out decimal value) || value != amount * 100) continue;
                double cents = (double)(amount * 100);
                if (cents >= (double)decimal.MaxValue || (decimal)cents != amount * 100) continue;
                byte[] data = money.Copy();
                byte[] encoded = BitConverter.GetBytes(cents);
                Buffer.BlockCopy(encoded, 0, data, data.Length - 32, 8);
                Buffer.BlockCopy(encoded, 0, data, data.Length - 12, 8);
                table.Set(owner.Uid, ids.Field + 1, data);
                Handle(row + "/Value");
                break;
            }
        }
    }

    // All non-current intervals must be accounted for before the caller can handle the tree.
    private bool WriteBaselineCurves(IProjectNativeTableEditor editor, ProjectEntity owner,
        ProjectCollection<ProjectBaseline> slots, ProjectCollection<ProjectTimephasedValue> values) {
        if (values.Count == 0) return true;
        int represented = 0;
        if (owner is ProjectAssignment) {
            foreach (var item in values) {
                _token.ThrowIfCancellationRequested();
                if (item.Type is ProjectTimephasedType.AssignmentRemainingWork or ProjectTimephasedType.AssignmentActualWork) represented++;
            }
            if (represented == values.Count) return true;
        }
        var byType = values.ToLookup(item => { _token.ThrowIfCancellationRequested(); return item.Type; });
        ProjectCalendar[]? calendars = null;
        if (owner is ProjectTask task && (task.Calendar ?? _document.Calendar) is ProjectCalendar calendar) {
            _baselineAssignments ??= _document.Assignments.Where(a => a.Task != null).ToLookup(a => a.Task!.Uid);
            calendars = _document.EarnedValueCalendars(task, _baselineAssignments[task.Uid], calendar);
        }
        var records = new List<(int Number, uint Id, byte[] Work, byte[] Cost)>();
        foreach (var slot in slots) {
            _token.ThrowIfCancellationRequested();
            if (slot.Number is not int number || number < 0 || number > 10) return false;
            var ids = ProjectNativeSchedulingProfile.BaselineFields(owner, number);
            var hours = byType[ids.Work].ToArray();
            var costs = byType[ids.Cost].ToArray();
            if (hours.Length == 0 && costs.Length == 0) continue;
            if (_document.BaselineSavedAt[number] == null || hours.Length == 0 || hours.Length != costs.Length || !editor.HasField(ids.Field) || !editor.HasField(ids.Field + 1) ||
                !ProjectNativeSchedulingProfile.TryEncodeBaseline(owner, slot, hours, costs, calendars, _token, out var work, out var cost))
                return false;
            records.Add((number, ids.Field, work, cost));
            represented += hours.Length + costs.Length;
        }
        if (represented != values.Count) return false;
        foreach (var record in records) {
            _writtenBaselineSlots.Add(record.Number);
            editor.Set(owner.Uid, record.Id, record.Work);
            editor.Set(owner.Uid, record.Id + 1, record.Cost);
        }
        return true;
    }
}

internal static partial class ProjectNativeSchedulingProfile {
    internal static bool TryEncodeBaseline(ProjectEntity owner, ProjectBaseline slot, ProjectTimephasedValue[] hours,
        ProjectTimephasedValue[] costs, ProjectCalendar[]? calendars, CancellationToken token, out byte[] work, out byte[] money) {
        work = money = Array.Empty<byte>();
        if (slot.Work is not ProjectWork total || total.Minutes <= 0 || slot.Cost is not decimal amount || amount < 0 ||
            hours[0].Start is not DateTime start || hours[hours.Length - 1].Finish is not DateTime finish ||
            finish <= start || (finish.Date - start.Date).Days >= 366 || start < BaselineEpoch ||
            !MatchesBaselineDates(owner, slot, start, finish)) return false;
        ProjectCalendar? calendar = owner.Document.Calendar;
        if (calendar == null || owner is ProjectTask task && task.Calendar != null && task.Calendar != calendar ||
            owner is ProjectResource res && res.Type != ProjectResourceType.Work ||
            owner is ProjectAssignment a && (a.Resource?.Type != ProjectResourceType.Work || a.Task?.Calendar != null && a.Task.Calendar != calendar))
            return false;
        try {
            var math = new ProjectCalendarMath(calendars ?? new[] { calendar }, 367, token);
            decimal span = math.Between(start, finish);
            if (slot.Duration?.IsElapsed == true && span != (finish - start).Ticks / (decimal)TimeSpan.TicksPerMinute) return false;
            if (span <= 0 || !(total.Minutes == span || total.Minutes * 2 == span) ||
                (start - BaselineEpoch).Ticks % BaselineTick != 0 || (finish - BaselineEpoch).Ticks % BaselineTick != 0 ||
                span * 10 != decimal.Truncate(span * 10) || (decimal)(double)(amount * 100) != amount * 100) return false;
            var cursor = start;
            for (int i = 0; i < hours.Length; i++) {
                token.ThrowIfCancellationRequested();
                var h = hours[i];
                var c = costs[i];
                if (h.Uid != owner.Uid || c.Uid != owner.Uid || h.Unit != ProjectTimephasedUnit.Hour || c.Unit != ProjectTimephasedUnit.Hour ||
                    h.Start is not DateTime from || h.Finish is not DateTime to || to <= from || from < cursor ||
                    from != c.Start || to != c.Finish || h.Value == null || c.Value == null ||
                    math.Snap(cursor, true) != from || math.Snap(to, false) != to) return false;
                decimal duration = math.Between(from, to);
                if (duration <= 0 || ProjectXmlValue.ParseWork(h.Value).Minutes * span != total.Minutes * duration ||
                    ProjectXmlValue.ParseMoney(c.Value) * span != amount * duration) return false;
                cursor = to;
            }
            uint first = checked((uint)((start - BaselineEpoch).Ticks / BaselineTick));
            uint last = checked((uint)((finish - BaselineEpoch).Ticks / BaselineTick));
            int durationTicks = checked((int)(span * 10));
            double minutes = (double)(total.Minutes * 1000m), cents = (double)(amount * 100);
            using var w = new MemoryStream(88);
            using var m = new MemoryStream(76);
            using var ww = new BinaryWriter(w);
            using var mw = new BinaryWriter(m);
            const ulong empty = 0xbeb0c6f7a0b5ed8d;
            const uint end = 0x340a75f7;
            ww.Write(0x00100003); ww.Write(28); ww.Write(minutes); ww.Write(0); ww.Write(durationTicks); ww.Write(0);
            ww.Write(empty); ww.Write(0); ww.Write(1);
            ww.Write(first); ww.Write(minutes); ww.Write(durationTicks); ww.Write(0);
            ww.Write(last); ww.Write(minutes); ww.Write(0); ww.Write(1); ww.Write(end);
            mw.Write(0x00040003); mw.Write(16); mw.Write(0L); mw.Write(1L); mw.Write(empty);
            mw.Write(first); mw.Write(0L); mw.Write(cents);
            mw.Write(last); mw.Write(1L); mw.Write(cents); mw.Write(end);
            work = w.ToArray();
            money = m.ToArray();
            return true;
        } catch (Exception ex) when (ex is InvalidDataException or FormatException or InvalidOperationException or OverflowException) {
            return false;
        }
    }
}
