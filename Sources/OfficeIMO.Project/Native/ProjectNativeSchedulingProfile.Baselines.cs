namespace OfficeIMO.Project;

internal static partial class ProjectNativeSchedulingProfile {
    private static readonly DateTime BaselineEpoch = new DateTime(1983, 12, 31);
    private const long BaselineTick = TimeSpan.TicksPerSecond * 6;

    internal static (uint Field, ProjectTimephasedType Work, ProjectTimephasedType Cost) BaselineFields(ProjectEntity owner, int number) {
        (ProjectTimephasedType Work, ProjectTimephasedType Cost) types;
        uint field;
        if (owner is ProjectTask) {
            types = ProjectBaselineTypes.Task(number);
            field = number == 0 ? 0x0b4000adu : ProjectNativeCodec.TaskBaselineFields(number, ProjectNativeProfile.Mpp14).Start + 9;
        } else if (owner is ProjectResource) {
            types = ProjectBaselineTypes.Resource(number);
            field = number == 0 ? 0x0c400044u : 0x0c40015eu + (uint)(number - 1) * 10;
        } else {
            types = ProjectBaselineTypes.Assignment(number);
            field = number == 0 ? 0x0f400034u : 0x0f400123u + (uint)(number - 1) * 9;
        }
        return (field, types.Work, types.Cost);
    }

    // A summary may start with unassigned tasks before its first work interval.
    internal static bool MatchesBaselineDates(ProjectEntity owner, ProjectBaseline slot, DateTime start, DateTime finish) =>
        owner is ProjectResource || (owner is ProjectTask { IsSummary: true }
            ? slot.Start <= start && slot.Finish >= finish
            : slot.Start == start && slot.Finish == finish);

    // MPP12 and MPP14 single-span baselines have two independent variable records.
    // Qualify both against their slot before adding either interval to the model.
    internal static void ReadBaselineCurves(ProjectDocument document, ProjectNativeTable tasks, ProjectNativeTable resources,
        ProjectNativeTable assignments, ProjectLoadOptions options, CancellationToken token) {
        long count = document.Assignments.Sum(a => (long)a.TimephasedData.Count);
        foreach (var record in assignments.Records) {
            token.ThrowIfCancellationRequested();
            if (document.AssignmentIndex.TryGetValue(record.Uid, out var item) && item.Resource?.Type == ProjectResourceType.Work)
                Read(record, item, item.Baselines, item.TimephasedData);
        }
        foreach (var record in tasks.Records) {
            token.ThrowIfCancellationRequested();
            if (document.TaskIndex.TryGetValue(record.Uid, out var item))
                Read(record, item, item.Baselines, item.TimephasedData);
        }
        foreach (var record in resources.Records) {
            token.ThrowIfCancellationRequested();
            if (document.ResourceIndex.TryGetValue(record.Uid, out var item) && item.Type == ProjectResourceType.Work)
                Read(record, item, item.Baselines, item.TimephasedData);
        }

        void Read(ProjectNativeRecord record, ProjectEntity owner, ProjectCollection<ProjectBaseline> slots,
            ProjectCollection<ProjectTimephasedValue> values) {
            foreach (var slot in slots) {
                if (slot.Number is not int number || number < 0 || number > 10 || document.BaselineSavedAt[number] == null ||
                    slot.Work is not ProjectWork work || work.Minutes <= 0 ||
                    slot.Cost is not decimal cost || cost < 0 || cost > decimal.MaxValue / 100) continue;
                var types = BaselineFields(owner, number);
                if (record.Value(types.Field) is not ProjectNativeValue hours || hours.Length != 88 ||
                    record.Value(types.Field + 1) is not ProjectNativeValue money) continue;
                DateTime start = BaselineEpoch.AddTicks(hours.UInt32(44) * BaselineTick);
                DateTime finish = BaselineEpoch.AddTicks(hours.UInt32(64) * BaselineTick);
                if (finish <= start || !MatchesBaselineDates(owner, slot, start, finish) ||
                    !MatchesBaseline(hours, money, work.Minutes, cost, owner, slot)) continue;
                if (work.Minutes > long.MaxValue / (decimal)TimeSpan.TicksPerMinute) continue;
                if (count + 2 > options.MaxTimephasedValues) throw new OfficeLimitExceededException(OfficeLimitOwners.Project, "MaxTimephasedValues", options.MaxTimephasedValues, message: "Project exceeds MaxTimephasedValues.");
                count += 2;
                Add(types.Work, ProjectXmlValue.Work(work));
                Add(types.Cost, ProjectXmlValue.Money(cost));

                void Add(ProjectTimephasedType kind, string? value) {
                    var item = values.Add();
                    item.Type = kind;
                    item.Uid = owner.Uid;
                    item.Start = start;
                    item.Finish = finish;
                    item.Unit = ProjectTimephasedUnit.Hour;
                    item.Value = value;
                }
            }
        }
    }

    internal static bool MatchesBaseline(ProjectNativeValue hours, ProjectNativeValue money,
        decimal minutes, decimal cost, ProjectEntity owner, ProjectBaseline slot) {
        // Project can prefix a summary cost series with the zero-cost span of an unassigned child.
        int prefix = 0;
        if (money.Length == 116 && owner is ProjectTask { IsSummary: true } && slot.Start is DateTime first &&
            (first - BaselineEpoch).Ticks == money.UInt32(32) * BaselineTick &&
            money.UInt32(32) < money.UInt32(52) && money.UInt32(52) <= hours.UInt32(44) &&
            money.Double(44) == 0 && money.Double(64) == 0) prefix = 40;
        if (hours.Length != 88 || hours.UInt32() != 0x00100003 || hours.UInt32(4) != 28 ||
            money.Length != 76 + prefix || money.UInt32() != (prefix == 0 ? 0x00040003u : 0x00040005u) || money.UInt32(4) != 16) return false;
        if (hours.UInt32(44) != money.UInt32(32 + prefix) || hours.UInt32(64) != money.UInt32(52 + prefix) ||
            hours.UInt32(84) != 0x340a75f7 || money.UInt32(72 + prefix) != 0x340a75f7) return false;
        if (hours.Int32(20) <= 0 || hours.Int32(20) != hours.Int32(56) || hours.Int32(76) != 0 ||
            minutes > decimal.MaxValue / 1000 || hours.Double(8) != (double)(minutes * 1000m) || hours.Double(48) != hours.Double(8) ||
            hours.Double(68) != hours.Double(8) || money.Double(44 + prefix) != money.Double(64 + prefix)) return false;
        // Project's cost accumulator may differ from the scalar by one floating-point step.
        double expected = (double)(cost * 100);
        double actual = money.Double(44 + prefix);
        return Math.Abs(actual - expected) <= Math.Min(0.000001, expected * 1e-14) ||
            expected > 0 && actual > 0 && Math.Abs(BitConverter.DoubleToInt64Bits(actual) - BitConverter.DoubleToInt64Bits(expected)) == 1;
    }
}
