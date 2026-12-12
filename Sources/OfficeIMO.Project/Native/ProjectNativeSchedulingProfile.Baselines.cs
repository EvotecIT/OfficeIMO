namespace OfficeIMO.Project;

internal static partial class ProjectNativeSchedulingProfile {
    // MPP14 single-span assignment baselines have two independent variable records.
    // Qualify both against their slot before adding either interval to the model.
    internal static void ReadAssignmentBaselines(ProjectDocument document, ProjectNativeTable table,
        ProjectLoadOptions options, CancellationToken token) {
        long count = document.Assignments.Sum(a => (long)a.TimephasedData.Count);
        foreach (var record in table.Records) {
            token.ThrowIfCancellationRequested();
            if (!document.AssignmentIndex.TryGetValue(record.Uid, out var assignment) ||
                assignment.Resource?.Type != ProjectResourceType.Work) continue;
            foreach (var slot in assignment.Baselines) {
                if (slot.Number is not int number || slot.Start is not DateTime start || slot.Finish is not DateTime finish ||
                    finish <= start || slot.Work is not ProjectWork work || work.Minutes <= 0 ||
                    slot.Cost is not decimal cost || cost < 0 || cost > decimal.MaxValue / 100) continue;
                uint field = number == 0 ? 0x0f400034u : 0x0f400123u + (uint)(number - 1) * 9;
                if (record.Value(field) is not ProjectNativeValue hours || record.Value(field + 1) is not ProjectNativeValue money ||
                    !MatchesBaseline(hours, money, start, finish, work.Minutes, cost)) continue;
                if (count + 2 > options.MaxTimephasedValues) throw new InvalidDataException("Project exceeds MaxTimephasedValues.");
                count += 2;
                var types = ProjectBaselineTypes.Assignment(number);
                Add(types.Work, ProjectXmlValue.Work(work));
                Add(types.Cost, ProjectXmlValue.Money(cost));

                void Add(int kind, string? value) {
                    var item = assignment.TimephasedData.Add();
                    item.Type = kind;
                    item.Uid = assignment.Uid;
                    item.Start = start;
                    item.Finish = finish;
                    item.Unit = 1;
                    item.Value = value;
                }
            }
        }
    }

    private static bool MatchesBaseline(ProjectNativeValue hours, ProjectNativeValue money, DateTime start, DateTime finish,
        decimal minutes, decimal cost) {
        if (hours.Length != 88 || hours.UInt32() != 0x00100003 || hours.UInt32(4) != 28 ||
            money.Length != 76 || money.UInt32() != 0x00040003 || money.UInt32(4) != 16) return false;
        var epoch = new DateTime(1983, 12, 31);
        const long tick = TimeSpan.TicksPerSecond * 6;
        if ((start - epoch).Ticks != hours.UInt32(44) * tick || (finish - epoch).Ticks != hours.UInt32(64) * tick ||
            hours.UInt32(44) != money.UInt32(32) || hours.UInt32(64) != money.UInt32(52) ||
            hours.UInt32(84) != 0x340a75f7 || money.UInt32(72) != 0x340a75f7) return false;
        if (hours.Int32(20) <= 0 || hours.Int32(20) != hours.Int32(56) || hours.Int32(76) != 0 ||
            hours.Double(8) != (double)minutes * 1000 || hours.Double(48) != hours.Double(8) ||
            hours.Double(68) != hours.Double(8) || money.Double(44) != money.Double(64)) return false;
        // Project's cost accumulator may differ from the scalar by one floating-point step.
        double expected = (double)(cost * 100);
        return Math.Abs(money.Double(44) - expected) <= Math.Min(0.000001, expected * 1e-14);
    }
}
