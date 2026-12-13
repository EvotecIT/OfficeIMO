using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project;

internal static class ProjectNativeRates {
    internal const uint TableField = 0x0f400050;
    internal const uint FirstRateField = 0x0c40003d;
    private const int Header = 16, Width = 44, Trailer = 8;
    private static readonly DateTime Epoch = new DateTime(1983, 12, 31);
    private static readonly DateTime First = Epoch.AddDays(1);
    private static readonly DateTime Last = new DateTime(2149, 12, 31, 23, 59, 6);

    internal static void Read(ProjectDocument document, ProjectResource resource, ProjectNativeRecord record,
        ProjectNativeReadBudget budget, CancellationToken token) {
        for (int index = 0; index < 5; index++) {
            if (record.Value(FirstRateField + (uint)index) is not ProjectNativeValue value) continue;
            if (resource.Type == ProjectResourceType.Work && TryReadTable(value, index, resource, budget, token)) continue;
            document.AddReadDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_RATE_TABLE_OPAQUE",
                OfficeDiagnosticSeverity.Warning, "This cost table has an unsupported layout. Its bytes remain in the native source.",
                $"/Resource[UID={resource.Uid}]/RateTable[{index}]"));
        }
    }

    private static bool TryReadTable(ProjectNativeValue value, int index, ProjectResource resource,
        ProjectNativeReadBudget budget, CancellationToken token) {
        if (!TryDecode(value, budget, token, out var rows)) return false;
        var from = First;
        foreach (var row in rows) {
            var rate = resource.Rates.Add();
            rate.Table = (ProjectCostRateTable)index;
            rate.From = from;
            rate.To = row.To;
            rate.StandardRate = row.Standard;
            rate.OvertimeRate = row.Overtime;
            rate.CostPerUse = row.Use;
            rate.StandardRateFormat = rate.OvertimeRateFormat = ProjectRateUnit.Hour;
            from = row.To;
        }
        return true;
    }

    private static bool TryDecode(ProjectNativeValue value, ProjectNativeReadBudget? budget, CancellationToken token,
        out (DateTime To, decimal Standard, decimal Overtime, decimal Use)[] rows) {
        rows = Array.Empty<(DateTime To, decimal Standard, decimal Overtime, decimal Use)>();
        if (value.Length < Header + Width + Trailer) return false;
        int count = value.UInt16();
        if (count is < 2 or > 100 || value.Length != Header + Width * count + Trailer ||
            value.UInt16(2) != 4 || value.UInt32(4) != Header || value.UInt32(8) != 0 || value.UInt32(12) != 0) return false;
        budget?.TakeVariableValues(count);
        rows = new (DateTime To, decimal Standard, decimal Overtime, decimal Use)[count];
        var from = First;
        for (int i = 0; i < count; i++) {
            token.ThrowIfCancellationRequested();
            var row = value.Slice(Header + i * Width, Width);
            uint format = i == 0 ? 2u : 65535u;
            if (row.UInt32(8) != format || row.UInt32(24) != format || row.UInt32(12) != 0 || row.UInt32(28) != 0) return false;
            var to = Epoch.AddTicks((long)row.UInt32(40) * 6 * TimeSpan.TicksPerSecond);
            if (to <= from || to > Last || (i == count - 1 ? to != Last : to.TimeOfDay != TimeSpan.Zero)) return false;
            if (!Valid(row.Double()) || !Valid(row.Double(16)) || !Valid(row.Double(32))) return false;
            try {
                rows[i] = (to, OfficeDecimalConversion.FromDouble(row.Double()), OfficeDecimalConversion.FromDouble(row.Double(16)), OfficeDecimalConversion.FromDouble(row.Double(32)) / 100m);
            } catch (OverflowException) { return false; }
            from = to;
        }
        return true;
    }

    private static bool Valid(double number) => number >= 0 && number < (double)decimal.MaxValue;

    internal static byte[]? Encode(ProjectResourceRate[] rows, ProjectNativeValue? original, CancellationToken token) {
        if (rows.Length is < 2 or > 100) return null;
        int length = Header + rows.Length * Width + Trailer;
        if (original.HasValue && !TryDecode(original.Value, null, token, out _)) return null;
        // Project's final eight bytes vary even for otherwise identical layouts.
        // Leave those bytes alone on edits. Newly created records use zero padding.
        var bytes = new byte[length];
        if (original is ProjectNativeValue source)
            source.Slice(source.Length - Trailer, Trailer).Copy().CopyTo(bytes, length - Trailer);
        using var buffer = new MemoryStream(bytes);
        using var writer = new BinaryWriter(buffer);
        writer.Write((ushort)rows.Length);
        writer.Write((ushort)4);
        writer.Write(Header);
        writer.Write(0L);
        var from = First;
        for (int i = 0; i < rows.Length; i++) {
            token.ThrowIfCancellationRequested();
            var row = rows[i];
            if (row.From != from || row.To is not DateTime to || to <= from || to > Last ||
                (i == rows.Length - 1 ? to != Last : to.TimeOfDay != TimeSpan.Zero) ||
                row.StandardRateFormat != ProjectRateUnit.Hour || row.OvertimeRateFormat != ProjectRateUnit.Hour ||
                row.StandardRate is not decimal standard || row.OvertimeRate is not decimal overtime ||
                row.CostPerUse is not decimal use || standard < 0 || overtime < 0 || use < 0) return null;
            long format = i == 0 ? 2 : 65535;
            writer.Write(Number(standard));
            writer.Write(format);
            writer.Write(Number(overtime));
            writer.Write(format);
            writer.Write(Number(use * 100m));
            writer.Write(checked((uint)((to - Epoch).Ticks / (6 * TimeSpan.TicksPerSecond))));
            from = to;
        }
        return bytes;
    }

    private static double Number(decimal value) {
        double number = (double)value;
        if (!Valid(number) || OfficeDecimalConversion.FromDouble(number) != value)
            throw new ArgumentException("Native rate precision would change this value.");
        return number;
    }
}
