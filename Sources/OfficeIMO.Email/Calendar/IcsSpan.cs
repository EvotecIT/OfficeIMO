namespace OfficeIMO.Email;

/// <summary>A length in calendar days, which follow the local clock, plus exact time.</summary>
internal readonly struct IcsSpan {
    internal IcsSpan(int days, long exactTicks) {
        Days = days;
        ExactTicks = exactTicks;
    }

    internal int Days { get; }
    internal long ExactTicks { get; }
    internal long LongestTicks => Math.Min(DateTime.MaxValue.Ticks,
        Math.Min(Days, 3652059L) * TimeSpan.TicksPerDay + Math.Min(ExactTicks, DateTime.MaxValue.Ticks));

    /// <summary>Reads a DURATION. Weeks and days follow the calendar, hours and smaller units are exact (RFC 5545 section 3.3.6).</summary>
    internal static bool TryRead(string text, out IcsSpan span) {
        span = default;
        string value = text.Trim();
        if (!IcsDocument.ValidateDuration(value, allowNegative: false, requireNonZero: false)) return false;
        int time = value.IndexOf('T');
        string days = time < 0 ? value : value.Substring(0, time);
        TimeSpan? nominal = days.EndsWith("P", StringComparison.Ordinal) ? TimeSpan.Zero : IcsDurationCodec.Parse(days);
        TimeSpan? exact = time < 0 ? TimeSpan.Zero : IcsDurationCodec.Parse("P" + value.Substring(time));
        if (!nominal.HasValue || !exact.HasValue) return false;
        span = new IcsSpan(nominal.Value.Days, exact.Value.Ticks);
        return true;
    }

    internal long GetEnd(IcsClock clock, DateTime startLocal, long startTicks) {
        long earliest = startTicks;
        if (Days != 0)
            startTicks = clock.Resolve(new DateTime(IcsClock.Clamp(
                AddBounded(startLocal.Ticks, Days * TimeSpan.TicksPerDay)))).UtcTicks;
        // A zone that skips a whole day must not end an occurrence before it starts.
        return Math.Max(earliest, IcsClock.Clamp(AddBounded(startTicks, ExactTicks)));
    }

    private static long AddBounded(long ticks, long added) =>
        added > 0 && ticks > long.MaxValue - added ? long.MaxValue : ticks + added;
}
