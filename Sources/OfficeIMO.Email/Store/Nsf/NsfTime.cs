namespace OfficeIMO.Email.Store;

/// <summary>A stored point in time with the time zone in which it was entered, or a date without a time.</summary>
internal readonly struct NsfTime {
    private const uint ObservesDaylightTime = 0x80000000;
    private const uint IsEastOfGreenwich = 0x40000000;

    private readonly uint _zone;

    private NsfTime(DateTime utc, bool hasTime, uint zone) {
        Utc = utc;
        HasTime = hasTime;
        _zone = zone;
    }

    /// <summary>The point in time, or midnight of a date without a time.</summary>
    internal DateTime Utc { get; }
    internal bool HasTime { get; }

    internal static NsfTime? Read(byte[] bytes, int offset, out bool isDamaged) =>
        NsfText.DecodeTime(bytes, offset, out isDamaged) is { } value
            ? new NsfTime(value.UtcDateTime, EmailBinary.ReadUInt32(bytes, offset) != uint.MaxValue, EmailBinary.ReadUInt32(bytes, offset + 4))
            : null;

    /// <summary>The time that is this much later, in the same time zone.</summary>
    internal NsfTime Add(TimeSpan length) => new NsfTime(new DateTime(IcsClock.Clamp(Utc.Ticks + length.Ticks), Utc.Kind), HasTime, _zone);

    private TimeSpan StandardOffset {
        get {
            int minutes = (int)(_zone >> 24 & 0x0F) * 60 + (int)(_zone >> 28 & 3) * 15;
            return TimeSpan.FromMinutes((_zone & IsEastOfGreenwich) != 0 ? minutes : -minutes);
        }
    }

    /// <summary>
    /// Gets the time on the clock of the entry, or without one on the clock of the stored time zone. That one only says that
    /// it has daylight saving time, not when, so the time can be an hour too early.
    /// </summary>
    internal DateTime ToLocal(IcsClock? clock) => !HasTime ? Utc
        : clock != null ? clock.ToLocal(Utc.Ticks) : new DateTime(IcsClock.Clamp(Utc.Ticks + StandardOffset.Ticks));

    /// <summary>Gets the date in the time zone of the entry, or null when it is not certain.</summary>
    internal DateTime? ToDate(IcsClock? clock) {
        DateTime local = ToLocal(clock);
        return IsUncertain(clock) && local.Hour == 23 ? null : local.Date;
    }

    /// <summary>Gets the date of an entry without times. Such a day starts at midnight, so 23:00 is a midnight in daylight saving time.</summary>
    internal DateTime ToDay(IcsClock? clock) {
        DateTime local = ToLocal(clock);
        return IsHourTooEarly(clock, local) ? local.Date.AddDays(1) : local.Date;
    }

    /// <summary>True for midnight in the time zone of the entry, or in the stored one with or without daylight saving time.</summary>
    internal bool IsMidnight(IcsClock? clock) => HasTime && ToLocal(clock) is var local && (local.TimeOfDay == TimeSpan.Zero || IsHourTooEarly(clock, local));

    /// <summary>
    /// True for a value whose time says nothing: it has none, or it is one that Notes stores for a day, which is midnight, 4:00 or
    /// 20:00, or 23:59 for the end of a holiday.
    /// </summary>
    internal bool HasOnlyDay(IcsClock? clock) {
        if (!HasTime || IsMidnight(clock)) return true;
        TimeSpan time = ToLocal(clock).TimeOfDay;
        if (IsUncertain(clock) && !IsTimeOfDay(time)) time += TimeSpan.FromHours(1);
        return IsTimeOfDay(time);

        static bool IsTimeOfDay(TimeSpan time) => time.Ticks % TimeSpan.TicksPerMinute == 0 &&
            (int)time.TotalMinutes is 4 * 60 or 20 * 60 or 23 * 60 + 59;
    }

    private bool IsHourTooEarly(IcsClock? clock, DateTime local) => IsUncertain(clock) && local.TimeOfDay == TimeSpan.FromHours(23);

    private bool IsUncertain(IcsClock? clock) => HasTime && clock == null && (_zone & ObservesDaylightTime) != 0;
}
