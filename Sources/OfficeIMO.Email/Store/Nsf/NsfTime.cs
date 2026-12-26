namespace OfficeIMO.Email.Store;

/// <summary>A stored point in time with the time zone in which it was entered, or a date without a time.</summary>
internal readonly struct NsfTime {
    private const uint ObservesDaylightTime = 0x80000000;
    private const uint IsEastOfGreenwich = 0x40000000;

    private readonly TimeSpan _standardOffset;
    private readonly bool _observesDaylightTime;

    private NsfTime(DateTime utc, bool hasTime, uint zone) {
        Utc = utc;
        HasTime = hasTime;
        int minutes = (int)(zone >> 24 & 0x0F) * 60 + (int)(zone >> 28 & 3) * 15;
        _standardOffset = TimeSpan.FromMinutes((zone & IsEastOfGreenwich) != 0 ? minutes : -minutes);
        _observesDaylightTime = (zone & ObservesDaylightTime) != 0;
    }

    /// <summary>The point in time, or midnight of a date without a time.</summary>
    internal DateTime Utc { get; }
    internal bool HasTime { get; }

    internal static NsfTime? Read(byte[] bytes, int offset, out bool isDamaged) =>
        NsfText.DecodeTime(bytes, offset, out isDamaged) is { } value
            ? new NsfTime(value.UtcDateTime, NsfSource.UInt32(bytes, offset) != uint.MaxValue, NsfSource.UInt32(bytes, offset + 4))
            : null;

    /// <summary>
    /// Gets the time on the clock of the entry, or without one on the clock of the stored time zone. That one only says that
    /// it has daylight saving time, not when, so the time can be an hour too early.
    /// </summary>
    internal DateTime ToLocal(IcsClock? clock) => !HasTime ? Utc
        : clock != null ? clock.ToLocal(Utc.Ticks) : new DateTime(IcsClock.Clamp(Utc.Ticks + _standardOffset.Ticks));

    /// <summary>Gets the date in the time zone of the entry, or null when it is not certain.</summary>
    internal DateTime? ToDate(IcsClock? clock) {
        DateTime local = ToLocal(clock);
        return HasTime && clock == null && _observesDaylightTime && local.Hour == 23 ? null : local.Date;
    }
}
