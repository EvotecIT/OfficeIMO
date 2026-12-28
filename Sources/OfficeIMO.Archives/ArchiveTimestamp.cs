using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Timestamp helpers for reproducible archives.</summary>
public static class ArchiveTimestamp {
    private static readonly DateTime DosEpoch = new(1980, 1, 1, 0, 0, 0, DateTimeKind.Utc);
    private static readonly DateTime DosLatest = new(2107, 12, 31, 23, 59, 58, DateTimeKind.Utc);

    /// <summary>The environment variable defined by the reproducible-builds specification.</summary>
    internal const string SourceDateEpochVariable = "SOURCE_DATE_EPOCH";

    /// <summary>Reads SOURCE_DATE_EPOCH as a UTC time, or returns null when the variable is unset or empty.
    /// Assign the result to <see cref="ArchiveWriterOptions.Timestamp"/>, optionally with
    /// <see cref="ArchiveWriterOptions.ClampToTimestamp"/> to only cap newer times.</summary>
    /// <exception cref="FormatException">The variable is set but is not a non-negative decimal count of seconds.</exception>
    public static DateTimeOffset? FromSourceDateEpoch() => ParseSourceDateEpoch(Environment.GetEnvironmentVariable(SourceDateEpochVariable));

    private const ushort ExtendedTimestampId = OfficeZipUnicodeExtraFields.ExtendedTimestampId;
    private const ushort NtfsId = OfficeZipUnicodeExtraFields.NtfsId;

    /// <summary>The size of the extended timestamp field <see cref="WriteExtended"/> writes.</summary>
    internal const int ExtendedSize = 9;

    /// <summary>Reads a ZIP member's modification time: the UTC time of its NTFS or extended timestamp field when it has a
    /// valid one, otherwise the DOS fields. A UTC time found only in the local header doesn't change the value, which is
    /// listed without reading that header, but it can move the earliest instant back.</summary>
    internal static ArchiveMemberTime ReadZip(ushort date, ushort time, byte[] extra, TimeZoneInfo? zone = null, byte[]? localExtra = null) {
        if (ReadZipUtc(date, extra) is { } exact) return exact;
        ArchiveMemberTime dos = ReadDos(date, time, zone);
        return localExtra != null && ReadZipUtc(date, localExtra)?.UtcDateTime is { } local && local < dos.EarliestUtc
            ? new ArchiveMemberTime(dos.Value, local) : dos;
    }

    /// <summary>Reads the UTC modification time of an extra field, or null when it has no valid one.</summary>
    internal static DateTimeOffset? ReadZipUtc(ushort date, byte[] extra) {
        DateTimeOffset? extended = null;
        for (int field = 0; field <= extra.Length - 4;) {
            ushort id = ArchiveLittleEndian.Read16(extra, field);
            int start = field + 4, length = ArchiveLittleEndian.Read16(extra, field + 2);
            if (length > extra.Length - start) break;
            // The NTFS field has the finer precision, so it wins wherever it stands.
            if (id == NtfsId && ReadNtfs(extra, start, length) is { } precise) return precise;
            // Bit 0 says that the modification time comes first. The central field omits the others.
            if (id == ExtendedTimestampId && extended == null && length >= 5 && (extra[start] & 1) != 0) {
                uint seconds = ArchiveLittleEndian.Read32(extra, start + 1);
                // The field is signed. After 2038 writers continue unsigned, which the DOS year tells apart from before 1970.
                bool unsigned = seconds <= int.MaxValue || 1980 + (date >> 9) >= 2038;
                extended = DateTimeOffset.FromUnixTimeSeconds(unsigned ? seconds : unchecked((int)seconds));
            }
            field = start + length;
        }
        return extended;
    }

    private static DateTimeOffset? ReadNtfs(byte[] extra, int start, int length) {
        for (int tag = start + 4, end = start + length; tag <= end - 4;) {
            int size = ArchiveLittleEndian.Read16(extra, tag + 2);
            if (size > end - tag - 4) return null;
            if (ArchiveLittleEndian.Read16(extra, tag) == 1 && size >= 8) {
                ulong ticks = ArchiveLittleEndian.Read64(extra, tag + 4);
                return ticks == 0 || ticks > MaximumFileTime ? null : new DateTimeOffset(DateTime.FromFileTimeUtc((long)ticks));
            }
            tag += 4 + size;
        }
        return null;
    }

    private static readonly ulong MaximumFileTime = (ulong)DateTime.MaxValue.Ticks - (ulong)new DateTime(1601, 1, 1).Ticks;

    /// <summary>Reads a DOS date and time, which ZIP, CAB and legacy RAR store as the local time of the computer that wrote
    /// them without saying which zone that was. The zone of this computer is the best available answer.</summary>
    internal static ArchiveMemberTime ReadDos(ushort date, ushort time, TimeZoneInfo? zone = null) {
        DateTime local;
        try {
            local = new DateTime(1980 + (date >> 9), (date >> 5) & 15, date & 31, time >> 11, (time >> 5) & 63, (time & 31) * 2);
        } catch (ArgumentOutOfRangeException) {
            return default;
        }
        zone ??= TimeZoneInfo.Local;
        // An hour that occurs twice when daylight saving ends, or is skipped when it starts, reads as its standard time.
        // The larger of the two offsets around that change gives the earliest instant it can stand for.
        TimeSpan offset = zone.GetUtcOffset(local), earliest = offset;
        if (zone.IsAmbiguousTime(local)) earliest = zone.GetAmbiguousTimeOffsets(local).Max();
        else if (zone.IsInvalidTime(local)) earliest = new[] { zone.GetUtcOffset(local.AddDays(-1)), zone.GetUtcOffset(local.AddDays(1)) }.Max();
        // Some writers round an odd second up to the next even one.
        return new ArchiveMemberTime(new DateTimeOffset(local, offset),
            DateTime.SpecifyKind(local - earliest, DateTimeKind.Utc) - TimeSpan.FromSeconds(2));
    }

    /// <summary>Reads a cabinet's packed DOS time, which keeps the date in the low word.</summary>
    internal static ArchiveMemberTime ReadCabinet(uint packed, TimeZoneInfo? zone = null) {
        zone ??= TimeZoneInfo.Local;
        ArchiveMemberTime time = ReadDos((ushort)packed, (ushort)(packed >> 16), zone);
        if (time.Value is not { } value) return time;
        // makecab converts with the offset of the day it runs, so a winter file packed in summer is an hour ahead.
        DateTime earliest = DateTime.SpecifyKind(value.DateTime - LargestOffset(zone), DateTimeKind.Utc) - TimeSpan.FromSeconds(2);
        return earliest < time.EarliestUtc ? new ArchiveMemberTime(value, earliest) : time;
    }

    private static readonly DateTime FirstCabinets = new(1996, 1, 1);
    private static Tuple<TimeZoneInfo, TimeSpan>? _largestOffset;

    /// <summary>The largest offset a zone has had on any day since cabinets exist. Zones change their rules and some have more
    /// than one change a year, so every day counts. The answer is kept, because all members of a cabinet ask for the same zone.</summary>
    private static TimeSpan LargestOffset(TimeZoneInfo zone) {
        Tuple<TimeZoneInfo, TimeSpan>? known = _largestOffset;
        if (known != null && ReferenceEquals(known.Item1, zone)) return known.Item2;
        TimeSpan largest = zone.BaseUtcOffset;
        for (DateTime day = FirstCabinets, end = DateTime.Today.AddDays(2); day < end; day = day.AddDays(1)) {
            TimeSpan offset = zone.GetUtcOffset(day);
            if (offset > largest) largest = offset;
        }
        _largestOffset = Tuple.Create(zone, largest);
        return largest;
    }

    /// <summary>Writes a time's own clock reading, so programs that know only the DOS fields show it unchanged.</summary>
    internal static (ushort Time, ushort Date) WriteDos(DateTimeOffset? time) {
        DateTime value = time?.DateTime ?? DosEpoch;
        if (value < DosEpoch) value = DosEpoch;
        if (value > DosLatest) value = DosLatest;
        return ((ushort)(value.Hour << 11 | value.Minute << 5 | value.Second / 2),
            (ushort)((value.Year - 1980) << 9 | value.Month << 5 | value.Day));
    }

    /// <summary>The extended timestamp to store beside the DOS fields, or null when there is no time or it does not fit.</summary>
    internal static uint? ExtendedSeconds(DateTimeOffset? time) =>
        time?.ToUnixTimeSeconds() is >= 0 and <= uint.MaxValue and var seconds ? (uint)seconds : null;

    /// <summary>Writes the extended timestamp field with the modification time in UTC.</summary>
    internal static void WriteExtended(LittleEndianWriter writer, uint seconds) =>
        writer.UInt16(ExtendedTimestampId).UInt16(ExtendedSize - 4).Bytes(ModificationTimeOnly).UInt32(seconds);

    private static readonly byte[] ModificationTimeOnly = { 1 };

    internal static DateTimeOffset? ParseSourceDateEpoch(string? value) {
        if (string.IsNullOrEmpty(value)) return null;
        if (value!.Any(character => character < '0' || character > '9')
            || !long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out long seconds)
            || seconds > 253402300799L)
            throw new FormatException(SourceDateEpochVariable + " must be a non-negative decimal number of seconds since 1970-01-01T00:00:00Z.");
        return DateTimeOffset.FromUnixTimeSeconds(seconds);
    }
}

/// <summary>A member's stored modification time and the earliest instant it can stand for. The two are the same unless
/// the format stores a local time.</summary>
internal readonly struct ArchiveMemberTime(DateTimeOffset? value, DateTime? earliestUtc) {
    internal DateTimeOffset? Value { get; } = value;

    /// <summary>What <see cref="ArchiveExtractionConflict.OverwriteIfNewer"/> compares, so that doubt never replaces a newer file.</summary>
    internal DateTime? EarliestUtc { get; } = earliestUtc;

    public static implicit operator ArchiveMemberTime(DateTimeOffset? exact) => new(exact, exact?.UtcDateTime);
}
