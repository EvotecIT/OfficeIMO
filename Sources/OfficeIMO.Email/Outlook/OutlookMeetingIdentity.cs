namespace OfficeIMO.Email;

/// <summary>
/// Converts between the iCalendar UID and the Outlook global object identifiers (MS-OXOCAL 2.2.1.27 and 2.2.1.28).
/// </summary>
/// <remarks>
/// Meetings made by Outlook use the identifier itself, written in hexadecimal, as UID. Meetings made elsewhere keep their
/// UID inside the identifier, after a <c>vCal-Uid</c> marker.
/// </remarks>
internal static class OutlookMeetingIdentity {
    private const int DateOffset = 16;
    private const int SizeOffset = 36;
    private const int DataOffset = 40;
    private static readonly byte[] ClassId = {
        0x04, 0x00, 0x00, 0x00, 0x82, 0x00, 0xE0, 0x00, 0x74, 0xC5, 0xB7, 0x10, 0x1A, 0x82, 0xE0, 0x08
    };
    // "vCal-Uid" followed by the number 1.
    private static readonly byte[] ForeignMarker = { 0x76, 0x43, 0x61, 0x6C, 0x2D, 0x55, 0x69, 0x64, 0x01, 0x00, 0x00, 0x00 };

    /// <summary>Gets the UID all messages about one meeting share, or null without an identifier.</summary>
    internal static string? GetUid(OutlookAppointment? appointment) =>
        GetUid(appointment?.CleanGlobalObjectId) ?? GetUid(appointment?.GlobalObjectId);

    internal static string? GetUid(byte[]? globalObjectId) {
        if (globalObjectId == null || globalObjectId.Length == 0) return null;
        if (!IsGlobalObjectId(globalObjectId)) return ToHex(globalObjectId);
        int length = globalObjectId.Length - DataOffset;
        if (length > ForeignMarker.Length && StartsWith(globalObjectId, DataOffset, ForeignMarker)) {
            int start = DataOffset + ForeignMarker.Length;
            int end = Array.IndexOf(globalObjectId, (byte)0, start);
            string uid = Encoding.UTF8.GetString(globalObjectId, start,
                (end < 0 ? globalObjectId.Length : end) - start);
            if (!string.IsNullOrWhiteSpace(uid)) return uid;
        }
        return ToHex(WithOccurrence(globalObjectId, null));
    }

    /// <summary>Gets the occurrence a message is about, or null when it is about the whole series or a single meeting.</summary>
    internal static DateTime? GetOccurrenceDate(byte[]? globalObjectId) {
        if (globalObjectId == null || !IsGlobalObjectId(globalObjectId)) return null;
        int year = globalObjectId[DateOffset] << 8 | globalObjectId[DateOffset + 1];
        int month = globalObjectId[DateOffset + 2];
        int day = globalObjectId[DateOffset + 3];
        return year is < 1 or > 9999 || month is < 1 or > 12 || day < 1 || day > DateTime.DaysInMonth(year, month)
            ? (DateTime?)null
            : new DateTime(year, month, day);
    }

    /// <summary>Creates the identifier for a UID. <paramref name="occurrence"/> names one occurrence of a series.</summary>
    internal static byte[] Create(string uid, DateTime? occurrence = null) {
        if (TryParseHex(uid, out byte[] native) && IsGlobalObjectId(native)) return WithOccurrence(native, occurrence);
        byte[] text = Encoding.UTF8.GetBytes(uid);
        int size = checked(ForeignMarker.Length + text.Length + 1);
        var result = new byte[checked(DataOffset + size)];
        ClassId.CopyTo(result, 0);
        for (int index = 0; index < 4; index++) result[SizeOffset + index] = (byte)(size >> 8 * index);
        ForeignMarker.CopyTo(result, DataOffset);
        text.CopyTo(result, DataOffset + ForeignMarker.Length);
        return WithOccurrence(result, occurrence);
    }

    private static byte[] WithOccurrence(byte[] globalObjectId, DateTime? occurrence) {
        var result = (byte[])globalObjectId.Clone();
        result[DateOffset] = (byte)((occurrence?.Year ?? 0) >> 8);
        result[DateOffset + 1] = (byte)(occurrence?.Year ?? 0);
        result[DateOffset + 2] = (byte)(occurrence?.Month ?? 0);
        result[DateOffset + 3] = (byte)(occurrence?.Day ?? 0);
        return result;
    }

    private static bool IsGlobalObjectId(byte[] value) {
        if (value.Length < DataOffset || !StartsWith(value, 0, ClassId)) return false;
        long size = (uint)(value[SizeOffset] | value[SizeOffset + 1] << 8 | value[SizeOffset + 2] << 16 | value[SizeOffset + 3] << 24);
        return size == value.Length - DataOffset;
    }

    private static bool StartsWith(byte[] value, int offset, byte[] prefix) {
        if (value.Length - offset < prefix.Length) return false;
        for (int index = 0; index < prefix.Length; index++) {
            if (value[offset + index] != prefix[index]) return false;
        }
        return true;
    }

    private static string ToHex(byte[] value) {
        var result = new StringBuilder(value.Length * 2);
        foreach (byte item in value) result.Append(item.ToString("X2", CultureInfo.InvariantCulture));
        return result.ToString();
    }

    private static bool TryParseHex(string value, out byte[] result) {
        result = Array.Empty<byte>();
        if (value.Length == 0 || value.Length % 2 != 0) return false;
        var bytes = new byte[value.Length / 2];
        for (int index = 0; index < bytes.Length; index++) {
            if (!byte.TryParse(value.Substring(index * 2, 2), NumberStyles.AllowHexSpecifier,
                    CultureInfo.InvariantCulture, out bytes[index])) return false;
        }
        result = bytes;
        return true;
    }
}
