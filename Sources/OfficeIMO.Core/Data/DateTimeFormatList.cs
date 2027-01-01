using System.Collections;

namespace OfficeIMO.Data;

/// <summary>
/// Listed date formats that are tried first and leave other text to ordinary parsing. Any other list is the whole rule:
/// text that matches none of its formats is not a date.
/// </summary>
internal sealed class DateTimeFormatList : IReadOnlyList<string> {
    private readonly string[] _formats;

    internal DateTimeFormatList(string[] formats) => _formats = formats;

    public int Count => _formats.Length;
    public string this[int index] => _formats[index];
    public IEnumerator<string> GetEnumerator() => ((IEnumerable<string>)_formats).GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => _formats.GetEnumerator();

    internal static IReadOnlyList<string>? Create(string[]? formats, bool allowOther) =>
        allowOther && formats is { Length: > 0 } ? new DateTimeFormatList(formats) : formats;

    /// <summary>Returns the same list for the same formats, for settings that are asked once per value.</summary>
    internal static IReadOnlyList<string>? Create(string[]? formats, bool allowOther, ref DateTimeFormatList? cached) {
        if (!allowOther || formats is not { Length: > 0 }) return formats;
        DateTimeFormatList? list = cached;
        return list is not null && ReferenceEquals(list._formats, formats) ? list : cached = new DateTimeFormatList(formats);
    }

    internal static string[] ToArray(IReadOnlyList<string> formats) =>
        formats as string[] ?? (formats as DateTimeFormatList)?._formats ?? formats.ToArray();

    /// <summary>Whether text that matched none of the formats may still be parsed as a date.</summary>
    internal static bool AllowsOther(IReadOnlyList<string>? formats) =>
        formats is not { Count: > 0 } || formats is DateTimeFormatList;

    /// <summary>
    /// Whether text that matched none of the formats may still be parsed as a time of day. A list with date formats only
    /// says nothing about times.
    /// </summary>
    internal static bool AllowsOtherTime(IReadOnlyList<string>? formats) {
        if (AllowsOther(formats)) return true;
        for (int index = 0; index < formats!.Count; index++) {
            if (CanDescribeTime(formats[index])) return false;
        }
        return true;
    }

    /// <summary>Whether a time of day alone can have the format, as <c>TimeOnly</c> decides it.</summary>
    private static bool CanDescribeTime(string format) {
        if (format.Length == 1) return format is "t" or "T" or "o" or "O" or "r" or "R";
        char quote = '\0';
        for (int index = 0; index < format.Length; index++) {
            char value = format[index];
            if (value == '\\') index++;
            else if (quote != '\0') quote = value == quote ? '\0' : quote;
            else if (value is '\'' or '"') quote = value;
            else if (value is 'd' or 'M' or 'y') return false;
        }
        return true;
    }
}
