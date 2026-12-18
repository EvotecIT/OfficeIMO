using OfficeIMO.Csv;

namespace OfficeIMO.Csv.Tests;

/// <summary>Copies shared writer settings with the stream ownership and buffering one test needs.</summary>
internal static class CsvTestWriters
{
    internal static CsvWriterOptions Writer(CsvWriterOptions options, bool leaveOpen = false, int? bufferSize = null, bool? append = null)
    {
        CsvWriterOptions copy = options.Clone();
        copy.LeaveOpen = leaveOpen;
        if (bufferSize is int size) copy.BufferSize = size;
        if (append is bool value) copy.Append = value;
        return copy;
    }
}
