using System.Management.Automation;
using System.Text;
using OfficeIMO.Archives;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Archive member lookup, text encoding and progress shared by the archive commands.</summary>
internal static class OfficeArchiveCmdletSupport {
    internal static string Normalize(string path) => path.Replace('\\', '/').Trim('/');

    /// <summary>Returns the ordinal of the one member whose path matches, ignoring a directory's trailing separator.</summary>
    internal static int FindOrdinal(IReadOnlyList<string> names, string entry) {
        string wanted = Normalize(entry);
        int found = -1;
        for (int ordinal = 0; ordinal < names.Count; ordinal++) {
            if (!string.Equals(Normalize(names[ordinal]), wanted, StringComparison.Ordinal)) continue;
            if (found >= 0) throw new ArgumentException("The archive holds more than one member named '" + entry + "'. Select it by ordinal.");
            found = ordinal;
        }
        return found;
    }

    internal static Encoding ResolveEncoding(string? name) =>
        string.IsNullOrEmpty(name) ? new UTF8Encoding(false) : Encoding.GetEncoding(name);

    internal static byte[] ToBytes(object value, Encoding encoding) => value switch {
        byte[] bytes => bytes,
        string text => encoding.GetBytes(text),
        PSObject wrapped => ToBytes(wrapped.BaseObject, encoding),
        _ => throw new ArgumentException("Supply a string or a byte array.")
    };
}

/// <summary>Reports engine progress through Write-Progress on the pipeline thread.</summary>
internal sealed class OfficeArchiveProgress : IProgress<ArchiveProgress>, IProgress<OfficeProgress> {
    private readonly Cmdlet _cmdlet;
    private readonly string _activity;

    internal OfficeArchiveProgress(Cmdlet cmdlet, string activity) {
        _cmdlet = cmdlet; _activity = activity;
    }

    public void Report(ArchiveProgress value) {
        string status = value.EntryPath ?? (value.BytesProcessed + " bytes");
        var record = new ProgressRecord(0, _activity, status);
        if (value.EntryCount is int count && count > 0) record.PercentComplete = (int)Math.Min(100, value.EntriesProcessed * 100L / count);
        else if (value.TotalBytes is long total && total > 0) record.PercentComplete = (int)Math.Min(100, value.BytesProcessed * 100 / total);
        _cmdlet.WriteProgress(record);
    }

    public void Report(OfficeProgress value) {
        if (value.Stage != OfficeProgressStage.Completed)
            _cmdlet.WriteProgress(new ProgressRecord(0, _activity, value.Name ?? (value.CompletedBytes + " bytes")));
    }

    internal void Complete() => _cmdlet.WriteProgress(new ProgressRecord(0, _activity, "Finished") { RecordType = ProgressRecordType.Completed });
}
