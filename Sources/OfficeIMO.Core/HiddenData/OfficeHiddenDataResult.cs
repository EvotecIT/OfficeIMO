namespace OfficeIMO;

/// <summary>The result of removing hidden data from encoded document bytes: what was found and done, and the cleaned bytes.</summary>
public sealed class OfficeHiddenDataResult {
    private readonly byte[] _data;

    internal OfficeHiddenDataResult(OfficeHiddenDataReport report, byte[] data, IReadOnlyList<OfficeQuarantinedAttachment>? quarantined = null) {
        Report = report;
        _data = data;
        Quarantined = quarantined is { Count: > 0 }
            ? new System.Collections.ObjectModel.ReadOnlyCollection<OfficeQuarantinedAttachment>(quarantined.ToArray())
            : Array.Empty<OfficeQuarantinedAttachment>();
    }

    /// <summary>Every finding and what happened to it.</summary>
    public OfficeHiddenDataReport Report { get; }

    /// <summary>
    /// Attachments removed from the document and handed back because <see cref="OfficeHiddenDataOptions.QuarantineAttachments"/> was set.
    /// Empty when quarantine was off, attachments were not selected or the document had none.
    /// </summary>
    public IReadOnlyList<OfficeQuarantinedAttachment> Quarantined { get; }

    /// <summary>The length of the cleaned document in bytes.</summary>
    public long Length => _data.LongLength;

    /// <summary>Returns an owned copy of the cleaned document.</summary>
    public byte[] ToArray() => (byte[])_data.Clone();
}
