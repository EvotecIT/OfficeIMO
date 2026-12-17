using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Output, limit, and scope policy for recovering items from a damaged DBX or OLM source.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreSalvageOptions {
    private EmailStoreReaderOptions _readerOptions = new EmailStoreReaderOptions();
    private EmailSaveOptions _writerOptions = new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report };

    /// <summary>Requested output format, or null for the source's native preservation format.</summary>
    public EmailFileFormat? Format { get; set; }
    /// <summary>Whether existing artifacts and the manifest are replaced (<see cref="OfficeFileConflictPolicy.Replace"/>) or the call fails (<see cref="OfficeFileConflictPolicy.Fail"/>, the default).</summary>
    public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Fail;

    internal bool OverwriteExisting => FileConflict == OfficeFileConflictPolicy.Replace;
    /// <summary>Whether a provenance manifest is written.</summary>
    public bool WriteManifest { get; set; } = true;
    /// <summary>Maximum item outcomes produced before recovery stops.</summary>
    public int MaxRecoveredItems { get; set; } = 10_000;
    /// <summary>Whether unreferenced DBX fragment chains that start with a message header are recovered.</summary>
    public bool IncludeUnindexedFragmentChains { get; set; } = true;
    /// <summary>Source bounds applied while scanning, decoding, and projecting recovered data.</summary>
    public EmailStoreReaderOptions ReaderOptions { get => _readerOptions; set => _readerOptions = value ?? throw new ArgumentNullException(nameof(value)); }
    /// <summary>Item writer bounds and conversion policy; conversion loss is reported, not rejected, by default.</summary>
    public EmailSaveOptions WriterOptions { get => _writerOptions; set => _writerOptions = value ?? throw new ArgumentNullException(nameof(value)); }

    // Returns a checked copy whose writer settings are a validated snapshot.
    internal EmailStoreSalvageOptions Validated() {
        if (Format.HasValue && Format.Value != EmailFileFormat.Eml && Format.Value != EmailFileFormat.OutlookMsg &&
            Format.Value != EmailFileFormat.OutlookTemplate && Format.Value != EmailFileFormat.Tnef) {
            throw new ArgumentException("Salvage supports EML, MSG, OFT, or TNEF output.", nameof(Format));
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRecoveredItems);
        if (FileConflict is not (OfficeFileConflictPolicy.Fail or OfficeFileConflictPolicy.Replace))
            throw new ArgumentOutOfRangeException(nameof(FileConflict), FileConflict, "Use Fail or Replace; this output keeps the names it was given.");
        var copy = (EmailStoreSalvageOptions)MemberwiseClone();
        copy._readerOptions = _readerOptions.Validated();
        copy._writerOptions = EmailSaveOptions.Snapshot(_writerOptions);
        return copy;
    }

}
