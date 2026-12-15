namespace OfficeIMO.PowerPoint.OpenDocument;

// Both conversion directions read the same knobs; the mapping code works on this validated snapshot.
internal sealed class PowerPointOdpSettings {
    private PowerPointOdpSettings(bool includeImages, bool includeSpeakerNotes, bool includeBasicFormatting,
        int maxTableRows, int maxTableColumns, OfficeLossPolicy lossPolicy) {
        IncludeImages = includeImages;
        IncludeSpeakerNotes = includeSpeakerNotes;
        IncludeBasicFormatting = includeBasicFormatting;
        MaxTableRows = maxTableRows;
        MaxTableColumns = maxTableColumns;
        LossPolicy = lossPolicy;
    }

    internal bool IncludeImages { get; }
    internal bool IncludeSpeakerNotes { get; }
    internal bool IncludeBasicFormatting { get; }
    internal int MaxTableRows { get; }
    internal int MaxTableColumns { get; }
    internal OfficeLossPolicy LossPolicy { get; }

    internal static PowerPointOdpSettings From(PowerPointOdpExportOptions options) => new(options.IncludeImages, options.IncludeSpeakerNotes,
        options.IncludeBasicFormatting, options.MaxTableRows, options.MaxTableColumns, options.LossPolicy);

    internal static PowerPointOdpSettings From(OdpPowerPointExportOptions options) => new(options.IncludeImages, options.IncludeSpeakerNotes,
        options.IncludeBasicFormatting, options.MaxTableRows, options.MaxTableColumns, options.LossPolicy);
}
