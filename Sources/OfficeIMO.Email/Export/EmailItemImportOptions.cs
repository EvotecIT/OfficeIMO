namespace OfficeIMO.Email;

/// <summary>Settings for turning calendars and contact files into Outlook items.</summary>
/// <remarks>
/// The import creates items in memory and writes no file or stream, so the file and size settings must keep their defaults.
/// <see cref="OfficeLossPolicy.Fail"/> throws when an entry holds something an Outlook item has no place for.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailItemImportOptions : OfficeOutputOptions {
    /// <summary>Maximum items to create. Defaults to 1,000 and goes up to 10,000.</summary>
    public int MaxItems { get; set; } = 1000;

    /// <summary>Creates an independent copy.</summary>
    public EmailItemImportOptions Clone() => (EmailItemImportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailItemImportOptions { MaxItems = MaxItems };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Calendar and contact");
        if (FileConflict != OfficeFileConflictPolicy.Replace || HasMaxOutputBytes)
            throw new ArgumentException("This import writes no output, so FileConflict and MaxOutputBytes must keep their defaults.");
        if (MaxItems <= 0 || MaxItems > 10_000) throw new ArgumentOutOfRangeException(nameof(MaxItems));
    }

    /// <summary>Runs one import with a validated copy of the options, applies the loss policy and delivers the report.</summary>
    internal static IReadOnlyList<EmailDocument> Run(EmailItemImportOptions? options,
        Func<int, OfficeConversionResult<IReadOnlyList<EmailDocument>>> import) {
        EmailItemImportOptions effective = options?.Clone() ?? new EmailItemImportOptions();
        effective.Validate();
        return Core.Internal.OfficeReportDelivery.Run(effective, (out OfficeConversionReport report) => {
            OfficeConversionResult<IReadOnlyList<EmailDocument>> result = import(effective.MaxItems);
            report = result.Report;
            if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            effective.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, result.Value.Count, result.Value.Count));
            return result.Value;
        });
    }
}
