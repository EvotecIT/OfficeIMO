namespace OfficeIMO.Csv;

/// <summary>Settings for the row writers that <see cref="CsvDocument.CreateWriter(string, CsvWriterOptions?)"/> and its
/// overloads create: every <see cref="CsvSaveOptions"/> setting, plus stream ownership and buffering.</summary>
/// <remarks><see cref="CsvSaveOptions.Append"/> applies to path writers, which then add rows to an existing uncompressed
/// file instead of replacing it.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class CsvWriterOptions : CsvSaveOptions
{
    internal const int DefaultBufferSize = 256 * 1024;

    /// <summary>Keeps the destination stream or text writer open when the row writer is disposed. Compression wrappers
    /// are always completed and disposed. Path writers own their file and ignore it. Defaults to true; set it to false to
    /// hand the destination to the writer.</summary>
    public bool LeaveOpen { get; set; } = true;

    /// <summary>File, byte and text buffer size in bytes or characters. Defaults to 256 KiB.</summary>
    public int BufferSize { get; set; } = DefaultBufferSize;

    /// <summary>Creates writer options with the defaults.</summary>
    public CsvWriterOptions()
    {
    }

    /// <summary>Creates writer options that start from existing save options, for example the CSV settings of a
    /// conversion. The save options are copied, so later changes to either instance stay independent.</summary>
    public CsvWriterOptions(CsvSaveOptions settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        if (settings is CsvWriterOptions writer)
        {
            LeaveOpen = writer.LeaveOpen;
            BufferSize = writer.BufferSize;
        }
        settings.CopySaveSettingsTo(this);
    }

    /// <summary>Creates an independent copy of these writer options.</summary>
    public new CsvWriterOptions Clone() => (CsvWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override void ValidateCore()
    {
        ValidateSaveSettings();
        if (BufferSize <= 0) throw new ArgumentOutOfRangeException(nameof(BufferSize), "The buffer size must be positive.");
    }

    /// <summary>The validated copy one writer works on.</summary>
    internal static CsvWriterOptions SnapshotWriter(CsvWriterOptions? options, string? path = null)
    {
        CsvWriterOptions copy = options?.Clone() ?? CreateDefault(path);
        copy.Validate();
        return copy;
    }

    private static CsvWriterOptions CreateDefault(string? path) =>
        path is not null && CsvProfiles.IsTabSeparatedPath(path) ? CsvProfiles.ApplyTsv(new CsvWriterOptions()) : new CsvWriterOptions();
}
