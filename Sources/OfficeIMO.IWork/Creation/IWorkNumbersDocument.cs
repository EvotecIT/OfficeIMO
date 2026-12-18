using OfficeIMO.Core.Internal;
using OfficeIMO.IWork.Internal;

namespace OfficeIMO.IWork;

/// <summary>Creates template-free native Numbers spreadsheets with positioned scalar tables.</summary>
/// <remarks>Instances are not thread safe. This creation model does not edit loaded packages or author formulas.</remarks>
public sealed partial class IWorkNumbersDocument {
    private System.IO.Stream? _destinationStream;

    private readonly List<IWorkNumbersSheetBuilder> _sheets = new();

    private IWorkNumbersDocument() => Sheets = _sheets.AsReadOnly();

    /// <summary>Gets sheets in insertion order.</summary>
    public IReadOnlyList<IWorkNumbersSheetBuilder> Sheets { get; }

    /// <summary>Creates an empty spreadsheet. Add at least one sheet and a table to each sheet before saving.</summary>
    public static IWorkNumbersDocument Create(IWorkNumbersCreateOptions? options = null) => new();

    /// <summary>Adds a sheet with a unique name, compared without case.</summary>
    public IWorkNumbersSheetBuilder AddSheet(string name) {
        IWorkCreationValidation.ValidateName(name, nameof(name));
        if (_sheets.Any(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException("Sheet names must be unique without regard to case.", nameof(name));
        var sheet = new IWorkNumbersSheetBuilder(name); _sheets.Add(sheet); return sheet;
    }

    /// <summary>Saves the spreadsheet back to its associated file.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public OfficeConversionReport Save(IWorkNumbersSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(FilePath ?? throw new InvalidOperationException("The document has no associated path. Save to a path first."), options, cancellationToken);

    /// <summary>Saves the spreadsheet to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public OfficeConversionReport Save(string path, IWorkNumbersSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = IWorkNumbersSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("Numbers", path, options, _sheets.Count, saved => IWorkNumbersPackageWriter.Write(this, options, cancellationToken), cancellationToken, requireAtomicReplacement: true);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Saves the spreadsheet to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public OfficeConversionReport Save(Stream stream, IWorkNumbersSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = IWorkNumbersSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream("Numbers", stream, options, _sheets.Count, saved => IWorkNumbersPackageWriter.Write(this, options, cancellationToken), cancellationToken);
    }

    /// <summary>Asynchronously saves the spreadsheet back to its associated file.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public Task<OfficeConversionReport> SaveAsync(IWorkNumbersSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(FilePath ?? throw new InvalidOperationException("The document has no associated path. Save to a path first."), options, cancellationToken);

    /// <summary>Asynchronously saves the spreadsheet to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, IWorkNumbersSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = IWorkNumbersSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("Numbers", path, options, _sheets.Count, saved => IWorkNumbersPackageWriter.Write(this, options, cancellationToken), cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Asynchronously saves the spreadsheet to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, IWorkNumbersSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = IWorkNumbersSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync("Numbers", stream, options, _sheets.Count, saved => IWorkNumbersPackageWriter.Write(this, options, cancellationToken), cancellationToken);
    }

    /// <summary>Returns the spreadsheet as encoded bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(IWorkNumbersSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = IWorkNumbersSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(IWorkNumbersPackageWriter.Write(this, options, cancellationToken), options);
    }
}
