using OfficeIMO.Core.Internal;
using OfficeIMO.IWork.Internal;

namespace OfficeIMO.IWork;

/// <summary>Creates native Keynote presentations containing positioned text, PNG/JPEG images and scalar tables.</summary>
/// <remarks>This creation model does not modify loaded iWork packages. Instances are not thread safe.</remarks>
public sealed partial class IWorkKeynoteDocument {
    private System.IO.Stream? _destinationStream;

    private readonly List<IWorkKeynoteSlideBuilder> _slides = new();

    private IWorkKeynoteDocument(float widthPoints, float heightPoints) {
        IWorkCreationValidation.ValidatePositive(widthPoints, nameof(widthPoints));
        IWorkCreationValidation.ValidatePositive(heightPoints, nameof(heightPoints));
        SlideSize = new IWorkCanvasSize(widthPoints, heightPoints);
        Slides = _slides.AsReadOnly();
    }

    /// <summary>Gets the presentation canvas size.</summary>
    public IWorkCanvasSize SlideSize { get; }
    /// <summary>Gets the slides in presentation order.</summary>
    public IReadOnlyList<IWorkKeynoteSlideBuilder> Slides { get; }

    /// <summary>Creates an empty presentation with a 960 by 540 point canvas by default.</summary>
    public static IWorkKeynoteDocument Create(IWorkKeynoteCreateOptions? options = null) {
        IWorkKeynoteCreateOptions settings = options ?? new IWorkKeynoteCreateOptions();
        return new(IWorkUnits.ToPoints(settings.Width), IWorkUnits.ToPoints(settings.Height));
    }

    /// <summary>Adds a blank slide with an opaque six-digit sRGB background color.</summary>
    public IWorkKeynoteSlideBuilder AddSlide(OfficeColor? backgroundColor = null) {
        var slide = new IWorkKeynoteSlideBuilder(SlideSize, IWorkCreationValidation.ValidateColor(backgroundColor, OfficeColor.White, nameof(backgroundColor)));
        _slides.Add(slide);
        return slide;
    }

    /// <summary>Saves the presentation back to its associated file.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    /// <remarks>At least one slide is required. Bounds apply before output is returned; no font files are embedded.</remarks>
    public OfficeConversionReport Save(IWorkKeynoteSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(FilePath ?? throw new InvalidOperationException("The document has no associated path. Save to a path first."), options, cancellationToken);

    /// <summary>Saves the presentation to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public OfficeConversionReport Save(string path, IWorkKeynoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = IWorkKeynoteSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("Keynote", path, options, _slides.Count, saved => IWorkKeynotePackageWriter.Write(this, options, cancellationToken), cancellationToken, requireAtomicReplacement: true);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Saves the presentation to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public OfficeConversionReport Save(Stream stream, IWorkKeynoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = IWorkKeynoteSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream("Keynote", stream, options, _slides.Count, saved => IWorkKeynotePackageWriter.Write(this, options, cancellationToken), cancellationToken);
    }

    /// <summary>Asynchronously saves the presentation back to its associated file.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public Task<OfficeConversionReport> SaveAsync(IWorkKeynoteSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(FilePath ?? throw new InvalidOperationException("The document has no associated path. Save to a path first."), options, cancellationToken);

    /// <summary>Asynchronously saves the presentation to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, IWorkKeynoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = IWorkKeynoteSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("Keynote", path, options, _slides.Count, saved => IWorkKeynotePackageWriter.Write(this, options, cancellationToken), cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Asynchronously saves the presentation to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, IWorkKeynoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = IWorkKeynoteSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync("Keynote", stream, options, _slides.Count, saved => IWorkKeynotePackageWriter.Write(this, options, cancellationToken), cancellationToken);
    }

    /// <summary>Returns the presentation as encoded bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(IWorkKeynoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = IWorkKeynoteSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(IWorkKeynotePackageWriter.Write(this, options, cancellationToken), options);
    }
}
