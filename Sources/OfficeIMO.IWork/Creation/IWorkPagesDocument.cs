using OfficeIMO.Core.Internal;
using OfficeIMO.IWork.Internal;

namespace OfficeIMO.IWork;

/// <summary>Creates template-free native Pages documents with page settings, headers/footers, rich body paragraphs, images and scalar tables.</summary>
/// <remarks>Instances are not thread safe. This model does not modify loaded packages or measure pagination.</remarks>
[PowerForge.Fluent.Fluent]
public sealed partial class IWorkPagesDocument {
    private System.IO.Stream? _destinationStream;

    private readonly List<IWorkPagesParagraphData> _paragraphs = new();
    private readonly List<IWorkPagesTable> _tables = new();
    private readonly List<IWorkPagesImage> _images = new();
    private readonly List<IWorkPagesNumberedList> _numberedLists = new();
    private readonly List<IWorkPagesBodyBlock> _bodyBlocks = new();

    private IWorkPagesDocument(float width, float height, float left, float right, float top, float bottom) {
        IWorkCreationValidation.ValidatePositive(width, nameof(width));
        IWorkCreationValidation.ValidatePositive(height, nameof(height));
        foreach (var margin in new[] { (left, nameof(left)), (right, nameof(right)), (top, nameof(top)), (bottom, nameof(bottom)) }) {
            IWorkCreationValidation.ValidateFinite(margin.Item1, margin.Item2);
            if (margin.Item1 < 0) throw new ArgumentOutOfRangeException(margin.Item2, "Margins cannot be negative.");
        }
        if ((double)left + right >= width || (double)top + bottom >= height)
            throw new ArgumentException("Margins must leave a positive body area.");
        PageSize = new IWorkCanvasSize(width, height);
        LeftMarginPoints = left; RightMarginPoints = right; TopMarginPoints = top; BottomMarginPoints = bottom;
        Paragraphs = _paragraphs.AsReadOnly();
        Tables = _tables.AsReadOnly(); Images = _images.AsReadOnly(); BodyBlocks = _bodyBlocks.AsReadOnly();
        NumberedLists = _numberedLists.AsReadOnly();
    }

    /// <summary>Gets page dimensions.</summary>
    public IWorkCanvasSize PageSize { get; }
    internal float LeftMarginPoints { get; }
    /// <summary>Gets the left body margin.</summary>
    public OfficeLength LeftMargin => IWorkUnits.FromPoints(LeftMarginPoints);
    internal float RightMarginPoints { get; }
    /// <summary>Gets the right body margin.</summary>
    public OfficeLength RightMargin => IWorkUnits.FromPoints(RightMarginPoints);
    internal float TopMarginPoints { get; }
    /// <summary>Gets the top body margin.</summary>
    public OfficeLength TopMargin => IWorkUnits.FromPoints(TopMarginPoints);
    internal float BottomMarginPoints { get; }
    /// <summary>Gets the bottom body margin.</summary>
    public OfficeLength BottomMargin => IWorkUnits.FromPoints(BottomMarginPoints);
    /// <summary>Gets the body paragraphs in insertion order.</summary>
    public IReadOnlyList<IWorkPagesParagraphData> Paragraphs { get; }
    /// <summary>Gets authored inline tables in insertion order.</summary>
    public IReadOnlyList<IWorkPagesTable> Tables { get; }
    /// <summary>Gets authored inline images in insertion order.</summary>
    public IReadOnlyList<IWorkPagesImage> Images { get; }
    /// <summary>Gets the document's decimal lists. Empty lists do not create body content or native styles.</summary>
    public IReadOnlyList<IWorkPagesNumberedList> NumberedLists { get; }
    /// <summary>Gets paragraphs, images and tables in their shared body order.</summary>
    public IReadOnlyList<IWorkPagesBodyBlock> BodyBlocks { get; }

    /// <summary>Creates an empty document, using US Letter and one-inch margins by default.</summary>
    /// <remarks>Unset lengths use a 612 by 792 point page with 72-point margins.</remarks>
    public static IWorkPagesDocument Create(IWorkPagesCreateOptions? options = null) {
        IWorkPagesCreateOptions settings = options ?? new IWorkPagesCreateOptions();
        return new(IWorkUnits.ToPoints(settings.Width), IWorkUnits.ToPoints(settings.Height), IWorkUnits.ToPoints(settings.LeftMargin),
            IWorkUnits.ToPoints(settings.RightMargin), IWorkUnits.ToPoints(settings.TopMargin), IWorkUnits.ToPoints(settings.BottomMargin));
    }

    /// <summary>Adds a left-aligned body paragraph with one font and opaque sRGB color.</summary>
    /// <remarks>Use a separate call for each paragraph. Empty text creates an editable blank paragraph. An unset font size is 12 points.</remarks>
    public IWorkPagesParagraphData AddParagraph(string text, string fontFamily = "Arial", OfficeLength? fontSize = null,
        OfficeColor? color = null) => AddRichParagraph(new[] { new IWorkTextRunData(text, fontFamily, fontSize ?? OfficeLength.Points(12), color) });

    /// <summary>Adds a body paragraph with immutable layout and one font. TAB characters use its native tab stops.</summary>
    /// <remarks>The default tab interval is 36 points. Line breaks still require separate paragraphs. An unset font size is 12 points.</remarks>
    public IWorkPagesParagraphData AddParagraph(string text, IWorkPagesParagraphLayout layout, string fontFamily = "Arial",
        OfficeLength? fontSize = null, OfficeColor? color = null) {
        ArgumentNullException.ThrowIfNull(layout);
        return AddRichParagraph(new[] { new IWorkTextRunData(text, fontFamily, IWorkUnits.ToPoints(fontSize, 12f),
            IWorkCreationValidation.ValidateColor(color, OfficeColor.Black, nameof(color)), allowTabs: true) }, layout);
    }

    /// <summary>Adds a snapshot of rich character runs as one left-aligned body paragraph.</summary>
    /// <remarks>Runs cannot contain line breaks. Empty ranges are discarded unless the whole paragraph is blank.</remarks>
    public IWorkPagesParagraphData AddRichParagraph(IEnumerable<IWorkTextRunData> runs) {
        var paragraph = new IWorkPagesParagraphData(runs);
        _paragraphs.Add(paragraph);
        _bodyBlocks.Add(paragraph);
        return paragraph;
    }

    /// <summary>Adds a snapshot of rich runs with immutable paragraph spacing and custom tabs.</summary>
    public IWorkPagesParagraphData AddRichParagraph(IEnumerable<IWorkTextRunData> runs, IWorkPagesParagraphLayout layout) {
        ArgumentNullException.ThrowIfNull(layout);
        var paragraph = new IWorkPagesParagraphData(runs, layout);
        _paragraphs.Add(paragraph);
        _bodyBlocks.Add(paragraph);
        return paragraph;
    }

    /// <summary>Creates a decimal list; call AddItem or AddRichItem to insert body paragraphs.</summary>
    /// <remarks>Rich runs can use different whole-point sizes; marker size follows the first retained run. Each list owns its counters and supports nine non-tiered levels. An unset font size is 12 points.</remarks>
    public IWorkPagesNumberedList CreateNumberedList(string fontFamily = "Arial", OfficeLength? fontSize = null) =>
        CreateNumberedList(IWorkDecimalListMarkerStyle.Period, fontFamily, fontSize);

    /// <summary>Creates a decimal list with the selected marker punctuation at every level.</summary>
    /// <remarks>Rich runs can use different whole-point sizes; marker size follows the first retained run. Each list owns its counters and supports nine non-tiered levels. An unset font size is 12 points.</remarks>
    public IWorkPagesNumberedList CreateNumberedList(IWorkDecimalListMarkerStyle markerStyle,
        string fontFamily = "Arial", OfficeLength? fontSize = null) {
        var list = new IWorkPagesNumberedList(this, fontFamily, IWorkUnits.ToPoints(fontSize, 12f), markerStyle);
        _numberedLists.Add(list); return list;
    }

    internal void AddNumberedParagraph(IWorkPagesParagraphData paragraph) {
        _paragraphs.Add(paragraph); _bodyBlocks.Add(paragraph);
    }

    /// <summary>Adds a snapshot of scalar data as an inline body table with equally sized rows and columns.</summary>
    /// <remarks>The table occupies its own body paragraph and must fit the page's body area.
    /// Names must be distinct without regard to case. Cells share the font/color, white fill,
    /// black solid grid, wrapping and four-point padding. Formulas, merges and per-cell styling are not authored. Unset lengths use 100 by 24 point cells and a 12-point font.</remarks>
    public IWorkPagesTable AddTable(IWorkTableData data, string name = "Table 1", OfficeLength? columnWidth = null,
        OfficeLength? rowHeight = null, string fontFamily = "Arial", OfficeLength? fontSize = null, OfficeColor? color = null) {
        ArgumentNullException.ThrowIfNull(data);
        IWorkCreationValidation.ValidatePositive(IWorkUnits.ToPoints(columnWidth, 100f), nameof(columnWidth));
        IWorkCreationValidation.ValidatePositive(IWorkUnits.ToPoints(rowHeight, 24f), nameof(rowHeight));
        if (_tables.Any(table => string.Equals(table.Name, name, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException("Table names in a document must be unique without regard to case.", nameof(name));
        float width = IWorkUnits.ToPoints(columnWidth, 100f) * data.ColumnCount, height = IWorkUnits.ToPoints(rowHeight, 24f) * data.RowCount;
        if (width > PageSize.WidthPoints - LeftMarginPoints - RightMarginPoints
            || height > PageSize.HeightPoints - TopMarginPoints - BottomMarginPoints)
            throw new ArgumentException("An inline table must fit the page's body width and height.", nameof(data));
        var table = new IWorkPagesTable(new IWorkNativeTableData(data, 0, 0, width, height, name, fontFamily,
            IWorkUnits.ToPoints(fontSize, 12f), IWorkCreationValidation.ValidateColor(color, OfficeColor.Black, nameof(color))));
        _tables.Add(table); _bodyBlocks.Add(table); return table;
    }

    /// <summary>Adds a PNG or JPEG file as its own inline body paragraph. The format is detected from the content.</summary>
    /// <remarks>The full image fills the frame without a crop or mask. Its dimensions must fit the page's body area.</remarks>
    public IWorkPagesImage AddImage(string path, OfficeLength width, OfficeLength height,
        IWorkImageOptions? options = null, CancellationToken cancellationToken = default) =>
        AddImage(IWorkCreationValidation.ReadImage(path, cancellationToken), width, height, options, cancellationToken);

    /// <summary>Adds a PNG or JPEG read from the stream's current position as its own inline body paragraph. The stream stays open.</summary>
    /// <remarks>The full image fills the frame without a crop or mask. Its dimensions must fit the page's body area.</remarks>
    public IWorkPagesImage AddImage(Stream stream, OfficeLength width, OfficeLength height,
        IWorkImageOptions? options = null, CancellationToken cancellationToken = default) =>
        AddImage(IWorkCreationValidation.ReadImage(stream, cancellationToken), width, height, options, cancellationToken);

    /// <summary>Adds a validated PNG or JPEG snapshot as its own inline body paragraph. The format is detected from the content.</summary>
    /// <remarks>The full image fills the frame without a crop or mask. Its dimensions must fit the page's body area.</remarks>
    public IWorkPagesImage AddImage(byte[] data, OfficeLength width, OfficeLength height,
        IWorkImageOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(data);
        string? altText = options?.AltText;
        IWorkCreationValidation.ValidatePositive(IWorkUnits.ToPoints(width), nameof(width));
        IWorkCreationValidation.ValidatePositive(IWorkUnits.ToPoints(height), nameof(height));
        if (IWorkUnits.ToPoints(width) > PageSize.WidthPoints - LeftMarginPoints - RightMarginPoints
            || IWorkUnits.ToPoints(height) > PageSize.HeightPoints - TopMarginPoints - BottomMarginPoints)
            throw new ArgumentException("An inline image must fit the page's body width and height.", nameof(data));
        var image = new IWorkPagesImage(data, IWorkUnits.ToPoints(width), IWorkUnits.ToPoints(height), altText, cancellationToken);
        _images.Add(image); _bodyBlocks.Add(image); return image;
    }

    /// <summary>Saves the document back to its associated file.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    /// <remarks>At least one body block is required. No font files are embedded; native fonts and pagination apply.</remarks>
    public OfficeConversionReport Save(IWorkPagesSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(FilePath ?? throw new InvalidOperationException("The document has no associated path. Save to a path first."), options, cancellationToken);

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public OfficeConversionReport Save(string path, IWorkPagesSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = IWorkPagesSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("Pages", path, options, _bodyBlocks.Count, saved => IWorkPagesPackageWriter.Write(this, options, cancellationToken), cancellationToken, requireAtomicReplacement: true);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public OfficeConversionReport Save(Stream stream, IWorkPagesSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = IWorkPagesSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream("Pages", stream, options, _bodyBlocks.Count, saved => IWorkPagesPackageWriter.Write(this, options, cancellationToken), cancellationToken);
    }

    /// <summary>Asynchronously saves the document back to its associated file.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public Task<OfficeConversionReport> SaveAsync(IWorkPagesSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(FilePath ?? throw new InvalidOperationException("The document has no associated path. Save to a path first."), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, IWorkPagesSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = IWorkPagesSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("Pages", path, options, _bodyBlocks.Count, saved => IWorkPagesPackageWriter.Write(this, options, cancellationToken), cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Asynchronously saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A new package drops nothing.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, IWorkPagesSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = IWorkPagesSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync("Pages", stream, options, _bodyBlocks.Count, saved => IWorkPagesPackageWriter.Write(this, options, cancellationToken), cancellationToken);
    }

    /// <summary>Returns the document as encoded bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(IWorkPagesSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = IWorkPagesSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(IWorkPagesPackageWriter.Write(this, options, cancellationToken), options);
    }
}
