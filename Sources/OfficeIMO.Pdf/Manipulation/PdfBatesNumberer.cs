using System.Collections.ObjectModel;
using System.Globalization;

namespace OfficeIMO.Pdf;

/// <summary>Common visual positions for Bates numbers on existing PDF pages.</summary>
public enum PdfBatesPosition {
    /// <summary>Bottom-left page corner.</summary>
    BottomLeft,
    /// <summary>Bottom-center page edge.</summary>
    BottomCenter,
    /// <summary>Bottom-right page corner.</summary>
    BottomRight,
    /// <summary>Top-left page corner.</summary>
    TopLeft,
    /// <summary>Top-center page edge.</summary>
    TopCenter,
    /// <summary>Top-right page corner.</summary>
    TopRight
}

/// <summary>One PDF supplied to a Bates-numbering batch.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfBatesDocument {
    private readonly byte[] _pdf;

    /// <summary>Creates a batch input from PDF bytes.</summary>
    public PdfBatesDocument(byte[] pdf, string? name = null) {
        Guard.NotNull(pdf, nameof(pdf));
        _pdf = (byte[])pdf.Clone();
        Name = name;
    }

    /// <summary>Optional stable document name carried into the operation report.</summary>
    public string? Name { get; }

    /// <summary>Optional parser, password, permission, and resource-budget settings for this document.</summary>
    public PdfLoadOptions? ReadOptions { get; set; }

    /// <summary>Optional document-specific page selection. Overrides <see cref="PdfBatesNumberingOptions.TargetPages"/>.</summary>
    public OfficePageSelector? TargetPages { get; set; }

    internal byte[] GetBytes() => (byte[])_pdf.Clone();
}

/// <summary>Controls continuous Bates numbering across one or more PDFs.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfBatesNumberingOptions : IPdfOperationCancellation {
    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => MemberwiseClone();

    /// <summary>First numeric value assigned to a selected page.</summary>
    public long StartNumber { get; set; } = 1L;

    /// <summary>Text written before the padded numeric value.</summary>
    public string Prefix { get; set; } = string.Empty;

    /// <summary>Text written after the padded numeric value.</summary>
    public string Suffix { get; set; } = string.Empty;

    /// <summary>Minimum number of decimal digits. Defaults to six.</summary>
    public int MinDigits { get; set; } = 6;

    /// <summary>Default page selection applied when an input does not provide its own selector.</summary>
    public OfficePageSelector? TargetPages { get; set; }

    /// <summary>Visual page position used for each number.</summary>
    public PdfBatesPosition Position { get; set; } = PdfBatesPosition.BottomRight;

    /// <summary>Horizontal distance from the selected page edge, in points.</summary>
    public OfficeLength HorizontalMargin { get; set; } = OfficeIMO.OfficeLength.Points(36D);

    /// <summary>Vertical distance from the selected page edge, in points.</summary>
    public OfficeLength VerticalMargin { get; set; } = OfficeIMO.OfficeLength.Points(24D);

    /// <summary>Height reserved for the number, in points.</summary>
    public OfficeLength Height { get; set; } = OfficeIMO.OfficeLength.Points(18D);

    /// <summary>Standard PDF font used by the number.</summary>
    public PdfStandardFont Font { get; set; } = PdfStandardFont.Helvetica;

    /// <summary>Font size in points.</summary>
    public OfficeLength FontSize { get; set; } = OfficeIMO.OfficeLength.Points(10D);

    /// <summary>Text color.</summary>
    public global::OfficeIMO.OfficeColor Color { get; set; } = global::OfficeIMO.OfficeColor.Black;
}

/// <summary>One assigned Bates number in a batch report.</summary>
public sealed class PdfBatesAssignment {
    internal PdfBatesAssignment(int documentIndex, string documentName, int pageNumber, long number, string text) {
        DocumentIndex = documentIndex;
        DocumentName = documentName;
        PageNumber = pageNumber;
        Number = number;
        Text = text;
    }

    /// <summary>Zero-based input document index.</summary>
    public int DocumentIndex { get; }
    /// <summary>Stable input document name.</summary>
    public string DocumentName { get; }
    /// <summary>One-based page number in the input document.</summary>
    public int PageNumber { get; }
    /// <summary>Numeric Bates value assigned to the page.</summary>
    public long Number { get; }
    /// <summary>Complete rendered text, including prefix, padding, and suffix.</summary>
    public string Text { get; }
}

/// <summary>Numbered output and preservation evidence for one input document.</summary>
public sealed class PdfBatesDocumentResult {
    private readonly byte[] _pdf;
    private readonly PdfLoadOptions _readOptions;

    internal PdfBatesDocumentResult(
        int documentIndex,
        string documentName,
        byte[] pdf,
        IReadOnlyList<PdfBatesAssignment> assignments,
        PdfRewritePreservationReport preservation,
        PdfLoadOptions readOptions) {
        DocumentIndex = documentIndex;
        DocumentName = documentName;
        _pdf = (byte[])pdf.Clone();
        Assignments = assignments;
        Preservation = preservation;
        _readOptions = readOptions;
    }

    /// <summary>Zero-based input document index.</summary>
    public int DocumentIndex { get; }
    /// <summary>Stable input document name.</summary>
    public string DocumentName { get; }
    /// <summary>Numbers assigned within this document.</summary>
    public IReadOnlyList<PdfBatesAssignment> Assignments { get; }
    /// <summary>Structural preservation comparison between input and output.</summary>
    public PdfRewritePreservationReport Preservation { get; }
    /// <summary>Returns an independent copy of the numbered PDF.</summary>
    public byte[] ToBytes() => (byte[])_pdf.Clone();
    /// <summary>Opens the numbered PDF through the public document API.</summary>
    public PdfDocument ToDocument(PdfLoadOptions? readOptions = null) =>
        PdfDocument.LoadSnapshot(_pdf, readOptions ?? _readOptions, readOptions?.OnReport);
}

/// <summary>Continuous Bates-numbering outputs and assignments for a complete batch.</summary>
public sealed class PdfBatesBatchResult {
    internal PdfBatesBatchResult(IReadOnlyList<PdfBatesDocumentResult> documents, IReadOnlyList<PdfBatesAssignment> assignments, long nextNumber) {
        Documents = documents;
        Assignments = assignments;
        NextNumber = nextNumber;
    }

    /// <summary>Numbered documents in input order.</summary>
    public IReadOnlyList<PdfBatesDocumentResult> Documents { get; }
    /// <summary>All assigned numbers in numbering order.</summary>
    public IReadOnlyList<PdfBatesAssignment> Assignments { get; }
    /// <summary>Next unused number after the batch.</summary>
    public long NextNumber { get; }
}

/// <summary>Applies continuous, report-driven Bates numbering to PDF batches.</summary>
public static class PdfBatesNumberer {
    /// <summary>Numbers PDF byte arrays continuously using default options.</summary>
    public static PdfBatesBatchResult Apply(params byte[][] pdfs) {
        Guard.NotNull(pdfs, nameof(pdfs));
        return Apply(pdfs.Select((pdf, index) => new PdfBatesDocument(pdf, "document-" + (index + 1).ToString(CultureInfo.InvariantCulture))), null);
    }

    /// <summary>Numbers the supplied documents continuously and returns output and preservation evidence.</summary>
    public static PdfBatesBatchResult Apply(IEnumerable<PdfBatesDocument> documents, PdfBatesNumberingOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        Guard.NotNull(documents, nameof(documents));
        PdfBatesNumberingOptions effective = options ?? new PdfBatesNumberingOptions();
        cancellationToken = effective.CancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        var inputList = new List<PdfBatesDocument>();
        foreach (PdfBatesDocument input in documents) {
            cancellationToken.ThrowIfCancellationRequested();
            inputList.Add(input);
        }
        cancellationToken.ThrowIfCancellationRequested();
        PdfBatesDocument[] inputs = inputList.ToArray();
        if (inputs.Length == 0) throw new ArgumentException("At least one PDF must be supplied.", nameof(documents));
        if (inputs.Any(static document => document is null)) throw new ArgumentException("Bates-numbering inputs cannot contain null documents.", nameof(documents));

        ValidateOptions(effective);
        long nextNumber = effective.StartNumber;
        var allAssignments = new List<PdfBatesAssignment>();
        var documentResults = new List<PdfBatesDocumentResult>(inputs.Length);

        for (int documentIndex = 0; documentIndex < inputs.Length; documentIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfBatesDocument input = inputs[documentIndex];
            byte[] source = input.GetBytes();
            PdfReadDocument read = PdfReadDocument.Open(source, input.ReadOptions, cancellationToken);
            if (read.Pages.Count == 0) throw new ArgumentException("PDF input " + documentIndex.ToString(CultureInfo.InvariantCulture) + " does not contain any pages.", nameof(documents));
            IReadOnlyList<int> selectedPages = (input.TargetPages ?? effective.TargetPages)?.Resolve(read.Pages.Count) ??
                Enumerable.Range(1, read.Pages.Count).ToArray();
            if (selectedPages.Distinct().Count() != selectedPages.Count) {
                throw new ArgumentException("Bates page selections cannot contain duplicate pages.", nameof(documents));
            }
            string documentName = string.IsNullOrWhiteSpace(input.Name)
                ? "document-" + (documentIndex + 1).ToString(CultureInfo.InvariantCulture)
                : input.Name!;
            var assignments = new List<PdfBatesAssignment>(selectedPages.Count);
            foreach (int pageNumber in selectedPages) {
                cancellationToken.ThrowIfCancellationRequested();
                string text = BuildText(nextNumber, effective);
                assignments.Add(new PdfBatesAssignment(documentIndex, documentName, pageNumber, nextNumber, text));
                nextNumber = checked(nextNumber + 1L);
            }

            var assignmentByPage = assignments.ToDictionary(static assignment => assignment.PageNumber);
            PdfGeneratedOutputGrowth generatedGrowth = default;
            PdfFileVersion? writtenVersion = null;
            byte[] output = assignments.Count == 0
                ? source
                : PdfStamper.StampCanvas(
                    source,
                    (canvas, context) => AddNumber(canvas, context, assignmentByPage[context.PageNumber].Text, effective),
                    out generatedGrowth,
                    new PdfCanvasStampOptions {
                        CancellationToken = cancellationToken,
                        TargetPages = OfficePageSelector.Parse(string.Join(",", selectedPages.Select(static page => page.ToString(CultureInfo.InvariantCulture))))
                    },
                    input.ReadOptions,
                    version => writtenVersion = version);
            PdfLoadOptions outputReadOptions = PdfLoadOptions.ForGeneratedOutput(input.ReadOptions, source, output, generatedGrowth);
            PdfRewritePreservationReport preservation = PdfRewritePreservation.Assess(
                source,
                output,
                new PdfRewritePreservationOptions { WriterFileVersion = writtenVersion },
                originalReadOptions: input.ReadOptions,
                rewrittenReadOptions: outputReadOptions, cancellationToken: cancellationToken);
            preservation.ThrowIfFailed();
            var readOnlyAssignments = new ReadOnlyCollection<PdfBatesAssignment>(assignments);
            documentResults.Add(new PdfBatesDocumentResult(documentIndex, documentName, output, readOnlyAssignments, preservation, outputReadOptions));
            allAssignments.AddRange(assignments);
        }

        cancellationToken.ThrowIfCancellationRequested();
        return new PdfBatesBatchResult(
            new ReadOnlyCollection<PdfBatesDocumentResult>(documentResults),
            new ReadOnlyCollection<PdfBatesAssignment>(allAssignments),
            nextNumber);
    }

    private static string BuildText(long number, PdfBatesNumberingOptions options) =>
        options.Prefix + number.ToString("D" + options.MinDigits.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture) + options.Suffix;

    private static void AddNumber(PdfPageCanvas canvas, PdfStampPageContext context, string text, PdfBatesNumberingOptions options) {
        double availableWidth = context.Width.ToPoints() - (2D * options.HorizontalMargin.ToPoints());
        if (availableWidth <= 0D || options.VerticalMargin.ToPoints() + options.Height.ToPoints() > context.Height.ToPoints()) {
            throw new InvalidOperationException("Bates-number margins leave no drawable page area.");
        }
        if (text.Contains('\r') || text.Contains('\n')) {
            throw new InvalidOperationException("Bates labels must fit on one line and cannot contain line breaks.");
        }
        double requiredWidth = PdfWriter.EstimateSimpleTextWidth(text, options.Font, options.FontSize.ToPoints());
        double requiredHeight = options.FontSize.ToPoints() * 1.2D;
        if (requiredWidth > availableWidth + 0.01D || requiredHeight > options.Height.ToPoints() + 0.01D) {
            throw new InvalidOperationException("Bates label does not fit the configured page rectangle.");
        }
        bool top = options.Position is PdfBatesPosition.TopLeft or PdfBatesPosition.TopCenter or PdfBatesPosition.TopRight;
        OfficeAlignment alignment = options.Position is PdfBatesPosition.BottomCenter or PdfBatesPosition.TopCenter
            ? OfficeAlignment.Center
            : options.Position is PdfBatesPosition.BottomRight or PdfBatesPosition.TopRight ? OfficeAlignment.Right : OfficeAlignment.Left;
        double y = top ? options.VerticalMargin.ToPoints() : context.Height.ToPoints() - options.VerticalMargin.ToPoints() - options.Height.ToPoints();
        canvas.Text(text, options.HorizontalMargin, global::OfficeIMO.OfficeLength.Points(y), global::OfficeIMO.OfficeLength.Points(availableWidth), options.Height, options.FontSize, options.Color, alignment, options.Font);
    }

    private static void ValidateOptions(PdfBatesNumberingOptions options) {
        if (options.StartNumber < 0L) throw new ArgumentOutOfRangeException(nameof(options), "The first Bates number cannot be negative.");
        if (options.MinDigits < 1 || options.MinDigits > 18) throw new ArgumentOutOfRangeException(nameof(options), "Minimum digits must be between 1 and 18.");
        if (options.Prefix is null || options.Suffix is null) throw new ArgumentException("Bates prefix and suffix cannot be null.", nameof(options));
        if (options.Prefix.Length + options.Suffix.Length > 512) throw new ArgumentException("Bates prefix and suffix are too long.", nameof(options));
        if (options.Position < PdfBatesPosition.BottomLeft || options.Position > PdfBatesPosition.TopRight) throw new ArgumentOutOfRangeException(nameof(options), "Bates position must be a defined value.");
        if (!IsPositiveFinite(options.HorizontalMargin.ToPoints()) || !IsPositiveFinite(options.VerticalMargin.ToPoints()) || !IsPositiveFinite(options.Height.ToPoints()) || !IsPositiveFinite(options.FontSize.ToPoints())) {
            throw new ArgumentOutOfRangeException(nameof(options), "Bates geometry and font size must be positive finite values.");
        }
        Guard.StandardFont(options.Font, nameof(options), "Bates font must be a supported standard PDF font.");
    }

    private static bool IsPositiveFinite(double value) => value > 0D && !double.IsNaN(value) && !double.IsInfinity(value);
}
