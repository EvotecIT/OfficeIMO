using OfficeIMO.Core.Internal;
namespace OfficeIMO.Pdf;

/// <summary>
/// Flattens supported visual PDF annotations into regular page content.
/// </summary>
internal static partial class PdfAnnotationFlattener {
    private const string UnsupportedVisualAnnotationMessage = "Only text notes, FreeText, text markup, shape, line, ink, path, stamp, and caret annotations with a normal appearance stream or supported synthesis data can be visually flattened by OfficeIMO.Pdf.";

    /// <summary>
    /// Returns a new PDF with supported visual annotations painted into page content and removed from page annotations.
    /// </summary>
    public static byte[] FlattenVisualAnnotations(byte[] pdf) {
        return FlattenVisualAnnotations(pdf, (PdfAnnotationFlattenOptions?)null);
    }

    /// <summary>Flattens only supported visual annotations matching the supplied selector.</summary>
    public static byte[] FlattenVisualAnnotations(byte[] pdf, PdfAnnotationFlattenOptions? options, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return FlattenVisualAnnotations(pdf, options, readOptions: null, cancellationToken: cancellationToken);
    }

    /// <summary>Flattens matching supported visual annotations using explicit read limits or credentials.</summary>
    public static byte[] FlattenVisualAnnotations(byte[] pdf, PdfAnnotationFlattenOptions? options, PdfLoadOptions? readOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return FlattenVisualAnnotations(pdf, options, readOptions, out _);
    }

    internal static byte[] FlattenVisualAnnotations(
        byte[] pdf,
        PdfAnnotationFlattenOptions? options,
        PdfLoadOptions? readOptions,
        out PdfGeneratedOutputGrowth generatedGrowth) =>
        FlattenVisualAnnotations(pdf, options, readOptions, out generatedGrowth, out _, out _);

    internal static byte[] FlattenVisualAnnotations(
        byte[] pdf, PdfAnnotationFlattenOptions? options, PdfLoadOptions? readOptions,
        out PdfGeneratedOutputGrowth generatedGrowth, out IReadOnlyDictionary<int, int> objectNumberMap,
        out int flattenedCount, ICollection<PdfTextEncodingDiagnostic>? undrawnText = null) {
        Guard.NotNull(pdf, nameof(pdf));
        var cancellationToken = options?.CancellationToken ?? default;
        cancellationToken.ThrowIfCancellationRequested();
        ValidateFlattenOptions(options);
        _ = PdfMutationPlanner.RequireFullRewrite(pdf, PdfMutationOperation.ModifyAnnotations, readOptions, cancellationToken: cancellationToken);

        var (objects, trailerRaw) = PdfSyntax.ParseObjects(pdf, readOptions, out _, out _, cancellationToken);
        int catalogObjectNumber = FindCatalogObjectNumber(objects, trailerRaw);
        if (catalogObjectNumber == 0) {
            throw new ArgumentException("PDF does not contain a readable catalog.", nameof(pdf));
        }

        int nextObjectNumber = objects.Keys.Count == 0 ? 1 : objects.Keys.Max() + 1;
        PdfReadDocument read = PdfReadDocument.Open(pdf, readOptions, cancellationToken);
        PdfFlattenedContentGrowth.ValidateSourceAppearances(read, cancellationToken);
        var pageNumbers = new Dictionary<int, int>();
        for (int i = 0; i < read.Pages.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            pageNumbers[read.Pages[i].ObjectNumber] = i + 1;
        }
        flattenedCount = FlattenPageVisualAnnotations(
            objects,
            ref nextObjectNumber,
            options,
            pageNumbers,
            readOptions,
            undrawnText,
            out generatedGrowth);
        if (flattenedCount == 0) {
            generatedGrowth = default;
            objectNumberMap = objects.Keys.ToDictionary(number => number, number => number);
            return pdf.ToArray();
        }

        return RewriteAllObjects(objects, catalogObjectNumber, read, out objectNumberMap,
            PdfSourceEncryptionContext.Create(read, cancellationToken), PdfFileAssembler.ParseHeaderVersionOrDefault(PdfSyntax.GetHeaderVersion(pdf)),
            pdf, readOptions, generatedGrowth, cancellationToken);
    }

    private static void ValidateFlattenOptions(PdfAnnotationFlattenOptions? options) {
        if (options?.ObjectNumber <= 0) throw new ArgumentOutOfRangeException(nameof(options), "Annotation object number must be positive.");
        if (options?.PageNumber <= 0) throw new ArgumentOutOfRangeException(nameof(options), "Page number must be positive.");
        if (options?.Subtype != null) Guard.NotNullOrWhiteSpace(options.Subtype, nameof(options.Subtype));
    }

    /// <summary>
    /// Returns a new PDF with supported visual annotations flattened from the current position of a readable stream.
    /// </summary>
    public static byte[] FlattenVisualAnnotations(Stream stream) {
        return FlattenVisualAnnotations(ReadStream(stream));
    }

    /// <summary>
    /// Writes a new PDF with supported visual annotations flattened.
    /// </summary>
    public static void FlattenVisualAnnotations(byte[] pdf, Stream outputStream) {
        WriteOutput(outputStream, FlattenVisualAnnotations(pdf));
    }

    /// <summary>
    /// Writes a new PDF with supported visual annotations flattened from the current position of a readable stream.
    /// </summary>
    public static void FlattenVisualAnnotations(Stream inputStream, Stream outputStream) {
        WriteOutput(outputStream, FlattenVisualAnnotations(inputStream));
    }

    /// <summary>
    /// Writes a new PDF file with supported visual annotations flattened.
    /// </summary>
    public static void FlattenVisualAnnotations(string inputPath, string outputPath) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        string fullOutputPath = ValidateOutputPath(outputPath);
        byte[] bytes = FlattenVisualAnnotations(PdfDocumentSource.FromPath(inputPath, null).Bytes);
        var directory = Path.GetDirectoryName(fullOutputPath);
        if (!string.IsNullOrEmpty(directory)) {
            Directory.CreateDirectory(directory);
        }

        OfficeFileCommit.WriteAllBytes(fullOutputPath, bytes);
    }

    /// <summary>
    /// Reads a PDF file and writes a new PDF with supported visual annotations flattened.
    /// </summary>
    public static void FlattenVisualAnnotations(string inputPath, Stream outputStream) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        ValidateWritableOutputStream(outputStream);
        WriteOutput(outputStream, FlattenVisualAnnotations(PdfDocumentSource.FromPath(inputPath, null).Bytes));
    }

    /// <summary>
    /// Reads a PDF file and returns new PDF bytes with supported visual annotations flattened.
    /// </summary>
    public static byte[] FlattenVisualAnnotationsToBytes(string inputPath) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        return FlattenVisualAnnotations(PdfDocumentSource.FromPath(inputPath, null).Bytes);
    }
}
