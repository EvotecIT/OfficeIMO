using System.Globalization;

namespace OfficeIMO.Pdf;

/// <summary>
/// Provides first-party page extraction and simple splitting for PDFs that can be parsed by OfficeIMO.Pdf.
/// </summary>
internal static partial class PdfPageExtractor {
    /// <summary>
    /// Creates a new PDF containing the selected one-based page numbers in the requested order.
    /// </summary>
    public static byte[] ExtractPages(byte[] pdf, params int[] pageNumbers) {
        return ExtractPages(pdf, (IEnumerable<int>)pageNumbers);
    }

    /// <summary>
    /// Creates a new PDF containing the selected one-based page numbers in the requested order from the current position of a readable stream.
    /// </summary>
    public static byte[] ExtractPages(Stream stream, params int[] pageNumbers) {
        return ExtractPages(stream, (IEnumerable<int>)pageNumbers);
    }

    /// <summary>
    /// Creates a new PDF containing the selected one-based page numbers in the requested order.
    /// </summary>
    public static byte[] ExtractPages(byte[] pdf, IEnumerable<int> pageNumbers) {
        return ExtractPages(pdf, pageNumbers, options: null);
    }

    /// <summary>
    /// Creates a new PDF containing the selected one-based page numbers in the requested order, using read options for password-protected sources.
    /// </summary>
    public static byte[] ExtractPages(byte[] pdf, PdfLoadOptions? options, params int[] pageNumbers) {
        return ExtractPages(pdf, pageNumbers, options);
    }

    /// <summary>
    /// Creates a new PDF containing the selected one-based page numbers in the requested order, using read options for password-protected sources.
    /// </summary>
    internal static byte[] ExtractPages(byte[] pdf, IEnumerable<int> pageNumbers, PdfLoadOptions? options, Func<PdfReadDocument>? documentFactory = null,
        ICollection<string>? report = null) {
        return ExtractPagesCore(pdf, pageNumbers, options, maximumOutputBytes: null, documentFactory, report, CancellationToken.None);
    }

    /// <summary>Extracts selected pages with cooperative cancellation through parsing and serialization.</summary>
    internal static byte[] ExtractPages(
        byte[] pdf,
        IEnumerable<int> pageNumbers,
        PdfLoadOptions? options,
        Func<PdfReadDocument>? documentFactory,
        CancellationToken cancellationToken) =>
        ExtractPagesCore(pdf, pageNumbers, options, maximumOutputBytes: null, documentFactory, report: null, cancellationToken);

    /// <summary>Extracts selected pages, recording navigation the output cannot keep in <paramref name="report"/>.</summary>
    internal static byte[] ExtractPages(
        byte[] pdf,
        IEnumerable<int> pageNumbers,
        PdfLoadOptions? options,
        Func<PdfReadDocument>? documentFactory,
        ICollection<string>? report,
        CancellationToken cancellationToken) =>
        ExtractPagesCore(pdf, pageNumbers, options, maximumOutputBytes: null, documentFactory, report, cancellationToken);

    internal static byte[] ExtractPages(
        byte[] pdf,
        IEnumerable<int> pageNumbers,
        PdfLoadOptions? options,
        long maximumOutputBytes,
        Func<PdfReadDocument>? documentFactory = null,
        ICollection<string>? report = null,
        CancellationToken cancellationToken = default) {
        Guard.Positive(maximumOutputBytes, nameof(maximumOutputBytes));
        return ExtractPagesCore(pdf, pageNumbers, options, maximumOutputBytes, documentFactory, report, cancellationToken);
    }

    private static byte[] ExtractPagesCore(
        byte[] pdf,
        IEnumerable<int> pageNumbers,
        PdfLoadOptions? options,
        long? maximumOutputBytes,
        Func<PdfReadDocument>? documentFactory,
        ICollection<string>? report,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(pageNumbers, nameof(pageNumbers));

        int[] selected = CapturePageNumbers(pageNumbers, cancellationToken);
        return new ExtractionSession(pdf, options, documentFactory, cancellationToken).Extract(selected, maximumOutputBytes, report);
    }

    internal static int[] CapturePageNumbers(IEnumerable<int> pageNumbers, CancellationToken cancellationToken) {
        var selectedPages = new List<int>();
        foreach (int pageNumber in pageNumbers) {
            cancellationToken.ThrowIfCancellationRequested();
            selectedPages.Add(pageNumber);
        }
        var selected = new int[selectedPages.Count];
        for (int index = 0; index < selected.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            selected[index] = selectedPages[index];
        }
        if (selected.Length == 0) {
            throw new ArgumentException("At least one page number must be specified.", nameof(pageNumbers));
        }

        return selected;
    }

    /// <summary>
    /// Creates a new PDF containing the selected one-based page numbers in the requested order from the current position of a readable stream.
    /// </summary>
    public static byte[] ExtractPages(Stream stream, IEnumerable<int> pageNumbers) {
        return ExtractPages(stream, pageNumbers, options: null, CancellationToken.None);
    }

    /// <summary>Extracts selected pages from the current stream position with cooperative cancellation.</summary>
    internal static byte[] ExtractPages(
        Stream stream,
        IEnumerable<int> pageNumbers,
        PdfLoadOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNull(pageNumbers, nameof(pageNumbers));
        byte[] pdf = ReadStream(stream, nameof(stream), options, cancellationToken);
        return ExtractPages(pdf, pageNumbers, options, documentFactory: null, cancellationToken);
    }

    /// <summary>Writes selected pages only after the source has been read and extraction has completed.</summary>
    internal static void ExtractPages(
        Stream inputStream,
        Stream outputStream,
        IEnumerable<int> pageNumbers,
        PdfLoadOptions? options,
        CancellationToken cancellationToken) {
        ValidateWritableOutputStream(outputStream);
        byte[] output = ExtractPages(inputStream, pageNumbers, options, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        WriteOutput(outputStream, output, cancellationToken);
    }

    /// <summary>
    /// Writes a new PDF containing the selected one-based page numbers to <paramref name="outputStream"/>.
    /// </summary>
    public static void ExtractPages(byte[] pdf, Stream outputStream, params int[] pageNumbers) {
        WriteOutput(outputStream, ExtractPages(pdf, pageNumbers));
    }

    /// <summary>
    /// Writes a new PDF containing the selected one-based page numbers from the current position of a readable stream to <paramref name="outputStream"/>.
    /// </summary>
    public static void ExtractPages(Stream inputStream, Stream outputStream, params int[] pageNumbers) {
        ExtractPages(inputStream, outputStream, pageNumbers, options: null, CancellationToken.None);
    }

    /// <summary>
    /// Creates a new PDF containing the inclusive one-based page range.
    /// </summary>
    public static byte[] ExtractPageRange(byte[] pdf, int firstPage, int lastPage) {
        if (firstPage > lastPage) {
            throw new ArgumentOutOfRangeException(nameof(lastPage), "Last page must be greater than or equal to first page.");
        }

        return ExtractPages(pdf, Enumerable.Range(firstPage, lastPage - firstPage + 1));
    }

    /// <summary>
    /// Creates a new PDF containing the inclusive one-based page range.
    /// </summary>
    public static byte[] ExtractPageRange(byte[] pdf, PdfPageRange pageRange) {
        return ExtractPages(pdf, pageRange.ToPageNumbers());
    }

    /// <summary>
    /// Creates a new PDF containing the inclusive one-based page range from the current position of a readable stream.
    /// </summary>
    public static byte[] ExtractPageRange(Stream stream, int firstPage, int lastPage) {
        return ExtractPageRange(ReadStream(stream, nameof(stream)), firstPage, lastPage);
    }

    /// <summary>
    /// Creates a new PDF containing the inclusive one-based page range from the current position of a readable stream.
    /// </summary>
    public static byte[] ExtractPageRange(Stream stream, PdfPageRange pageRange) {
        return ExtractPageRange(ReadStream(stream, nameof(stream)), pageRange);
    }

    /// <summary>
    /// Writes a new PDF containing the inclusive one-based page range to <paramref name="outputStream"/>.
    /// </summary>
    public static void ExtractPageRange(byte[] pdf, Stream outputStream, int firstPage, int lastPage) {
        WriteOutput(outputStream, ExtractPageRange(pdf, firstPage, lastPage));
    }

    /// <summary>
    /// Writes a new PDF containing the inclusive one-based page range to <paramref name="outputStream"/>.
    /// </summary>
    public static void ExtractPageRange(byte[] pdf, Stream outputStream, PdfPageRange pageRange) {
        WriteOutput(outputStream, ExtractPageRange(pdf, pageRange));
    }

    /// <summary>
    /// Writes a new PDF containing the inclusive one-based page range from the current position of a readable stream to <paramref name="outputStream"/>.
    /// </summary>
    public static void ExtractPageRange(Stream inputStream, Stream outputStream, int firstPage, int lastPage) {
        WriteOutput(outputStream, ExtractPageRange(inputStream, firstPage, lastPage));
    }

    /// <summary>
    /// Writes a new PDF containing the inclusive one-based page range from the current position of a readable stream to <paramref name="outputStream"/>.
    /// </summary>
    public static void ExtractPageRange(Stream inputStream, Stream outputStream, PdfPageRange pageRange) {
        WriteOutput(outputStream, ExtractPageRange(inputStream, pageRange));
    }

    /// <summary>
    /// Writes a new PDF containing the inclusive one-based page range.
    /// </summary>
    public static void ExtractPageRange(string inputPath, string outputPath, int firstPage, int lastPage) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        Guard.NotNull(outputPath, nameof(outputPath));

        string fullOutputPath = ValidateOutputPath(outputPath);
        var bytes = ExtractPageRange(ReadPath(inputPath), firstPage, lastPage);
        WriteOutput(fullOutputPath, bytes);
    }

    /// <summary>
    /// Writes a new PDF containing the inclusive one-based page range from a file path to <paramref name="outputStream"/>.
    /// </summary>
    public static void ExtractPageRange(string inputPath, Stream outputStream, int firstPage, int lastPage) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        ValidateWritableOutputStream(outputStream);

        var bytes = ExtractPageRange(ReadPath(inputPath), firstPage, lastPage);
        WriteOutput(outputStream, bytes);
    }

    /// <summary>
    /// Writes a new PDF containing the inclusive one-based page range.
    /// </summary>
    public static void ExtractPageRange(string inputPath, string outputPath, PdfPageRange pageRange) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        Guard.NotNull(outputPath, nameof(outputPath));

        string fullOutputPath = ValidateOutputPath(outputPath);
        var bytes = ExtractPageRange(ReadPath(inputPath), pageRange);
        WriteOutput(fullOutputPath, bytes);
    }

    /// <summary>
    /// Writes a new PDF containing the inclusive one-based page range from a file path to <paramref name="outputStream"/>.
    /// </summary>
    public static void ExtractPageRange(string inputPath, Stream outputStream, PdfPageRange pageRange) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        ValidateWritableOutputStream(outputStream);

        var bytes = ExtractPageRange(ReadPath(inputPath), pageRange);
        WriteOutput(outputStream, bytes);
    }

    /// <summary>
    /// Creates a new PDF containing the inclusive one-based page range from a file path.
    /// </summary>
    public static byte[] ExtractPageRange(string inputPath, int firstPage, int lastPage) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        return ExtractPageRange(ReadPath(inputPath), firstPage, lastPage);
    }

    /// <summary>
    /// Creates a new PDF containing the inclusive one-based page range from a file path.
    /// </summary>
    public static byte[] ExtractPageRange(string inputPath, PdfPageRange pageRange) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        return ExtractPageRange(ReadPath(inputPath), pageRange);
    }

    /// <summary>
    /// Creates a new PDF containing the supplied inclusive one-based page ranges in caller order.
    /// </summary>
    public static byte[] ExtractPageRanges(byte[] pdf, params PdfPageRange[] pageRanges) {
        return ExtractPageRanges(pdf, (IEnumerable<PdfPageRange>)pageRanges);
    }

    /// <summary>
    /// Creates a new PDF containing the supplied inclusive one-based page ranges in caller order.
    /// </summary>
    public static byte[] ExtractPageRanges(byte[] pdf, IEnumerable<PdfPageRange> pageRanges) {
        return ExtractPageRanges(pdf, pageRanges, options: null);
    }

    /// <summary>
    /// Creates a new PDF containing the supplied inclusive one-based page ranges in caller order, using read options for password-protected sources.
    /// </summary>
    public static byte[] ExtractPageRanges(byte[] pdf, PdfLoadOptions? options, params PdfPageRange[] pageRanges) {
        return ExtractPageRanges(pdf, (IEnumerable<PdfPageRange>)pageRanges, options);
    }

    /// <summary>
    /// Creates a new PDF containing the supplied inclusive one-based page ranges in caller order, using read options for password-protected sources.
    /// </summary>
    internal static byte[] ExtractPageRanges(byte[] pdf, IEnumerable<PdfPageRange> pageRanges, PdfLoadOptions? options, Func<PdfReadDocument>? documentFactory = null,
        ICollection<string>? report = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(pageRanges, nameof(pageRanges));

        var ranges = CaptureRanges(pageRanges, cancellationToken);
        if (ranges.Length == 0) {
            throw new ArgumentException("At least one page range must be specified.", nameof(pageRanges));
        }

        return new ExtractionSession(pdf, options, documentFactory, cancellationToken).Extract(ranges, report);
    }

    /// <summary>
    /// Creates a new PDF containing the supplied inclusive one-based page ranges in caller order from the current position of a readable stream.
    /// </summary>
    public static byte[] ExtractPageRanges(Stream stream, params PdfPageRange[] pageRanges) {
        return ExtractPageRanges(ReadStream(stream, nameof(stream)), pageRanges);
    }

    /// <summary>
    /// Creates a new PDF containing the supplied inclusive one-based page ranges in caller order from the current position of a readable stream.
    /// </summary>
    public static byte[] ExtractPageRanges(Stream stream, IEnumerable<PdfPageRange> pageRanges, PdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(pageRanges, nameof(pageRanges));
        return ExtractPageRanges(ReadStream(stream, nameof(stream), options, cancellationToken), pageRanges, options, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Writes a new PDF containing the supplied inclusive one-based page ranges in caller order to <paramref name="outputStream"/>.
    /// </summary>
    public static void ExtractPageRanges(byte[] pdf, Stream outputStream, params PdfPageRange[] pageRanges) {
        WriteOutput(outputStream, ExtractPageRanges(pdf, pageRanges));
    }

    /// <summary>
    /// Writes a new PDF containing the supplied inclusive one-based page ranges in caller order from the current position of a readable stream to <paramref name="outputStream"/>.
    /// </summary>
    public static void ExtractPageRanges(Stream inputStream, Stream outputStream, params PdfPageRange[] pageRanges) {
        WriteOutput(outputStream, ExtractPageRanges(inputStream, pageRanges));
    }

    /// <summary>
    /// Writes a new PDF containing the supplied inclusive one-based page ranges in caller order.
    /// </summary>
    public static void ExtractPageRanges(string inputPath, string outputPath, params PdfPageRange[] pageRanges) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        Guard.NotNull(outputPath, nameof(outputPath));

        string fullOutputPath = ValidateOutputPath(outputPath);
        var bytes = ExtractPageRanges(ReadPath(inputPath), pageRanges);
        WriteOutput(fullOutputPath, bytes);
    }

    /// <summary>
    /// Writes a new PDF containing the supplied inclusive one-based page ranges from a file path to <paramref name="outputStream"/>.
    /// </summary>
    public static void ExtractPageRanges(string inputPath, Stream outputStream, params PdfPageRange[] pageRanges) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        ValidateWritableOutputStream(outputStream);

        var bytes = ExtractPageRanges(ReadPath(inputPath), pageRanges);
        WriteOutput(outputStream, bytes);
    }

    /// <summary>
    /// Creates a new PDF containing the supplied inclusive one-based page ranges in caller order from a file path.
    /// </summary>
    public static byte[] ExtractPageRanges(string inputPath, params PdfPageRange[] pageRanges) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        return ExtractPageRanges(ReadPath(inputPath), pageRanges);
    }

    /// <summary>
    /// Splits a PDF into one single-page PDF per source page.
    /// </summary>
    public static IReadOnlyList<byte[]> SplitPages(byte[] pdf) {
        return SplitPages(pdf, options: null);
    }

    /// <summary>
    /// Splits a PDF into one single-page PDF per source page, using read options for password-protected sources.
    /// </summary>
    internal static IReadOnlyList<byte[]> SplitPages(byte[] pdf, PdfLoadOptions? options, Func<PdfReadDocument>? documentFactory = null,
        List<IReadOnlyList<string>>? reports = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(pdf, nameof(pdf));
        var source = new ExtractionSession(pdf, options, documentFactory, cancellationToken);
        var result = new List<byte[]>(source.PageCount);

        for (int page = 1; page <= source.PageCount; page++) {
            cancellationToken.ThrowIfCancellationRequested();
            var report = reports is null ? null : new List<string>();
            result.Add(source.SplitPart(new[] { page }, report: report));
            if (report is not null) reports!.Add(report);
        }

        return result;
    }

    /// <summary>
    /// Splits a PDF into one single-page PDF per source page from the current position of a readable stream.
    /// </summary>
    public static IReadOnlyList<byte[]> SplitPages(Stream stream) => SplitPages(stream, options: null, CancellationToken.None);

    /// <summary>Splits remaining stream content under caller-selected read limits with cooperative cancellation.</summary>
    internal static IReadOnlyList<byte[]> SplitPages(Stream stream, PdfLoadOptions? options, CancellationToken cancellationToken) {
        return SplitPages(ReadStream(stream, nameof(stream), options, cancellationToken), options, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Splits a PDF into one output PDF per inclusive one-based page range.
    /// </summary>
    public static IReadOnlyList<byte[]> SplitPageRanges(byte[] pdf, params PdfPageRange[] pageRanges) {
        return SplitPageRanges(pdf, (IEnumerable<PdfPageRange>)pageRanges);
    }

    /// <summary>
    /// Splits a PDF into one output PDF per inclusive one-based page range.
    /// </summary>
    public static IReadOnlyList<byte[]> SplitPageRanges(byte[] pdf, IEnumerable<PdfPageRange> pageRanges) {
        return SplitPageRanges(pdf, pageRanges, options: null);
    }

    /// <summary>
    /// Splits a PDF into one output PDF per inclusive one-based page range, using read options for password-protected sources.
    /// </summary>
    public static IReadOnlyList<byte[]> SplitPageRanges(byte[] pdf, PdfLoadOptions? options, params PdfPageRange[] pageRanges) {
        return SplitPageRanges(pdf, (IEnumerable<PdfPageRange>)pageRanges, options);
    }

    /// <summary>
    /// Splits a PDF into one output PDF per inclusive one-based page range, using read options for password-protected sources.
    /// </summary>
    internal static IReadOnlyList<byte[]> SplitPageRanges(byte[] pdf, IEnumerable<PdfPageRange> pageRanges, PdfLoadOptions? options, Func<PdfReadDocument>? documentFactory = null,
        List<IReadOnlyList<string>>? reports = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(pageRanges, nameof(pageRanges));

        var ranges = CaptureRanges(pageRanges, cancellationToken);
        if (ranges.Length == 0) {
            throw new ArgumentException("At least one page range must be specified.", nameof(pageRanges));
        }

        var source = new ExtractionSession(pdf, options, documentFactory, cancellationToken);
        ValidatePageRanges(ranges, source.PageCount, nameof(pageRanges), cancellationToken);
        var result = new List<byte[]>(ranges.Length);

        foreach (var range in ranges) {
            cancellationToken.ThrowIfCancellationRequested();
            var report = reports is null ? null : new List<string>();
            result.Add(source.SplitPart(new[] { range }, report));
            if (report is not null) reports!.Add(report);
        }

        return result;
    }

    /// <summary>
    /// Splits a PDF from the current position of a readable stream into one output PDF per inclusive one-based page range.
    /// </summary>
    public static IReadOnlyList<byte[]> SplitPageRanges(Stream stream, params PdfPageRange[] pageRanges) {
        return SplitPageRanges(stream, (IEnumerable<PdfPageRange>)pageRanges);
    }

    /// <summary>
    /// Splits a PDF from the current position of a readable stream into one output PDF per inclusive one-based page range.
    /// </summary>
    public static IReadOnlyList<byte[]> SplitPageRanges(Stream stream, IEnumerable<PdfPageRange> pageRanges, PdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(pageRanges, nameof(pageRanges));
        return SplitPageRanges(ReadStream(stream, nameof(stream), options, cancellationToken), pageRanges, options, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Splits a PDF into one single-page PDF per source page and writes the files to <paramref name="outputDirectory"/>.
    /// </summary>
    public static IReadOnlyList<string> SplitPages(string inputPath, string outputDirectory) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        Guard.NotNull(outputDirectory, nameof(outputDirectory));

        string fullOutputDirectory = ValidateOutputDirectory(outputDirectory);
        var pages = SplitPages(ReadPath(inputPath));
        string baseName = Path.GetFileNameWithoutExtension(inputPath);
        return WriteSplitPages(pages, fullOutputDirectory, baseName);
    }

    /// <summary>
    /// Splits a PDF from a file path into one single-page PDF per source page.
    /// </summary>
    public static IReadOnlyList<byte[]> SplitPages(string inputPath) => SplitPages(inputPath, options: null, CancellationToken.None);

    /// <summary>Splits a bounded file snapshot under caller-selected limits with cooperative cancellation.</summary>
    internal static IReadOnlyList<byte[]> SplitPages(string inputPath, PdfLoadOptions? options, CancellationToken cancellationToken) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        return SplitPages(ReadPath(inputPath, options, cancellationToken), options, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Splits a PDF from a file path into one output PDF per inclusive one-based page range.
    /// </summary>
    public static IReadOnlyList<byte[]> SplitPageRanges(string inputPath, params PdfPageRange[] pageRanges) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        var ranges = ValidatePageRangeArguments(pageRanges, nameof(pageRanges));
        return SplitPageRanges(ReadPath(inputPath), ranges);
    }

    /// <summary>
    /// Splits a PDF from the current position of a readable stream and writes one single-page PDF per source page.
    /// </summary>
    public static IReadOnlyList<string> SplitPages(Stream stream, string outputDirectory, string baseName = "page") {
        Guard.NotNull(outputDirectory, nameof(outputDirectory));

        string fullOutputDirectory = ValidateOutputDirectory(outputDirectory);
        var pages = SplitPages(stream);
        return WriteSplitPages(pages, fullOutputDirectory, baseName);
    }

    /// <summary>
    /// Splits a PDF from a file path into one output PDF per inclusive one-based page range and writes the files to <paramref name="outputDirectory"/>.
    /// </summary>
    public static IReadOnlyList<string> SplitPageRanges(string inputPath, string outputDirectory, params PdfPageRange[] pageRanges) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        Guard.NotNull(outputDirectory, nameof(outputDirectory));

        var ranges = ValidatePageRangeArguments(pageRanges, nameof(pageRanges));
        string fullOutputDirectory = ValidateOutputDirectory(outputDirectory);
        var pages = SplitPageRanges(ReadPath(inputPath), ranges);
        string baseName = Path.GetFileNameWithoutExtension(inputPath);
        return WriteSplitPageRanges(pages, fullOutputDirectory, baseName, ranges);
    }

    /// <summary>
    /// Splits a PDF from the current position of a readable stream into one output PDF per inclusive one-based page range and writes the files to <paramref name="outputDirectory"/>.
    /// </summary>
    public static IReadOnlyList<string> SplitPageRanges(Stream stream, string outputDirectory, string baseName, params PdfPageRange[] pageRanges) {
        Guard.NotNull(outputDirectory, nameof(outputDirectory));

        var ranges = ValidatePageRangeArguments(pageRanges, nameof(pageRanges));
        string fullOutputDirectory = ValidateOutputDirectory(outputDirectory);
        var pages = SplitPageRanges(stream, ranges);
        return WriteSplitPageRanges(pages, fullOutputDirectory, baseName, ranges);
    }

    /// <summary>
    /// Writes a new PDF containing the selected one-based page numbers.
    /// </summary>
    public static void ExtractPages(string inputPath, string outputPath, params int[] pageNumbers) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        Guard.NotNull(outputPath, nameof(outputPath));

        string fullOutputPath = ValidateOutputPath(outputPath);
        var bytes = ExtractPages(ReadPath(inputPath), pageNumbers);
        WriteOutput(fullOutputPath, bytes);
    }

    /// <summary>
    /// Writes a new PDF containing the selected one-based page numbers from a file path to <paramref name="outputStream"/>.
    /// </summary>
    public static void ExtractPages(string inputPath, Stream outputStream, params int[] pageNumbers) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        ValidateWritableOutputStream(outputStream);

        var bytes = ExtractPages(ReadPath(inputPath), pageNumbers);
        WriteOutput(outputStream, bytes);
    }

    /// <summary>
    /// Creates a new PDF containing the selected one-based page numbers from a file path.
    /// </summary>
    public static byte[] ExtractPages(string inputPath, params int[] pageNumbers) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        return ExtractPages(ReadPath(inputPath), pageNumbers);
    }

}
