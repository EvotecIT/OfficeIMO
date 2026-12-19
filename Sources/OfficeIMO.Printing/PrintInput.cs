using System.IO.Compression;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Xps;

namespace OfficeIMO.Printing;

/// <summary>Converts a document this package does not read itself; supplied by OfficeIMO.Workflows.</summary>
/// <param name="path">File to convert, or null when the document is in <paramref name="content"/>.</param>
/// <param name="content">Document bytes, or null.</param>
/// <param name="cancellationToken">Cancels the conversion.</param>
internal delegate Task<(PdfDocument Document, OfficeConversionReport? Report)> PrintInputConverter(string? path, byte[]? content, CancellationToken cancellationToken);

/// <summary>Where a print request's document comes from and how it becomes a PDF.</summary>
internal sealed class PrintInput {
    internal readonly struct Opened {
        internal Opened(PdfDocument document, OfficeConversionReport? conversion = null, bool isOwned = true) {
            Document = document;
            Conversion = conversion;
            IsOwned = isOwned;
        }
        internal PdfDocument Document { get; }
        internal OfficeConversionReport? Conversion { get; }
        /// <summary>False for the caller's open document, which stays open.</summary>
        internal bool IsOwned { get; }
    }

    private string? _path;
    private Stream? _stream;
    private PdfDocument? _document;
    private Func<CancellationToken, Task<(PdfDocument Document, OfficeConversionReport? Report)>>? _render;

    private PrintInput() { }

    /// <summary>File name shown in the printer queue, when known.</summary>
    internal string? Name { get; private set; }
    /// <summary>Local file the document was read from, so a file printer cannot overwrite it.</summary>
    internal string? Location { get; private set; }
    internal bool IsOpenDocument => _document is not null || _render is not null;
    /// <summary>Converts input that is not PDF or an image. When <see cref="AlwaysConvert"/> is set, the caller named the format and it converts everything.</summary>
    internal PrintInputConverter? Converter { get; private set; }
    internal bool AlwaysConvert { get; private set; }
    /// <summary>Largest input the converter accepts.</summary>
    internal long MaximumConversionBytes { get; private set; } = long.MaxValue;

    internal static PrintInput FromFile(string path) => new() { _path = path, Name = Path.GetFileName(path), Location = path };

    internal static PrintInput FromStream(Stream stream) {
        string? location = stream is FileStream file && Path.IsPathRooted(file.Name) ? file.Name : null;
        return new() { _stream = stream, Location = location, Name = location is null ? null : Path.GetFileName(location) };
    }

    internal static PrintInput FromDocument(PdfDocument document) => new() { _document = document };

    internal static PrintInput FromRenderer(string? location, Func<CancellationToken, Task<(PdfDocument Document, OfficeConversionReport? Report)>> render) =>
        new() { _render = render, Location = location, Name = string.IsNullOrWhiteSpace(location) ? null : Path.GetFileName(location) };

    internal PrintInput WithConverter(PrintInputConverter converter, bool always, long maximumBytes) {
        var copy = (PrintInput)MemberwiseClone();
        copy.Converter = converter;
        copy.AlwaysConvert = always;
        copy.MaximumConversionBytes = maximumBytes;
        return copy;
    }

    /// <summary>Opens the document. Damaged content is reported as an unsupported document; a missing file and an exceeded limit keep their own exceptions.</summary>
    internal async Task<Opened> OpenAsync(string? password, PdfPermissionPolicy permissions, PrintJobOptions limits, CancellationToken token) {
        try {
            return await ReadDocumentAsync(password, permissions, limits, token).ConfigureAwait(false);
        } catch (Exception error) when (error is InvalidDataException or OfficeInvalidFileException) {
            throw new PrinterException(PrinterFailureReason.UnsupportedDocument, error.Message, error);
        }
    }

    private async Task<Opened> ReadDocumentAsync(string? password, PdfPermissionPolicy permissions, PrintJobOptions limits, CancellationToken token) {
        if (password is not null && IsOpenDocument) throw new ArgumentException("PdfPassword applies only to PDF files and streams.");
        if (!OfficeRuntimeCompatibility.IsDefined(permissions)) throw new ArgumentOutOfRangeException(nameof(permissions));
        if (_document is not null) return new Opened(_document, isOwned: false);
        if (_render is not null) {
            (PdfDocument rendered, OfficeConversionReport? findings) = await _render(token).ConfigureAwait(false);
            return new Opened(rendered, findings);
        }

        long maximum = limits.MaxContentBytes;
        if (maximum is <= 0 or > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(limits), "MaxContentBytes must be positive and below 2 GiB.");
        var load = new PdfLoadOptions { Password = password, PermissionPolicy = permissions };
        bool anywhere = Converter is null || Path.GetExtension(Name)?.Equals(".pdf", StringComparison.OrdinalIgnoreCase) == true;
        // The first bytes decide the limit, so a stream that cannot be rewound is not read further than its kind allows.
        byte[]? content = _stream is null ? null : AlwaysConvert
            ? await ReadAsync(_stream, Math.Min(maximum, MaximumConversionBytes), token,
                MaximumConversionBytes <= maximum ? "MaxInputBytes" : "MaxContentBytes").ConfigureAwait(false)
            : await OfficeStreamReader.ReadAllBytesAsync(_stream, token, maximum, HeaderBytes, (prefix, count) => {
                Array.Resize(ref prefix, count);
                return Identify(prefix, anywhere) switch {
                    InputKind.Pdf => load.Limits.MaxInputBytes,
                    InputKind.Image => new ImagePdfExportOptions().MaxEncodedImageBytes,
                    _ when Converter is not null => MaximumConversionBytes,
                    InputKind.Package => maximum,
                    _ => load.Limits.MaxInputBytes
                };
            }).ConfigureAwait(false);
        InputKind kind = AlwaysConvert ? InputKind.Other : Identify(content ?? ReadHeader(_path!), anywhere);
        if (kind == InputKind.Pdf) {
            if (content is null) return new Opened(await PdfDocument.LoadAsync(_path!, load, token).ConfigureAwait(false));
            using var pdf = new MemoryStream(content, writable: false);
            return new Opened(await PdfDocument.LoadAsync(pdf, load, token).ConfigureAwait(false));
        }
        if (password is not null) throw new ArgumentException("PdfPassword applies only to PDF files and streams.");
        if (kind == InputKind.Image) {
            content = await ContentAsync(content, Math.Min(maximum, new ImagePdfExportOptions().MaxEncodedImageBytes), token).ConfigureAwait(false);
            return new Opened(ImagePage(content, limits.MaxPixelsPerImage, token));
        }
        if (Converter is not null) {
            (PdfDocument converted, OfficeConversionReport? report) = await Converter(_path, content, token).ConfigureAwait(false);
            return new Opened(converted, report);
        }
        if (kind == InputKind.Package) {
            content = await ContentAsync(content, maximum, token).ConfigureAwait(false);
            if (IsXps(content)) return new Opened(XpsPages(XpsDocument.Load(content, cancellationToken: token), token));
        }
        throw new PrinterException(PrinterFailureReason.UnsupportedDocument, (Name is null ? "The document" : "'" + Name + "'")
            + " is not a PDF, XPS, PNG or JPEG file. Reference the OfficeIMO.Workflows package and call WithConversion() on the request to print other formats.");
    }

    private enum InputKind { Other, Pdf, Image, Package }

    /// <param name="header">First bytes of the document.</param>
    /// <param name="anywhere">Accepts a PDF header after other bytes, as some producers write; a text document that only mentions one must be converted instead.</param>
    private static InputKind Identify(byte[] header, bool anywhere) {
        // Image metadata and package entries can mention a PDF header, so their own signatures decide first.
        if (StartsWith(header, 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A) || StartsWith(header, 0xFF, 0xD8, 0xFF)) return InputKind.Image;
        if (StartsWith(header, 0x50, 0x4B, 0x03, 0x04)) return InputKind.Package;
        int window = Math.Min(header.Length, HeaderBytes) - 5;
        for (int index = 0; index <= window; index++)
            if (header[index] == '%' && header[index + 1] == 'P' && header[index + 2] == 'D' && header[index + 3] == 'F' && header[index + 4] == '-'
                && (anywhere || IsLeadingPadding(header, index))) return InputKind.Pdf;
        return InputKind.Other;
    }

    private const int HeaderBytes = 1024;

    private static bool IsLeadingPadding(byte[] header, int length) {
        for (int index = 0; index < length; index++)
            if (header[index] is not (0xEF or 0xBB or 0xBF or 0 or 9 or 10 or 12 or 13 or 32)) return false;
        return true;
    }

    private static bool StartsWith(byte[] data, params byte[] prefix) {
        if (data.Length < prefix.Length) return false;
        for (int index = 0; index < prefix.Length; index++) if (data[index] != prefix[index]) return false;
        return true;
    }

    private static byte[] ReadHeader(string path) {
        using FileStream file = File.OpenRead(path);
        var buffer = new byte[HeaderBytes];
        int total = 0, read;
        while (total < buffer.Length && (read = file.Read(buffer, total, buffer.Length - total)) > 0) total += read;
        Array.Resize(ref buffer, total);
        return buffer;
    }

    private async Task<byte[]> ContentAsync(byte[]? content, long maximum, CancellationToken token) {
        if (content is not null) return content.LongLength <= maximum ? content : throw TooLarge(maximum);
        using FileStream file = File.OpenRead(_path!);
        return await ReadAsync(file, maximum, token).ConfigureAwait(false);
    }

    private static async Task<byte[]> ReadAsync(Stream stream, long maximum, CancellationToken token,
        string limitName = "MaxContentBytes") {
        try { return await OfficeStreamReader.ReadAllBytesAsync(stream, token, maximum).ConfigureAwait(false); }
        catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) { throw TooLarge(maximum, exception, limitName); }
    }

    private static OfficeLimitExceededException TooLarge(long maximum, Exception? innerException = null,
        string limitName = "MaxContentBytes") => new("printing", limitName, maximum, innerException: innerException,
        message: $"The document exceeds the print content limit of {maximum} bytes.");

    private static PdfDocument ImagePage(byte[] bytes, long maximumPixels, CancellationToken token) {
        if (!OfficeImageReader.TryIdentifyByContent(bytes, null, out var info) || info.Format is not (OfficeImageFormat.Jpeg or OfficeImageFormat.Png))
            throw new InvalidDataException("The PNG or JPEG image is damaged.");
        if ((long)info.Width * info.Height > maximumPixels) throw new OfficeLimitExceededException("printing", "MaxPixelsPerImage", maximumPixels, message: "The image exceeds the print pixel limit.");
        return PdfDocument.CreateFromImages([new PdfImageDocumentSource(bytes)], new ImagePdfExportOptions(), token);
    }

    /// <summary>XPS and OpenXPS packages name their fixed representation in the package relationships.</summary>
    private static bool IsXps(byte[] content) {
        try {
            using var archive = new ZipArchive(new MemoryStream(content, writable: false), ZipArchiveMode.Read);
            // Relationship parts may be stored in interleaved pieces, so the fixed-document sequence also identifies the package.
            foreach (ZipArchiveEntry entry in archive.Entries) {
                if (entry.FullName.EndsWith(".fdseq", StringComparison.OrdinalIgnoreCase)) return true;
                if (!entry.FullName.Equals("_rels/.rels", StringComparison.OrdinalIgnoreCase) || entry.Length > 1024 * 1024) continue;
                using var reader = new StreamReader(entry.Open());
                if (reader.ReadToEnd().IndexOf("/fixedrepresentation", StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
        } catch (InvalidDataException) {
        }
        return false;
    }

    /// <summary>Draws each XPS page at its own size. Only what prints is carried over: paint and outlined text, not links or structure.</summary>
    private static PdfDocument XpsPages(XpsDocument document, CancellationToken token) {
        if (document.Pages.Count == 0) throw new InvalidDataException("The XPS document has no pages.");
        PdfDocument pdf = PdfDocument.CreateForImportedLayout();
        pdf.Compose(builder => {
            foreach (XpsPage source in document.Pages) {
                token.ThrowIfCancellationRequested();
                OfficeDrawing drawing = source.ToDrawing(token);
                OfficeLength width = source.Width, height = source.Height;
                builder.Page(page => page.Size(width, height).Margin(OfficeLength.Zero).Canvas(canvas => {
                    if (drawing.Elements.Count > 0) canvas.Drawing(drawing, OfficeLength.Zero, OfficeLength.Zero, width, height);
                }));
            }
        });
        return PdfDocument.LoadOwned(pdf.ToBytes());
    }
}
