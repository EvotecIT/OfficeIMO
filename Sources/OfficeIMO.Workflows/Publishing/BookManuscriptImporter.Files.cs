using OfficeIMO.Epub;
using OfficeIMO.Core.Internal;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Word;

namespace OfficeIMO.Workflows;

public static partial class BookManuscriptImporter {
    /// <summary>Creates a bounded resolver for assets inside a local manuscript's physical parent directory.</summary>
    /// <remarks>The host must have permission to read these local files. Other locations and network requests are rejected.</remarks>
    public static HtmlRenderResourceResolver CreateLocalResourceResolver(string manuscriptPath, long maxResourceBytes = 10L * 1024 * 1024) =>
        OfficeHtmlResourceResolver.CreateResolver(manuscriptPath, maxResourceBytes);

    /// <summary>
    /// Loads a local DOCX, Markdown, HTML, TXT, RTF or ODT manuscript as an EPUB publication. Assets resolve only within the
    /// file's physical parent directory unless <see cref="EpubManuscriptOptions.ResourceResolver"/> is set, and the file name is the
    /// fallback title.
    /// </summary>
    /// <exception cref="OfficeConversionException"><see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/> and the report lists lost content.</exception>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static async Task<OfficeConversionResult<EpubPublication, EpubManuscriptReport>> LoadAsync(string path, EpubManuscriptOptions? options = null,
        CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        if ((path == null || string.IsNullOrWhiteSpace(path))) throw new ArgumentException("A manuscript path is required.", nameof(path));
        string fullPath = Path.GetFullPath(path);
        string extension = RequireExtension(fullPath, nameof(path));
        var operation = (options ?? new EpubManuscriptOptions()).Snapshot();
        operation.ResourceResolver ??= OfficeHtmlResourceResolver.CreateResolver(fullPath, operation.MaxResourceBytes);
        HtmlLoadOptions htmlOptions = operation.HtmlLoad ?? new HtmlLoadOptions { ResourceUrlPolicy = OfficeHtmlResourceResolver.CreateResourcePolicy() };
        htmlOptions.BaseUri ??= new Uri(fullPath);
        byte[] bytes = OfficeWorkflowInputReader.ReadAllBytes(fullPath, operation.MaxInputBytes, cancellationToken);
        using var stream = new MemoryStream(bytes, false);
        return Complete(await ImportStreamAsync(stream, extension, operation, htmlOptions, Path.GetFileNameWithoutExtension(fullPath),
            forWrite: false, cancellationToken).ConfigureAwait(false), operation);
    }

    /// <summary>
    /// Loads a DOCX, Markdown, HTML, TXT, RTF or ODT manuscript from a stream, reading from its current position and leaving it open.
    /// The extension of <paramref name="sourceName"/> selects the format. No files are opened and no assets resolve unless
    /// <see cref="EpubManuscriptOptions.ResourceResolver"/> and <see cref="EpubManuscriptOptions.HtmlLoad"/> say how.
    /// </summary>
    /// <exception cref="OfficeConversionException"><see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/> and the report lists lost content.</exception>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static async Task<OfficeConversionResult<EpubPublication, EpubManuscriptReport>> LoadAsync(Stream stream, string sourceName,
        EpubManuscriptOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        ArgumentNullException.ThrowIfNull(stream);
        string extension = RequireExtension(sourceName, nameof(sourceName));
        var operation = (options ?? new EpubManuscriptOptions()).Snapshot();
        byte[] bytes = OfficeWorkflowInputReader.ReadAllBytes(stream, Path.GetFileName(sourceName), operation.MaxInputBytes, cancellationToken);
        using var snapshot = new MemoryStream(bytes, false);
        return Complete(await ImportStreamAsync(snapshot, extension, operation, operation.HtmlLoad, null, forWrite: false,
            cancellationToken).ConfigureAwait(false), operation);
    }

    private static string RequireExtension(string? name, string parameterName) {
        if (name == null || string.IsNullOrWhiteSpace(name)) throw new ArgumentException("A manuscript name with an extension is required.", parameterName);
        string extension = Path.GetExtension(name).ToLowerInvariant();
        if (extension is not ".docx" and not ".md" and not ".markdown" and not ".html" and not ".htm"
            and not ".txt" and not ".rtf" and not ".odt")
            throw new NotSupportedException("Manuscripts load from DOCX, Markdown, HTML, TXT, RTF and ODT sources.");
        return extension;
    }

    internal static OfficeConversionResult<EpubPublication, EpubManuscriptReport> Complete(EpubManuscriptResult result, EpubManuscriptOptions options) {
        if (options.LossPolicy == OfficeLossPolicy.Fail) {
            try { result.Report.ThrowIfLoss(); } catch { result.Publication.Dispose(); throw; }
        }
        return result.ToConversionResult();
    }

    private const long MaximumManuscriptBytes = 64L * 1024 * 1024;

    internal static async Task<EpubManuscriptResult> ImportStreamAsync(Stream stream, string extension, EpubManuscriptOptions options,
        HtmlLoadOptions? htmlOptions, string? fallbackTitle, bool forWrite, CancellationToken cancellationToken,
        long maximumXmlCharactersInPart = 16L * 1024 * 1024,
        OfficeWorkflowRouteOptions? routeSettings = null, string? sourcePassword = null, bool includeWordShellStyles = true) {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentNullException.ThrowIfNull(options);
        ArgumentException.ThrowIfNullOrWhiteSpace(extension);
        if (!stream.CanRead || !stream.CanSeek)
            throw new ArgumentException("The manuscript reader requires a captured seekable input.", nameof(stream));
        if (stream.Length - stream.Position > MaximumManuscriptBytes) throw new InvalidDataException("The manuscript snapshot exceeds 64 MiB.");
        extension = "." + extension.TrimStart('.').ToLowerInvariant();
        var operation = options.Snapshot();
        cancellationToken.ThrowIfCancellationRequested();
        if (extension == ".docx") {
            var package = OfficePackageSecurityOptions.SecureDefaults;
            package.MaxPackageBytes = 64L * 1024 * 1024;
            package.MaxPartCount = 2048;
            package.MaxPartUncompressedBytes = 32L * 1024 * 1024;
            package.MaxTotalUncompressedBytes = 128L * 1024 * 1024;
            package.MaxXmlCharactersInPart = Math.Min(maximumXmlCharactersInPart, 16L * 1024 * 1024);
            package.Macros = package.ActiveX = OfficePackageContentPolicy.Reject;
            using WordDocument document = WordDocument.Load(stream, new WordLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly,
                MaxInputBytes = MaximumManuscriptBytes, PackageSecurity = package,
                PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = package.MaxXmlCharactersInPart } });
            if (!forWrite && string.IsNullOrWhiteSpace(document.Properties.Title)) operation.Title ??= fallbackTitle;
            return await ImportWordCoreAsync(document, operation, htmlOptions, forWrite ? fallbackTitle ?? "Book" : null,
                cancellationToken, includeWordShellStyles).ConfigureAwait(false);
        }
        if (extension is ".txt" or ".rtf" or ".odt")
            return await ImportOtherManuscriptAsync(stream, extension, operation, htmlOptions, fallbackTitle, forWrite,
                maximumXmlCharactersInPart, routeSettings, sourcePassword, cancellationToken).ConfigureAwait(false);
        if (extension is ".md" or ".markdown") {
            using var reader = new StreamReader(stream, new System.Text.UTF8Encoding(false, true), detectEncodingFromByteOrderMarks: true);
            string markdown;
            try {
                markdown = await reader.ReadToEndAsync(cancellationToken).ConfigureAwait(false);
            } catch (System.Text.DecoderFallbackException exception) {
                throw new InvalidDataException("The Markdown manuscript is not valid UTF-8 text.", exception);
            }
            // The manuscript is rendered to HTML once, so the syntax tree is not captured.
            using MarkdownDocument parsed = MarkdownDocument.Parse(markdown,
                new MarkdownLoadOptions { CaptureSyntaxTree = false });
            if (!forWrite && string.IsNullOrWhiteSpace(MarkdownFrontMatterText.Get(parsed, "title"))) operation.Title ??= fallbackTitle;
            return await ImportMarkdownCoreAsync(parsed, operation, htmlOptions, forWrite ? fallbackTitle ?? "Book" : null,
                cancellationToken).ConfigureAwait(false);
        }
        if (extension is not ".html" and not ".htm") throw new NotSupportedException("Manuscript snapshots support DOCX, Markdown, HTML, TXT, RTF and ODT.");
        HtmlConversionDocument html = await HtmlConversionDocument.LoadAsync(stream, htmlOptions, cancellationToken: cancellationToken).ConfigureAwait(false);
        if (!forWrite && string.IsNullOrWhiteSpace(html.Document.QuerySelector("title")?.TextContent)) operation.Title ??= fallbackTitle ?? "Book";
        return await ImportPreparedAsync(html, operation, forWrite ? fallbackTitle ?? "Book" : null, useHtmlTitle: true,
            cancellationToken).ConfigureAwait(false);
    }
}
