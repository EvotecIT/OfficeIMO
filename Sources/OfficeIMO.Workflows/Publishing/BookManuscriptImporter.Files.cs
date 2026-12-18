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

    /// <summary>Imports a local DOCX, Markdown, HTML, TXT, RTF or ODT file, resolving local assets only within its physical parent directory.</summary>
    public static async Task<OfficeConversionResult<EpubPublication, EpubManuscriptReport>> ImportFileAsync(string path, EpubManuscriptOptions? options = null,
        long maxInputBytes = 64L * 1024 * 1024, CancellationToken cancellationToken = default) {
        if ((path == null || string.IsNullOrWhiteSpace(path))) throw new ArgumentException("A manuscript path is required.", nameof(path));
        if (maxInputBytes <= 0 || maxInputBytes > 64L * 1024 * 1024) throw new ArgumentOutOfRangeException(nameof(maxInputBytes));
        string fullPath = Path.GetFullPath(path);
        string extension = Path.GetExtension(fullPath).ToLowerInvariant();
        if (extension is not ".docx" and not ".md" and not ".markdown" and not ".html" and not ".htm"
            and not ".txt" and not ".rtf" and not ".odt")
            throw new NotSupportedException("Manuscript import supports DOCX, Markdown, HTML, TXT, RTF and ODT files.");
        var operation = (options ?? new EpubManuscriptOptions()).Snapshot();
        operation.ResourceResolver ??= OfficeHtmlResourceResolver.CreateResolver(fullPath, operation.MaxResourceBytes);
        var htmlOptions = new HtmlLoadOptions {
            BaseUri = new Uri(fullPath), ResourceUrlPolicy = OfficeHtmlResourceResolver.CreateResourcePolicy()
        };
        byte[] bytes = OfficeWorkflowInputReader.ReadAllBytes(fullPath, maxInputBytes, cancellationToken);
        return (await ImportBytesCoreAsync(bytes, extension, operation, htmlOptions,
            Path.GetFileNameWithoutExtension(fullPath), cancellationToken).ConfigureAwait(false)).ToConversionResult();
    }

    /// <summary>Imports an application-owned DOCX, Markdown, HTML, TXT, RTF or ODT snapshot without opening files or resolving assets implicitly.</summary>
    public static async Task<OfficeConversionResult<EpubPublication, EpubManuscriptReport>> ImportBytesAsync(byte[] bytes, string extension, EpubManuscriptOptions options,
        HtmlLoadOptions? htmlOptions = null, CancellationToken cancellationToken = default) =>
        (await ImportBytesCoreAsync(bytes, extension, options, htmlOptions, null, cancellationToken).ConfigureAwait(false)).ToConversionResult();

    private static async Task<EpubManuscriptResult> ImportBytesCoreAsync(byte[] bytes, string extension, EpubManuscriptOptions options,
        HtmlLoadOptions? htmlOptions, string? fallbackTitle, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(bytes);
        if (bytes.LongLength > MaximumManuscriptBytes) throw new InvalidDataException("The manuscript snapshot exceeds 64 MiB.");
        using var stream = new MemoryStream(bytes, false);
        return await ImportStreamAsync(stream, extension, options, htmlOptions, fallbackTitle, forWrite: false, cancellationToken).ConfigureAwait(false);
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
            // The manuscript is rendered to HTML once, so the syntax tree is not captured.
            using MarkdownDocument parsed = MarkdownDocument.Parse(await reader.ReadToEndAsync(cancellationToken).ConfigureAwait(false),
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
