using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Workflows;

/// <summary>Converts loaded Word and Markdown manuscripts into reflowable EPUB publications.</summary>
public static class BookManuscriptConverterExtensions {
    /// <summary>
    /// Converts a Word manuscript into a writable EPUB publication through its semantic HTML projection. The report keeps the
    /// projection's fidelity findings. <see cref="EpubManuscriptOptions.HtmlLoad"/> controls how that HTML is parsed.
    /// </summary>
    /// <exception cref="OfficeConversionException"><see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/> and the report lists lost content.</exception>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static async Task<OfficeConversionResult<EpubPublication, EpubManuscriptReport>> ToEpubAsync(this WordDocument document,
        EpubManuscriptOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        EpubManuscriptOptions operation = (options ?? new EpubManuscriptOptions()).Snapshot();
        return BookManuscriptImporter.Complete(await BookManuscriptImporter.ImportWordCoreAsync(document, operation, operation.HtmlLoad,
            fallbackTitle: null, cancellationToken).ConfigureAwait(false), operation);
    }

    /// <summary>
    /// Converts typed Markdown into a writable EPUB publication as static semantic HTML, with no script or network execution.
    /// Front matter supplies the title, language and author when the options leave them unset.
    /// </summary>
    /// <exception cref="OfficeConversionException"><see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/> and the report lists lost content.</exception>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static async Task<OfficeConversionResult<EpubPublication, EpubManuscriptReport>> ToEpubAsync(this MarkdownDocument document,
        EpubManuscriptOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        EpubManuscriptOptions operation = (options ?? new EpubManuscriptOptions()).Snapshot();
        return BookManuscriptImporter.Complete(await BookManuscriptImporter.ImportMarkdownCoreAsync(document, operation, operation.HtmlLoad,
            fallbackTitle: null, cancellationToken).ConfigureAwait(false), operation);
    }
}

/// <summary>Loads Word, Markdown, HTML, text, RTF and OpenDocument manuscript files as reflowable EPUB publications.</summary>
public static partial class BookManuscriptImporter {
    internal static async Task<EpubManuscriptResult> ImportWordCoreAsync(WordDocument document, EpubManuscriptOptions options,
        HtmlLoadOptions? htmlOptions, string? fallbackTitle, CancellationToken cancellationToken,
        bool includeWordShellStyles = true) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(options);
        options = options.Snapshot();
        options.Creator ??= document.Properties.Author;
        if (fallbackTitle != null && !string.IsNullOrWhiteSpace(document.Properties.Title))
            options.Title ??= document.Properties.Title;
        cancellationToken.ThrowIfCancellationRequested();
        var wordOptions = new WordHtmlExportOptions();
        wordOptions.DocumentOutput.DefaultStyles = includeWordShellStyles ? OfficeHtmlStyleDelivery.Inline : OfficeHtmlStyleDelivery.None;
        wordOptions.DocumentOutput.Title = options.Title;
        wordOptions.DocumentOutput.Language = options.Language;
        wordOptions.MaxEmbeddedImageBytes = options.MaxResourceBytes;
        wordOptions.MaxTotalEmbeddedImageBytes = options.MaxTotalResourceBytes;
        wordOptions.IncludeFootnotes = true;
        wordOptions.IncludeEndnotes = true;
        HtmlTextConversionResult html = document.ConvertToHtmlWithEvidence(wordOptions);
        cancellationToken.ThrowIfCancellationRequested();
        HtmlConversionDocument manuscript = HtmlConversionDocument.Parse(html.Value, htmlOptions, cancellationToken);
        EpubManuscriptResult result = await ImportPreparedAsync(manuscript, options, fallbackTitle, useHtmlTitle: false, cancellationToken).ConfigureAwait(false);
        return result.WithSourceReports(html.Report);
    }

    internal static Task<EpubManuscriptResult> ImportMarkdownCoreAsync(MarkdownDocument document, EpubManuscriptOptions options,
        HtmlLoadOptions? htmlOptions, string? fallbackTitle, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(options);
        options = options.Snapshot();
        string? metadataTitle = MarkdownFrontMatterText.Get(document, "title");
        if (fallbackTitle == null || !string.IsNullOrWhiteSpace(metadataTitle)) options.Title ??= metadataTitle;
        options.Language ??= MarkdownFrontMatterText.Get(document, "language") ?? MarkdownFrontMatterText.Get(document, "lang");
        options.Creator ??= MarkdownFrontMatterText.Get(document, "author");
        cancellationToken.ThrowIfCancellationRequested();
        var markdownOptions = new MarkdownHtmlExportOptions {
            DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = options.Title ?? "Book", DefaultStyles = OfficeHtmlStyleDelivery.None },
            Style = OfficeHtmlStyle.Plain, AssetMode = MarkdownAssetMode.Offline, ArticleClass = null, RawHtmlHandling = MarkdownRawHtmlHandling.Allow
        };
        string html = document.ToHtml(markdownOptions);
        HtmlConversionDocument manuscript = HtmlConversionDocument.Parse(html, htmlOptions, cancellationToken);
        return ImportPreparedAsync(manuscript, options, fallbackTitle, useHtmlTitle: false, cancellationToken);
    }

    private static Task<EpubManuscriptResult> ImportPreparedAsync(HtmlConversionDocument manuscript, EpubManuscriptOptions options,
        string? fallbackTitle, bool useHtmlTitle, CancellationToken cancellationToken) {
        if (fallbackTitle == null) return EpubManuscript.ImportHtmlAsync(manuscript, options, cancellationToken);
        if (options.Title == null && useHtmlTitle) {
            string? title = manuscript.Document.QuerySelector("title")?.TextContent;
            if (!string.IsNullOrWhiteSpace(title)) options.Title = title!.Trim();
        }
        options.Title ??= manuscript.Document.QuerySelectorAll("h1, h2, h3, h4, h5, h6")
            .Select(heading => heading.TextContent.Trim()).FirstOrDefault(heading => heading.Length != 0) ?? fallbackTitle;
        return EpubManuscript.ImportHtmlForWriteAsync(manuscript, options, cancellationToken);
    }
}
