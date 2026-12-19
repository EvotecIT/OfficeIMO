using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.OpenDocument;
using OfficeIMO.Reader;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using OfficeIMO.Word.Rtf;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Workflows;

public static partial class BookManuscriptImporter {
    private static readonly OfficeDocumentReader PlainTextReader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().Build();
    private static readonly Regex TextChapterHeading = new(
        @"^(?:(?:chapter|part|book)\s+(?:[0-9]+|[ivxlcdm]+)(?=\s|[:.\-–—]|$)|(?:prologue|epilogue|preface)(?:\s*[:.\-–—]|$))",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private static async Task<EpubManuscriptResult> ImportOtherManuscriptAsync(Stream input, string extension,
        EpubManuscriptOptions options, HtmlLoadOptions? htmlOptions, string? fallbackTitle, bool forWrite,
        long maximumXmlCharacters, OfficeWorkflowRouteOptions? settings, string? sourcePassword, CancellationToken token) {
        if (extension == ".txt") {
            ReaderChunk[] chunks = PlainTextReader.Enumerate(input, "manuscript.txt", new ReaderOptions { ComputeHashes = false }, token).ToArray();
            if (chunks.Any(chunk => chunk.Kind != ReaderInputKind.Text))
                throw new InvalidDataException("The TXT manuscript is not plain text.");
            using var text = new StringReader(string.Concat(chunks.Select(chunk => chunk.Text)));
            HtmlConversionDocument html = ProjectText(text, htmlOptions, token);
            if (!forWrite) options.Title ??= fallbackTitle ?? "Book";
            EpubManuscriptResult result = await ImportPreparedAsync(html, options, forWrite ? fallbackTitle ?? "Book" : null,
                useHtmlTitle: false, token).ConfigureAwait(false);
            if (!chunks.Any(chunk => chunk.Warnings?.Count > 0)) return result;
            return result.WithSourceReports(new OfficeConversionReport("TXT", "HTML", diagnostics: new[] {
                new OfficeDiagnostic("EPUB_TXT_INVALID_ENCODING", OfficeDiagnosticSeverity.Warning,
                    "Invalid byte sequences were replaced while decoding plain text. Use UTF-8 or Unicode with a byte order mark.",
                    fallbackTitle, "OfficeIMO.Workflows", OfficeConversionLossKind.Approximation)
            }));
        }

        OfficeConversionResult<WordDocument> projected;
        string? description = null;
        string? subject = null;
        if (extension == ".rtf") {
            RtfDocument rtf = await RtfDocument.LoadAsync(input, settings?.RtfLoad, cancellationToken: token).ConfigureAwait(false);
            using RtfDocument source = rtf;
            projected = await rtf.ToWordAsync(settings?.RtfWord, token).ConfigureAwait(false);
        } else {
            OdfLoadOptions load = settings?.OpenDocumentLoad ?? new OdfLoadOptions();
            load.Password ??= sourcePassword;
            load.MaxInputBytes = Math.Min(load.MaxInputBytes, MaximumManuscriptBytes);
            load.MaxXmlCharacters = Math.Min(load.MaxXmlCharacters, maximumXmlCharacters);
            using OdtDocument source = await OdtDocument.LoadAsync(input, load, token).ConfigureAwait(false);
            if (!string.IsNullOrWhiteSpace(source.Properties.Title)) options.Title ??= source.Properties.Title;
            options.Creator ??= source.Properties.Author ?? source.Properties.LastModifiedBy;
            if (!string.IsNullOrWhiteSpace(source.Properties.Language)) options.Language ??= source.Properties.Language;
            description = source.Properties.Description;
            subject = source.Properties.Subject;
            projected = await source.ToWordAsync(settings?.OdtWord, token).ConfigureAwait(false);
        }
        using WordDocument document = projected.Value;
        if (!string.IsNullOrWhiteSpace(document.Properties.Title)) options.Title ??= document.Properties.Title;
        if (!forWrite) options.Title ??= fallbackTitle ?? "Book";
        EpubManuscriptResult imported = await ImportWordCoreAsync(document, options, htmlOptions,
            forWrite ? fallbackTitle ?? "Book" : null, token).ConfigureAwait(false);
        if (!string.IsNullOrWhiteSpace(description)) imported.Publication.AddDublinCoreMetadata("description", description!);
        if (!string.IsNullOrWhiteSpace(subject)) imported.Publication.AddDublinCoreMetadata("subject", subject!);
        return imported.WithSourceReports(projected.Report);
    }

    private static HtmlConversionDocument ProjectText(TextReader reader, HtmlLoadOptions? options, CancellationToken token) {
        var html = new StringBuilder("<!doctype html><html><body>");
        bool inParagraph = false;
        int maximumCharacters = options?.Limits.MaxInputCharacters ?? HtmlConversionLimits.UntrustedDefaults.MaxInputCharacters ?? int.MaxValue;
        while (reader.ReadLine() is { } line) {
            token.ThrowIfCancellationRequested();
            string[] segments = line.Split('\f');
            for (int index = 0; index < segments.Length; index++) {
                if (index > 0 && inParagraph) {
                    html.Append("</p>");
                    inParagraph = false;
                }
                string text = segments[index].Trim();
                if (text.Length == 0 || (!inParagraph && text.Length <= 120 && TextChapterHeading.IsMatch(text))) {
                    if (inParagraph) html.Append("</p>");
                    inParagraph = false;
                    if (text.Length > 0) html.Append("<h1>").Append(WebUtility.HtmlEncode(text)).Append("</h1>");
                } else {
                    html.Append(inParagraph ? " " : "<p>").Append(WebUtility.HtmlEncode(text));
                    inParagraph = true;
                }
                if (html.Length > maximumCharacters) throw new OfficeLimitExceededException("workflow", "MaxInputCharacters", maximumCharacters, message: "The TXT manuscript exceeds the HTML projection limit.");
            }
        }
        if (inParagraph) html.Append("</p>");
        return HtmlConversionDocument.Parse(html.Append("</body></html>").ToString(), options, token);
    }
}
