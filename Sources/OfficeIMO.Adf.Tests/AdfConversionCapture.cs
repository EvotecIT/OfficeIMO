using OfficeIMO.Html;
using OfficeIMO.Markdown;

namespace OfficeIMO.Adf.Tests;

/// <summary>A converted value with the report the conversion delivered through <c>OnReport</c>.</summary>
internal sealed class AdfConverted<T> {
    internal AdfConverted(T value, AdfConversionReport report, MarkdownDocument? document = null) { Value = value; Report = report; Document = document; }
    public T Value { get; }
    /// <summary>The Markdown model a text projection was serialized from.</summary>
    public MarkdownDocument? Document { get; }
    public AdfConversionReport Report { get; }
    public bool HasLoss => Report.HasLoss;
}

/// <summary>Runs the public ADF conversions and keeps the report each one delivers.</summary>
internal static class AdfCapture {
    internal static AdfConverted<string> ToMarkdown(AdfDocument document, AdfMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        AdfConverted<MarkdownDocument> converted = ToMarkdownDocument(document, options, cancellationToken);
        return new AdfConverted<string>(converted.Value.ToMarkdown().TrimEnd('\r', '\n'), converted.Report, converted.Value);
    }

    internal static AdfConverted<MarkdownDocument> ToMarkdownDocument(AdfDocument document, AdfMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        AdfConversionReport? report = null;
        AdfMarkdownExportOptions effective = options?.Clone() ?? new AdfMarkdownExportOptions();
        effective.OnReport = Capture(effective.OnReport, delivered => report = delivered);
        MarkdownDocument value = document.ToMarkdown(effective, cancellationToken);
        return new AdfConverted<MarkdownDocument>(value, report!);
    }

    internal static AdfConverted<string> ToHtml(AdfDocument document, AdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        AdfConversionReport? report = null;
        AdfHtmlExportOptions effective = options?.Clone() ?? new AdfHtmlExportOptions();
        effective.OnReport = Capture(effective.OnReport, delivered => report = delivered);
        string value = document.ToHtml(effective, cancellationToken);
        return new AdfConverted<string>(value, report!);
    }

    internal static AdfConverted<AdfDocument> FromMarkdown(string markdown, MarkdownAdfExportOptions? options = null, CancellationToken cancellationToken = default) =>
        FromMarkdown(MarkdownDocument.Parse(markdown), options, cancellationToken);

    internal static AdfConverted<AdfDocument> FromMarkdown(MarkdownDocument markdown, MarkdownAdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        AdfConversionReport? report = null;
        MarkdownAdfExportOptions effective = options?.Clone() ?? new MarkdownAdfExportOptions();
        effective.OnReport = Capture(effective.OnReport, delivered => report = delivered);
        AdfDocument value = markdown.ToAdf(effective, cancellationToken);
        return new AdfConverted<AdfDocument>(value, report!);
    }

    internal static AdfConverted<AdfDocument> FromHtml(string html, HtmlAdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        AdfConversionReport? report = null;
        HtmlAdfExportOptions effective = options?.Clone() ?? new HtmlAdfExportOptions();
        effective.OnReport = Capture(effective.OnReport, delivered => report = delivered);
        AdfDocument value = HtmlConversionDocument.Parse(html).ToAdf(effective, cancellationToken);
        return new AdfConverted<AdfDocument>(value, report!);
    }

    private static Action<OfficeConversionReport> Capture(Action<OfficeConversionReport>? previous, Action<AdfConversionReport> capture) => delivered => {
        capture((AdfConversionReport)delivered);
        previous?.Invoke(delivered);
    };
}
