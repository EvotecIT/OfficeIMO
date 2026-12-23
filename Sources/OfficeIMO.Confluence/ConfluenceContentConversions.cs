using OfficeIMO.Adf;
using OfficeIMO.Html;
using OfficeIMO.Markdown;

namespace OfficeIMO.Confluence;

/// <summary>Options for <see cref="ConfluencePage.ToMarkdown(ConfluenceMarkdownExportOptions?, CancellationToken)"/>.</summary>
/// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives an <see cref="AdfConversionReport"/>. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the text produced, as UTF-8. <see cref="OfficeOutputOptions.Culture"/> writes ADF dates with its short date pattern; null writes yyyy-MM-dd. <see cref="OfficeOutputOptions.Progress"/> must stay null.</remarks>
public sealed class ConfluenceMarkdownExportOptions : OfficeOutputOptions {
    /// <summary>Creates an independent copy.</summary>
    public ConfluenceMarkdownExportOptions Clone() => (ConfluenceMarkdownExportOptions)CloneCore();
    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() { var copy = new ConfluenceMarkdownExportOptions(); CopyOutputOptionsTo(copy); return copy; }
    /// <inheritdoc />
    protected override void ValidateCore() => ConfluenceContentConversions.ValidateOptions(this);
}

/// <summary>Options for <see cref="ConfluencePage.ToHtml(ConfluenceHtmlExportOptions?, CancellationToken)"/>.</summary>
/// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives an <see cref="AdfConversionReport"/>. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the text produced, as UTF-8. <see cref="OfficeOutputOptions.Culture"/> writes the dates of an ADF body with its short date pattern; null writes yyyy-MM-dd, and a storage body stays as stored. <see cref="OfficeOutputOptions.Progress"/> must stay null.</remarks>
public sealed class ConfluenceHtmlExportOptions : OfficeOutputOptions {
    /// <summary>Creates an independent copy.</summary>
    public ConfluenceHtmlExportOptions Clone() => (ConfluenceHtmlExportOptions)CloneCore();
    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() { var copy = new ConfluenceHtmlExportOptions(); CopyOutputOptionsTo(copy); return copy; }
    /// <inheritdoc />
    protected override void ValidateCore() => ConfluenceContentConversions.ValidateOptions(this);
}

/// <summary>Options for <see cref="ConfluenceContentConversions.ToConfluence(MarkdownDocument, MarkdownConfluenceExportOptions?, CancellationToken)"/>.</summary>
/// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives an <see cref="AdfConversionReport"/>. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the text produced, as UTF-8. <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownConfluenceExportOptions : OfficeOutputOptions {
    /// <summary>Body representation to create. Defaults to <see cref="ConfluenceBodyFormat.AtlasDocFormat"/>.</summary>
    public ConfluenceBodyFormat Format { get; set; } = ConfluenceBodyFormat.AtlasDocFormat;
    /// <summary>Creates an independent copy.</summary>
    public MarkdownConfluenceExportOptions Clone() => (MarkdownConfluenceExportOptions)CloneCore();
    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() { var copy = new MarkdownConfluenceExportOptions { Format = Format }; CopyOutputOptionsTo(copy); return copy; }
    /// <inheritdoc />
    protected override void ValidateCore() {
        ConfluenceContentConversions.ValidateOptions(this);
        if (!Enum.IsDefined(typeof(ConfluenceBodyFormat), Format)) throw new ArgumentOutOfRangeException(nameof(Format));
    }
}

/// <summary>Options for <see cref="ConfluenceContentConversions.ToConfluence(HtmlConversionDocument, HtmlConfluenceExportOptions?, CancellationToken)"/>.</summary>
/// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives an <see cref="AdfConversionReport"/>. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the text produced, as UTF-8. <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class HtmlConfluenceExportOptions : OfficeOutputOptions {
    /// <summary>Body representation to create. Defaults to <see cref="ConfluenceBodyFormat.Storage"/>, which keeps the source HTML.</summary>
    public ConfluenceBodyFormat Format { get; set; } = ConfluenceBodyFormat.Storage;
    /// <summary>Creates an independent copy.</summary>
    public HtmlConfluenceExportOptions Clone() => (HtmlConfluenceExportOptions)CloneCore();
    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() { var copy = new HtmlConfluenceExportOptions { Format = Format }; CopyOutputOptionsTo(copy); return copy; }
    /// <inheritdoc />
    protected override void ValidateCore() {
        ConfluenceContentConversions.ValidateOptions(this);
        if (!Enum.IsDefined(typeof(ConfluenceBodyFormat), Format)) throw new ArgumentOutOfRangeException(nameof(Format));
    }
}

public sealed partial class ConfluencePage {
    /// <summary>Projects the page body to the OfficeIMO Markdown model.</summary>
    /// <remarks>An ADF body converts directly; a storage body converts through ADF. <see cref="OfficeOutputOptions.OnReport"/> receives the combined <see cref="AdfConversionReport"/>.</remarks>
    public MarkdownDocument ToMarkdown(ConfluenceMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        options?.Validate();
        var diagnostics = new List<AdfConversionDiagnostic>();
        MarkdownDocument markdown;
        if (!string.IsNullOrWhiteSpace(Body.AtlasDocFormat?.Value)) {
            markdown = AdfDocument.Parse(Body.AtlasDocFormat!.Value!).ToMarkdown(new AdfMarkdownExportOptions { Culture = options?.Culture, MaxOutputBytes = ConfluenceContentConversions.Limit(options), OnReport = r => Collect(r, diagnostics) }, cancellationToken);
        } else if (!string.IsNullOrWhiteSpace(Body.Storage?.Value)) {
            AdfDocument adf = HtmlConversionDocument.Parse(Body.Storage!.Value!, cancellationToken: cancellationToken)
                .ToAdf(new HtmlAdfExportOptions { MaxOutputBytes = ConfluenceContentConversions.Limit(options), OnReport = r => Collect(r, diagnostics) }, cancellationToken);
            markdown = adf.ToMarkdown(new AdfMarkdownExportOptions { Culture = options?.Culture, MaxOutputBytes = ConfluenceContentConversions.Limit(options), OnReport = r => Collect(r, diagnostics) }, cancellationToken);
        } else {
            throw new InvalidOperationException("The Confluence page does not contain an ADF or storage body.");
        }
        return ConfluenceContentConversions.Complete(options, markdown, diagnostics);
    }

    /// <summary>Projects the page body to HTML. A storage body is returned as stored; an ADF body renders through the Markdown model.</summary>
    public string ToHtml(ConfluenceHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        options?.Validate();
        var diagnostics = new List<AdfConversionDiagnostic>();
        string? storage = Body?.Storage?.Value;
        string html;
        if (!string.IsNullOrWhiteSpace(storage)) {
            html = storage!;
        } else if (!string.IsNullOrWhiteSpace(Body?.AtlasDocFormat?.Value)) {
            html = AdfDocument.Parse(Body!.AtlasDocFormat!.Value!).ToHtml(new AdfHtmlExportOptions { Culture = options?.Culture, MaxOutputBytes = ConfluenceContentConversions.Limit(options), OnReport = r => Collect(r, diagnostics) }, cancellationToken);
        } else {
            throw new InvalidOperationException("The Confluence page does not contain an ADF or storage body.");
        }
        return ConfluenceContentConversions.Complete(options, html, diagnostics);
    }

    private static void Collect(OfficeConversionReport report, List<AdfConversionDiagnostic> diagnostics) =>
        diagnostics.AddRange(((AdfConversionReport)report).NativeDiagnostics);
}

/// <summary>Creates Confluence page bodies from Markdown and HTML using OfficeIMO's ADF, Markdown and HTML engines.</summary>
public static class ConfluenceContentConversions {
    /// <summary>Creates a Confluence page body from Markdown.</summary>
    /// <remarks>An ADF body converts through ADF; a storage body is the Markdown rendered as HTML.</remarks>
    public static ConfluencePageBody ToConfluence(this MarkdownDocument document, MarkdownConfluenceExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        options?.Validate();
        ConfluenceBodyFormat format = options?.Format ?? ConfluenceBodyFormat.AtlasDocFormat;
        var diagnostics = new List<AdfConversionDiagnostic>();
        string value;
        if (format == ConfluenceBodyFormat.AtlasDocFormat) {
            value = document.ToAdf(new MarkdownAdfExportOptions { MaxOutputBytes = Limit(options), OnReport = r => diagnostics.AddRange(((AdfConversionReport)r).NativeDiagnostics) }, cancellationToken).ToJson();
        } else {
            value = document.ToHtml();
            diagnostics.Add(new AdfConversionDiagnostic(
                "CONFLUENCE_MARKDOWN_STORAGE_PIPELINE",
                "$",
                "Markdown is rendered directly to Confluence storage HTML; no ADF conversion is performed.",
                OfficeDiagnosticSeverity.Information));
        }
        return Complete(options, Body(format, value), diagnostics);
    }

    /// <summary>Creates a Confluence page body from HTML. A storage body keeps the source HTML; an ADF body converts through the Markdown model.</summary>
    public static ConfluencePageBody ToConfluence(this HtmlConversionDocument document, HtmlConfluenceExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        options?.Validate();
        ConfluenceBodyFormat format = options?.Format ?? ConfluenceBodyFormat.Storage;
        var diagnostics = new List<AdfConversionDiagnostic>();
        string value = format == ConfluenceBodyFormat.AtlasDocFormat
            ? document.ToAdf(new HtmlAdfExportOptions { MaxOutputBytes = Limit(options), OnReport = r => diagnostics.AddRange(((AdfConversionReport)r).NativeDiagnostics) }, cancellationToken).ToJson()
            : document.SourceHtml;
        return Complete(options, Body(format, value), diagnostics);
    }

    private static ConfluencePageBody Body(ConfluenceBodyFormat format, string value) => new ConfluencePageBody {
        Representation = format == ConfluenceBodyFormat.AtlasDocFormat ? "atlas_doc_format" : "storage",
        Value = value,
    };

    internal static long Limit(OfficeOutputOptions? options) => options?.MaxOutputBytes ?? OfficeOutputOptions.DefaultMaxOutputBytes;

    internal static T Complete<T>(OfficeOutputOptions? options, T value, IEnumerable<AdfConversionDiagnostic> diagnostics) {
        // Text results are bounded as UTF-8; the Markdown model is not encoded output.
        string? text = value is string html ? html : value is ConfluencePageBody body ? body.Value : null;
        long limit = Limit(options);
        if (text != null && System.Text.Encoding.UTF8.GetByteCount(text) > limit) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Output, nameof(OfficeOutputOptions.MaxOutputBytes), limit,
                message: "Confluence content conversion exceeded MaxOutputBytes.");
        }
        var report = new AdfConversionReport(diagnostics);
        options?.OnReport?.Invoke(report);
        if (options?.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return value;
    }

    internal static void ValidateOptions(OfficeOutputOptions options) {
        if (options.Culture != null && options is not (ConfluenceMarkdownExportOptions or ConfluenceHtmlExportOptions)) throw new ArgumentException("Confluence page bodies have no culture-dependent values, so Culture must stay null.", nameof(OfficeOutputOptions.Culture));
        if (options.Progress != null) throw new ArgumentException("Confluence content conversion reports no progress, so Progress must stay null.", nameof(OfficeOutputOptions.Progress));
    }
}
