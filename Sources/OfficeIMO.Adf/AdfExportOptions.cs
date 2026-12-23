using OfficeIMO.Markdown;

namespace OfficeIMO.Adf;

/// <summary>Options for <see cref="AdfDocument.ToMarkdown(AdfMarkdownExportOptions?, CancellationToken)"/>.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>, and
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the projected Markdown text as UTF-8. The conversion returns a value in memory, so
/// <see cref="OfficeOutputOptions.FileConflict"/> has no effect, and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// <see cref="OfficeOutputOptions.Culture"/> writes ADF dates with its short date pattern; null writes yyyy-MM-dd. <see cref="OfficeOutputOptions.OnReport"/> receives an <see cref="AdfConversionReport"/>.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class AdfMarkdownExportOptions : OfficeOutputOptions {
    private AdfProcessingOptions _limits = new AdfProcessingOptions();

    /// <summary>Input, graph and text limits for the conversion. Never null.</summary>
    public AdfProcessingOptions Limits {
        get => _limits;
        set => _limits = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>What is written for an unsupported node with no projectable text. Defaults to <see cref="OfficeUnsupportedContentMode.Omit"/>; <see cref="OfficeUnsupportedContentMode.Keep"/> writes a visible placeholder that names the node.</summary>
    public OfficeUnsupportedContentMode UnsupportedContent { get; set; } = OfficeUnsupportedContentMode.Omit;

    /// <summary>Optional caller-owned projection for extension nodes. Returning null uses the normal fallback. Native extension metadata remains in the ADF model.</summary>
    /// <remarks>Handles extension, bodiedExtension and inlineExtension nodes. An inline projection must contain at most one paragraph.</remarks>
    public Func<AdfNode, MarkdownDocument?>? ExtensionResolver { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public AdfMarkdownExportOptions Clone() => (AdfMarkdownExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new AdfMarkdownExportOptions { Limits = Limits.Clone(), UnsupportedContent = UnsupportedContent, ExtensionResolver = ExtensionResolver };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        AdfExportOptionsValidation.ValidateRead(this, Limits, UnsupportedContent);
    }

    internal AdfConversionOptions CreateEffective(CancellationToken cancellationToken) {
        AdfConversionOptions effective = AdfConversionOptions.Create(this, Limits, cancellationToken);
        effective.UnsupportedContent = UnsupportedContent;
        effective.ExtensionResolver = ExtensionResolver;
        return effective;
    }
}

/// <summary>Options for <see cref="AdfDocument.ToHtml(AdfHtmlExportOptions?, CancellationToken)"/>, which renders ADF through the OfficeIMO Markdown model.</summary>
/// <remarks>
/// The report always includes a warning for the intermediate Markdown projection, so <see cref="OfficeLossPolicy.Fail"/> always rejects this conversion.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the HTML text as UTF-8; <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// <see cref="OfficeOutputOptions.Culture"/> writes ADF dates with its short date pattern; null writes yyyy-MM-dd. <see cref="OfficeOutputOptions.OnReport"/> receives an <see cref="AdfConversionReport"/>.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class AdfHtmlExportOptions : OfficeOutputOptions {
    private AdfProcessingOptions _limits = new AdfProcessingOptions();

    /// <summary>Input, graph and text limits for the conversion. Never null.</summary>
    public AdfProcessingOptions Limits {
        get => _limits;
        set => _limits = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>What is written for an unsupported node with no projectable text. Defaults to <see cref="OfficeUnsupportedContentMode.Omit"/>.</summary>
    public OfficeUnsupportedContentMode UnsupportedContent { get; set; } = OfficeUnsupportedContentMode.Omit;

    /// <summary>Optional caller-owned projection for extension nodes. Returning null uses the normal fallback.</summary>
    public Func<AdfNode, MarkdownDocument?>? ExtensionResolver { get; set; }

    private MarkdownHtmlExportOptions _html = new MarkdownHtmlExportOptions();

    /// <summary>Options for rendering the intermediate Markdown model as HTML. Never null.</summary>
    public MarkdownHtmlExportOptions Html {
        get => _html;
        set => _html = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy.</summary>
    public AdfHtmlExportOptions Clone() => (AdfHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new AdfHtmlExportOptions { Limits = Limits.Clone(), UnsupportedContent = UnsupportedContent, ExtensionResolver = ExtensionResolver, Html = Html.Clone() };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        AdfExportOptionsValidation.ValidateRead(this, Limits, UnsupportedContent);
    }

    internal AdfConversionOptions CreateEffective(CancellationToken cancellationToken) {
        AdfConversionOptions effective = AdfConversionOptions.Create(this, Limits, cancellationToken);
        effective.UnsupportedContent = UnsupportedContent;
        effective.ExtensionResolver = ExtensionResolver;
        return effective;
    }
}

/// <summary>Options for converting an OfficeIMO Markdown document to ADF with <see cref="AdfConversionExtensions.ToAdf(MarkdownDocument, MarkdownAdfExportOptions?, CancellationToken)"/>.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>; <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null. <see cref="OfficeOutputOptions.OnReport"/> receives an <see cref="AdfConversionReport"/>.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownAdfExportOptions : OfficeOutputOptions {
    private AdfProcessingOptions _limits = new AdfProcessingOptions();

    /// <summary>Input, graph and text limits for the conversion. Never null.</summary>
    public AdfProcessingOptions Limits {
        get => _limits;
        set => _limits = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Optional factory for task localId values, called with a stable structural path. Values must be nonempty and unique within a conversion. The default derives deterministic IDs from the document content and path.</summary>
    public Func<string, string>? LocalIdFactory { get; set; }

    /// <summary>Optional validation of generated ADF, including a full-schema contract and caller-defined destination policy. Null skips it.</summary>
    /// <remarks>Validation errors appear in the conversion report. The generated document is returned unless <see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>.</remarks>
    public AdfValidationOptions? DestinationValidation { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public MarkdownAdfExportOptions Clone() => (MarkdownAdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new MarkdownAdfExportOptions { Limits = Limits.Clone(), LocalIdFactory = LocalIdFactory, DestinationValidation = DestinationValidation?.Clone() };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("ADF");
        AdfExportOptionsValidation.ValidateWrite(this, Limits, DestinationValidation);
    }

    internal AdfConversionOptions CreateEffective(CancellationToken cancellationToken) {
        AdfConversionOptions effective = AdfConversionOptions.Create(this, Limits, cancellationToken);
        effective.LocalIdFactory = LocalIdFactory;
        effective.DestinationValidation = DestinationValidation?.Clone();
        return effective;
    }
}

/// <summary>Options for converting HTML to ADF with <see cref="AdfConversionExtensions.ToAdf(OfficeIMO.Html.HtmlConversionDocument, HtmlAdfExportOptions?, CancellationToken)"/>, which projects HTML through the OfficeIMO Markdown model.</summary>
/// <remarks>
/// The report includes any destination validation issues and always a warning for the intermediate Markdown projection, so
/// <see cref="OfficeLossPolicy.Fail"/> always rejects this conversion. <see cref="OfficeOutputOptions.OnReport"/> receives an <see cref="AdfConversionReport"/>.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class HtmlAdfExportOptions : OfficeOutputOptions {
    private AdfProcessingOptions _limits = new AdfProcessingOptions();

    /// <summary>Input, graph and text limits for the conversion. Never null.</summary>
    public AdfProcessingOptions Limits {
        get => _limits;
        set => _limits = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Optional factory for task localId values, called with a stable structural path.</summary>
    public Func<string, string>? LocalIdFactory { get; set; }

    /// <summary>Optional validation of generated ADF. Null skips it.</summary>
    public AdfValidationOptions? DestinationValidation { get; set; }

    private OfficeIMO.Markdown.Html.HtmlMarkdownExportOptions _markdown = new OfficeIMO.Markdown.Html.HtmlMarkdownExportOptions();

    /// <summary>Options for the intermediate HTML to Markdown conversion. Never null.</summary>
    public OfficeIMO.Markdown.Html.HtmlMarkdownExportOptions Markdown {
        get => _markdown;
        set => _markdown = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy.</summary>
    public HtmlAdfExportOptions Clone() => (HtmlAdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new HtmlAdfExportOptions { Limits = Limits.Clone(), LocalIdFactory = LocalIdFactory, DestinationValidation = DestinationValidation?.Clone(), Markdown = Markdown.Clone() };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("ADF");
        AdfExportOptionsValidation.ValidateWrite(this, Limits, DestinationValidation);
    }

    internal AdfConversionOptions CreateEffective(CancellationToken cancellationToken) {
        AdfConversionOptions effective = AdfConversionOptions.Create(this, Limits, cancellationToken);
        effective.LocalIdFactory = LocalIdFactory;
        effective.DestinationValidation = DestinationValidation?.Clone();
        return effective;
    }
}

internal static class AdfExportOptionsValidation {
    internal static void ValidateRead(OfficeOutputOptions options, AdfProcessingOptions limits, OfficeUnsupportedContentMode unsupportedContent) {
        Common(options, limits);
        if (!Enum.IsDefined(typeof(OfficeUnsupportedContentMode), unsupportedContent)) throw new ArgumentOutOfRangeException(nameof(AdfMarkdownExportOptions.UnsupportedContent));
    }

    internal static void ValidateWrite(OfficeOutputOptions options, AdfProcessingOptions limits, AdfValidationOptions? destinationValidation) {
        Common(options, limits);
        if (destinationValidation != null) _ = AdfProcessingOptions.Snapshot(destinationValidation, CancellationToken.None);
    }

    private static void Common(OfficeOutputOptions options, AdfProcessingOptions limits) {
        if (options.Progress != null) throw new ArgumentException("ADF conversion reports no progress, so Progress must stay null.", nameof(OfficeOutputOptions.Progress));
        _ = AdfProcessingOptions.Snapshot(limits, CancellationToken.None);
    }
}
