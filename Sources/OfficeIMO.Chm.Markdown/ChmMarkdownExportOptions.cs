using OfficeIMO.Markdown.Html;

namespace OfficeIMO.Chm;

/// <summary>Controls CHM-to-Markdown conversion: topic selection and limits, and the HTML-to-Markdown projection.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the Markdown text. The conversion
/// reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and
/// <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class ChmMarkdownExportOptions : OfficeOutputOptions {
    private ChmConversionOptions _conversionOptions = new ChmConversionOptions();
    private HtmlMarkdownExportOptions _markdownOptions = HtmlMarkdownExportOptions.CreatePortableProfile();

    /// <summary>Topic selection and HTML limits shared with the other CHM converters. The output settings of this conversion replace the ones set here.</summary>
    public ChmConversionOptions ConversionOptions {
        get => _conversionOptions;
        set => _conversionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>HTML-to-Markdown settings. Defaults to the portable profile.</summary>
    public HtmlMarkdownExportOptions MarkdownOptions {
        get => _markdownOptions;
        set => _markdownOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public ChmMarkdownExportOptions Clone() => (ChmMarkdownExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ChmMarkdownExportOptions {
            ConversionOptions = ConversionOptions.Clone(),
            MarkdownOptions = MarkdownOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("CHM to Markdown");
        if (Progress != null) throw new ArgumentException("CHM to Markdown reports no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy one conversion works on, with this call's shared settings on the options it holds.</summary>
    internal static ChmMarkdownExportOptions CreateEffective(ChmMarkdownExportOptions? options) {
        ChmMarkdownExportOptions effective = options?.Clone() ?? new ChmMarkdownExportOptions();
        effective.CopyOutputOptionsTo(effective.ConversionOptions);
        // Loss is reported and rejected once, for the whole conversion.
        effective.ConversionOptions.LossPolicy = OfficeLossPolicy.Report;
        effective.Validate();
        effective.ConversionOptions.Validate();
        return effective;
    }
}
