using OfficeIMO.Epub;

namespace OfficeIMO.Chm;

/// <summary>Controls CHM-to-EPUB conversion: topic selection and limits, manuscript import and package writing.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the EPUB package. The conversion
/// reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and
/// <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class ChmEpubExportOptions : OfficeOutputOptions {
    private ChmConversionOptions _conversionOptions = new ChmConversionOptions();
    private EpubManuscriptOptions _epubOptions = new EpubManuscriptOptions();
    private EpubSaveOptions _output = new EpubSaveOptions();

    /// <summary>Topic selection and HTML limits shared with the other CHM converters. The output settings of this conversion replace the ones set here.</summary>
    public ChmConversionOptions ConversionOptions {
        get => _conversionOptions;
        set => _conversionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Manuscript import settings such as title and language.</summary>
    public EpubManuscriptOptions EpubOptions {
        get => _epubOptions;
        set => _epubOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Package settings used by <c>SaveAsEpub</c>, such as the reader profile. The output settings of this conversion replace the ones set here.</summary>
    public EpubSaveOptions Output {
        get => _output;
        set => _output = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public ChmEpubExportOptions Clone() => (ChmEpubExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ChmEpubExportOptions {
            ConversionOptions = ConversionOptions.Clone(),
            EpubOptions = EpubOptions.Clone(),
            Output = Output.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("CHM to EPUB");
        if (Progress != null) throw new ArgumentException("CHM to EPUB reports no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy one conversion works on, with this call's shared settings on the options it holds.</summary>
    internal static ChmEpubExportOptions CreateEffective(ChmEpubExportOptions? options) {
        ChmEpubExportOptions effective = options?.Clone() ?? new ChmEpubExportOptions();
        effective.CopyOutputOptionsTo(effective.ConversionOptions);
        // Loss is reported and rejected once, for the whole conversion.
        effective.ConversionOptions.LossPolicy = OfficeLossPolicy.Report;
        effective.CopyOutputOptionsTo(effective.Output);
        effective.Output.LossPolicy = OfficeLossPolicy.Report;
        effective.Validate();
        effective.ConversionOptions.Validate();
        return effective;
    }
}
