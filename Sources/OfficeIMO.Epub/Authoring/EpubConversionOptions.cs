using OfficeIMO.Core.Internal;

namespace OfficeIMO.Epub;

/// <summary>Controls how another ebook format (FB2, Mobipocket and Kindle, comic archives) becomes an <see cref="EpubPublication"/>.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.OnReport"/> receives the conversion report. <see cref="OfficeLossPolicy.Fail"/> throws
/// <see cref="OfficeConversionException"/> when the source has content the publication cannot keep. The publication stays in
/// memory, so set the output limit on <see cref="EpubSaveOptions"/> when saving it. The conversion reports no progress and
/// formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/>
/// must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EpubConversionOptions : OfficeOutputOptions {
    /// <summary>Creates an independent copy.</summary>
    public EpubConversionOptions Clone() => (EpubConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EpubConversionOptions();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("EPUB conversion");
        if (Progress != null) throw new ArgumentException("EPUB conversion reports no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>Runs an ebook import with these options: delivers its report and applies the loss policy.</summary>
    internal static EpubPublication Run(EpubConversionOptions? options, Func<OfficeConversionResult<EpubPublication>> convert) {
        ArgumentNullException.ThrowIfNull(convert);
        EpubConversionOptions effective = options?.Clone() ?? new EpubConversionOptions();
        effective.Validate();
        return OfficeReportDelivery.Run(effective, (out OfficeConversionReport report) => {
            OfficeConversionResult<EpubPublication> converted = convert();
            report = converted.Report;
            if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return converted.Value;
        });
    }
}
