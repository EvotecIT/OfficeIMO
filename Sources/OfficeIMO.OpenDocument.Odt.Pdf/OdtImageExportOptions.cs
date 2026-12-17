using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.OpenDocument.Odt.Pdf;

/// <summary>Controls image export of an <see cref="OdtDocument"/>, which converts the source to Word and renders it with that engine.</summary>
/// <remarks>
/// The shared image settings of this object (format, page selection, scale, limits, fonts, loss and file conflict) replace
/// the ones on <see cref="WordImageOptions"/> for the call, which keeps only its Word-specific settings. This object's
/// <see cref="OfficeOutputOptions.LossPolicy"/> also judges the findings of the conversion stage.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OdtImageExportOptions : OfficeImageExportOptions {
    private OdtWordExportOptions _conversionOptions = new();
    private WordImageExportOptions _imageOptions = new();

    /// <inheritdoc />
    protected override double LogicalUnitsPerInch => 72D;

    /// <summary>Conversion settings for the intermediate Word document. Its findings are attached to each image and judged by this object's loss policy.</summary>
    public OdtWordExportOptions OdtWordOptions {
        get => _conversionOptions;
        set => _conversionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Word rendering settings. Their shared image settings are taken from this object.</summary>
    public WordImageExportOptions WordImageOptions {
        get => _imageOptions;
        set => _imageOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent options snapshot.</summary>
    public new OdtImageExportOptions Clone() => (OdtImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        OdtImageExportOptions clone = CopyImageExportOptionsTo(new OdtImageExportOptions());
        clone.OdtWordOptions = OdtWordOptions.Clone();
        clone.WordImageOptions = WordImageOptions.Clone();
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        OdtWordOptions.Validate();
        ToTargetOptions().Validate();
    }

    /// <summary>The conversion settings for one call.</summary>
    internal OdtWordExportOptions ToConversionOptions() {
        OdtWordExportOptions conversion = OdtWordOptions.Clone();
        // Conversion findings travel with each image, where this object's loss policy judges them.
        conversion.LossPolicy = OfficeLossPolicy.Report;
        conversion.OnReport = null;
        return conversion;
    }

    /// <summary>The Word rendering settings for one call: its own settings with this object's shared image settings.</summary>
    internal WordImageExportOptions ToTargetOptions() {
        WordImageExportOptions target = CopyImageExportOptionsTo(WordImageOptions.Clone());
        target.OnReport = null;
        return target;
    }
}
