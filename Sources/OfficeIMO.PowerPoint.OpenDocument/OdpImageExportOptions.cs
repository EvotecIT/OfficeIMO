using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.PowerPoint.OpenDocument;

/// <summary>Controls image export of an <see cref="OdpDocument"/>, which converts the source to PowerPoint and renders it with that engine.</summary>
/// <remarks>
/// The shared image settings of this object (format, page selection, scale, limits, fonts, loss and file conflict) replace
/// the ones on <see cref="PowerPointImageOptions"/> for the call, which keeps only its PowerPoint-specific settings. This object's
/// <see cref="OfficeOutputOptions.LossPolicy"/> also judges the findings of the conversion stage.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OdpImageExportOptions : OfficeImageExportOptions {
    private OdpPowerPointExportOptions _conversionOptions = new();
    private PowerPointImageExportOptions _imageOptions = new();

    /// <inheritdoc />
    protected override double LogicalUnitsPerInch => 72D;

    /// <summary>Conversion settings for the intermediate PowerPoint document. Its findings are attached to each image and judged by this object's loss policy.</summary>
    public OdpPowerPointExportOptions OdpPowerPointOptions {
        get => _conversionOptions;
        set => _conversionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>PowerPoint rendering settings. Their shared image settings are taken from this object.</summary>
    public PowerPointImageExportOptions PowerPointImageOptions {
        get => _imageOptions;
        set => _imageOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent options snapshot.</summary>
    public new OdpImageExportOptions Clone() => (OdpImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        OdpImageExportOptions clone = CopyImageExportOptionsTo(new OdpImageExportOptions());
        clone.OdpPowerPointOptions = OdpPowerPointOptions.Clone();
        clone.PowerPointImageOptions = PowerPointImageOptions.Clone();
        return clone;
    }

    /// <inheritdoc />
    internal override bool FormatsCultureValues => true;

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        OdpPowerPointOptions.Validate();
        ToTargetOptions().Validate();
    }

    /// <summary>The conversion settings for one call.</summary>
    internal OdpPowerPointExportOptions ToConversionOptions() {
        OdpPowerPointExportOptions conversion = OdpPowerPointOptions.Clone();
        // Conversion findings travel with each image, where this object's loss policy judges them.
        conversion.LossPolicy = OfficeLossPolicy.Report;
        conversion.OnReport = null;
        return conversion;
    }

    /// <summary>The PowerPoint rendering settings for one call: its own settings with this object's shared image settings.</summary>
    internal PowerPointImageExportOptions ToTargetOptions() {
        PowerPointImageExportOptions target = CopyImageExportOptionsTo(PowerPointImageOptions.Clone());
        target.OnReport = null;
        return target;
    }
}
