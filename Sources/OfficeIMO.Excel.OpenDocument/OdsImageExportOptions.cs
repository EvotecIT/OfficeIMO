using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

/// <summary>Controls image export of an <see cref="OdsDocument"/>, which converts the source to Excel and renders it with that engine.</summary>
/// <remarks>
/// The shared image settings of this object (format, page selection, scale, limits, fonts, loss and file conflict) replace
/// the ones on <see cref="ExcelImageOptions"/> for the call, which keeps only its Excel-specific settings. This object's
/// <see cref="OfficeOutputOptions.LossPolicy"/> also judges the findings of the conversion stage.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OdsImageExportOptions : OfficeImageExportOptions {
    private OdsExcelExportOptions _conversionOptions = new();
    private ExcelImageExportOptions _imageOptions = new();

    /// <summary>Conversion settings for the intermediate Excel document. Its findings are attached to each image and judged by this object's loss policy.</summary>
    public OdsExcelExportOptions OdsExcelOptions {
        get => _conversionOptions;
        set => _conversionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Excel rendering settings. Their shared image settings are taken from this object.</summary>
    public ExcelImageExportOptions ExcelImageOptions {
        get => _imageOptions;
        set => _imageOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent options snapshot.</summary>
    public new OdsImageExportOptions Clone() => (OdsImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        OdsImageExportOptions clone = CopyImageExportOptionsTo(new OdsImageExportOptions());
        clone.OdsExcelOptions = OdsExcelOptions.Clone();
        clone.ExcelImageOptions = ExcelImageOptions.Clone();
        return clone;
    }

    /// <inheritdoc />
    internal override bool FormatsCultureValues => true;

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        OdsExcelOptions.Validate();
        ToTargetOptions().Validate();
    }

    /// <summary>The conversion settings for one call.</summary>
    internal OdsExcelExportOptions ToConversionOptions() {
        OdsExcelExportOptions conversion = OdsExcelOptions.Clone();
        // Conversion findings travel with each image, where this object's loss policy judges them.
        conversion.LossPolicy = OfficeLossPolicy.Report;
        conversion.OnReport = null;
        return conversion;
    }

    /// <summary>The Excel rendering settings for one call: its own settings with this object's shared image settings.</summary>
    internal ExcelImageExportOptions ToTargetOptions() {
        ExcelImageExportOptions target = CopyImageExportOptionsTo(ExcelImageOptions.Clone());
        target.OnReport = null;
        return target;
    }
}
