using OfficeIMO.Pdf.PowerPoint;
using System.Management.Automation;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Creates discoverable PDF-to-PowerPoint reconstruction settings.</summary>
/// <example><summary>Reconstruct selected PDF pages as editable slide content.</summary>
/// <code>$options = New-OfficePdfPowerPointOptions -Page '1-5' -MaxPages 5
/// Convert-OfficeDocument -Path ./Source.pdf -To PowerPoint -OutputPath ./Slides.pptx -Options $options</code></example>
/// <example><summary>Create bounded visual pages for a review deck.</summary>
/// <code>$options = New-OfficePdfPowerPointOptions -Mode VisualPages -Dpi 96 -MaxPixelCountPerPage 2000000
/// Convert-OfficeDocument -Path ./Review.pdf -To PowerPoint -OutputPath ./Review.pptx -Options $options</code></example>
[Cmdlet(VerbsCommon.New, "OfficePdfPowerPointOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(PdfPowerPointExportOptions))]
public sealed class NewOfficePdfPowerPointOptionsCommand : OfficeCmdlet {
    /// <summary>Visual, editable-table, hybrid, editable-content, or automatic import mode.</summary>
    [Parameter(ParameterSetName = "Default")] public PowerPointPdfImportMode? Mode { get; set; }
    /// <summary>Optional one-based page ranges such as 1-3,5.</summary>
    [Parameter, OfficePageRangeTransformation] public OfficePageRange? Page { get; set; }
    /// <summary>Raster resolution used by visual and hybrid imports, from 72 to 288 DPI; defaults to 144.</summary>
    [Parameter] [ValidateRange(72D, 288D)] public double? Dpi { get; set; }
    /// <summary>Maximum pages imported.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxPages { get; set; }
    /// <summary>Maximum pixels per rendered page.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long? MaxPixelCountPerPage { get; set; }
    /// <summary>Maximum encoded bytes per rendered page.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long? MaxOutputBytesPerPage { get; set; }
    /// <summary>Maximum bytes for the rendered page images together and for the saved presentation.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long? MaxOutputBytes { get; set; }
    /// <summary>Maximum editable objects reconstructed per page.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxEditableObjectsPerPage { get; set; }
    /// <summary>Keep the size of the first PDF page instead of scaling slides to 10 inches on the longer side.</summary>
    [Parameter] public SwitchParameter KeepSourcePageSize { get; set; }
    /// <summary>Maximum body rows imported per table; omit to import all rows.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxRows { get; set; }
    /// <summary>Merge compatible table segments across pages.</summary>
    [Parameter] public SwitchParameter MergePageContinuations { get; set; }
    /// <summary>Suppress repeated body header rows.</summary>
    [Parameter] public SwitchParameter SuppressRepeatedBodyHeaderRows { get; set; }
    /// <summary>Maximum rows written to one slide; omit to keep all rows on one slide.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxRowsPerSlide { get; set; }
    /// <summary>Maximum columns written to one slide; omit to keep all columns on one slide.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxColumnsPerSlide { get; set; }
    /// <summary>PowerPoint table style.</summary>
    [Parameter] public PowerPointTableStylePreset? TableStyle { get; set; }
    /// <summary>Add source-page titles.</summary>
    [Parameter] public SwitchParameter IncludeSourceTitles { get; set; }
    /// <summary>Add inferred column headers.</summary>
    [Parameter] public SwitchParameter IncludeColumnHeaderRows { get; set; }
    /// <summary>Enable banded-row styling.</summary>
    [Parameter] public SwitchParameter BandedRows { get; set; }
    /// <summary>Right-align inferred numeric columns.</summary>
    [Parameter] public SwitchParameter AlignNumericColumns { get; set; }
    /// <summary>Title used when no supported content is detected.</summary>
    [Parameter] public string? EmptyPresentationTitle { get; set; }
    /// <summary>Message used when no supported content is detected.</summary>
    [Parameter] public string? EmptyPresentationMessage { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new PdfPowerPointExportOptions();
        if (Mode.HasValue) options.Mode = Mode.Value;
        if (Page != null)
        {
            options.ReadOptions = new PdfLoadOptions { PageSelector = Page.Selection };
        }
        if (Dpi.HasValue) options.PageImages.Scale = Dpi.Value / 96D;
        if (MaxPages.HasValue) options.MaxPages = MaxPages.Value;
        if (MaxPixelCountPerPage.HasValue) options.PageImages.MaxRasterPixels = MaxPixelCountPerPage.Value;
        if (MaxOutputBytesPerPage.HasValue) options.PageImages.MaxOutputBytesPerPage = MaxOutputBytesPerPage.Value;
        if (MaxOutputBytes.HasValue) options.MaxOutputBytes = MaxOutputBytes.Value;
        if (MaxEditableObjectsPerPage.HasValue) options.MaxEditableObjectsPerPage = MaxEditableObjectsPerPage.Value;
        options.MaxRows = MaxRows ?? options.MaxRows;
        options.MaxRowsPerSlide = MaxRowsPerSlide ?? options.MaxRowsPerSlide;
        options.MaxColumnsPerSlide = MaxColumnsPerSlide ?? options.MaxColumnsPerSlide;
        if (TableStyle.HasValue) options.TableStyle = TableStyle.Value;
        options.TableContinuation = PdfTableContinuation.Create(options.TableContinuation, BoundSwitch(nameof(MergePageContinuations)),
            BoundSwitch(nameof(SuppressRepeatedBodyHeaderRows)), null, null);
        Apply(nameof(KeepSourcePageSize), value => options.KeepSourcePageSize = value);
        Apply(nameof(IncludeSourceTitles), value => options.IncludeSourceTitles = value);
        Apply(nameof(IncludeColumnHeaderRows), value => options.IncludeColumnHeaderRows = value);
        Apply(nameof(BandedRows), value => options.BandedRows = value);
        Apply(nameof(AlignNumericColumns), value => options.AlignNumericColumns = value);
        if (EmptyPresentationTitle != null) options.EmptyPresentationTitle = EmptyPresentationTitle;
        if (EmptyPresentationMessage != null) options.EmptyPresentationMessage = EmptyPresentationMessage;
        WriteObject(options);
    }

    private void Apply(string name, System.Action<bool> setter) {
        if (BoundSwitch(name) is bool value) setter(value);
    }
}
