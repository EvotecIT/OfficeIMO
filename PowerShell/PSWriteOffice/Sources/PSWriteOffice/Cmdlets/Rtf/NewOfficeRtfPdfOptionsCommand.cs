using System.Management.Automation;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Rtf;

/// <summary>Creates discoverable RTF-to-PDF conversion options for Convert-OfficeDocument -To Pdf.</summary>
/// <para>Pass the result to Convert-OfficeDocument -Options when converting RTF files to PDF.</para>
/// <example>
///   <summary>Render text only, keeping notes and metadata, with bounded system-font discovery.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeRtfPdfOptions -Content Notes, Metadata -MaxSystemFontFamilies 32
/// Convert-OfficeDocument -To Pdf -Path .\Report.rtf -OutputPath .\Report.pdf -Options $options</code>
/// </example>
/// <example>
///   <summary>Archive RTF correspondence as PDF.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$pdf = New-OfficeRtfPdfOptions -AllowDocumentFontEmbedding -DefaultImageWidth 12cm
/// Convert-OfficeDocument -Path .\Correspondence\*.rtf -To Pdf -OutputDirectory .\Archive\Pdf -Options $pdf</code>
///   <para>Embeds the fonts the documents use and gives images without a size a default width.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeRtfPdfOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(RtfPdfExportOptions))]
public sealed class NewOfficeRtfPdfOptionsCommand : PSCmdlet {
    /// <summary>Underlying low-level OfficeIMO PDF options.</summary>
    [Parameter(ParameterSetName = "Default")]
    public OfficeIMO.Pdf.PdfCreateOptions? PdfOptions { get; set; }

    /// <summary>
    /// Document content drawn in the PDF: Images, Tables, HeaderFooters, Notes, Metadata and HiddenText. Defaults to
    /// Default (everything except hidden text); All adds hidden text.
    /// </summary>
    [Parameter]
    public RtfPdfContent Content { get; set; }

    /// <summary>Fallback image width in PDF points.</summary>
    [Parameter]
    [OfficeLengthTransformation]
    public OfficeLength? DefaultImageWidth { get; set; }

    /// <summary>Fallback image height in PDF points.</summary>
    [Parameter]
    [OfficeLengthTransformation]
    public OfficeLength? DefaultImageHeight { get; set; }

    /// <summary>Maximum number of system font families to discover.</summary>
    [Parameter]
    [ValidateRange(1, int.MaxValue)]
    public int? MaxSystemFontFamilies { get; set; }

    /// <summary>Allow embedding fonts discovered on the current system.</summary>
    [Parameter]
    public SwitchParameter AllowSystemFontEmbedding { get; set; }

    /// <summary>Allow embedding fonts referenced by the RTF document.</summary>
    [Parameter]
    public SwitchParameter AllowDocumentFontEmbedding { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (DefaultImageWidth?.ToPoints() <= 0 || DefaultImageHeight?.ToPoints() <= 0)
            throw new PSArgumentOutOfRangeException(nameof(DefaultImageWidth), DefaultImageWidth, "Fallback image dimensions must be positive.");
        var options = new RtfPdfExportOptions();
        if (PdfOptions != null) options.PdfOptions = PdfOptions.Clone();
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Content))) options.Content = Content;
        if (DefaultImageWidth.HasValue) options.DefaultImageWidth = DefaultImageWidth.Value;
        if (DefaultImageHeight.HasValue) options.DefaultImageHeight = DefaultImageHeight.Value;
        if (MaxSystemFontFamilies.HasValue) options.MaxSystemFontFamilies = MaxSystemFontFamilies.Value;
        SetBoundSwitch(nameof(AllowSystemFontEmbedding), AllowSystemFontEmbedding, value => options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding = value);
        SetBoundSwitch(nameof(AllowDocumentFontEmbedding), AllowDocumentFontEmbedding, value => options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding = value);
        WriteObject(options);
    }

    private void SetBoundSwitch(string name, SwitchParameter value, System.Action<bool> setter) {
        if (MyInvocation.BoundParameters.ContainsKey(name)) setter(value.IsPresent);
    }
}
