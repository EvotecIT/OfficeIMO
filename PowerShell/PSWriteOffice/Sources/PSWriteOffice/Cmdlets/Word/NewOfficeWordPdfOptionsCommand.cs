using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Creates discoverable Word-to-PDF conversion options for Convert-OfficeDocument.</summary>
/// <example>
///   <summary>Configure metadata, page numbers, and font embedding.</summary>
///   <code>$options = New-OfficeWordPdfOptions -Title 'Service report' -Author 'Evotec' -IncludePageNumbers -AllowSystemFontEmbedding
/// Convert-OfficeDocument -Path .\Report.docx -To Pdf -OutputPath .\Report.pdf -Options $options</code>
/// </example>
/// <example>
///   <summary>Publish a folder of reports as PDF.</summary>
///   <code>$options = New-OfficeWordPdfOptions -PageSize A4 -Author 'Contoso IT' -Subject 'Q3 2026 reporting' -IncludePageNumbers
/// Get-ChildItem -Path .\Reports\Q3 -Filter *.docx |
///     Convert-OfficeDocument -To Pdf -OutputDirectory .\Pdf\Q3 -Options $options</code>
///   <para>Converts every report with A4 defaults and PDF metadata, one report object per file.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeWordPdfOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(WordPdfExportOptions))]
public sealed class NewOfficeWordPdfOptionsCommand : PSCmdlet {
    /// <summary>Underlying low-level OfficeIMO PDF options.</summary>
    [Parameter(ParameterSetName = "Default")]
    public OfficeIMO.Pdf.PdfCreateOptions? PdfOptions { get; set; }

    /// <summary>Default font family used when the document does not specify one.</summary>
    [Parameter]
    public string? Font { get; set; }

    /// <summary>PDF page size.</summary>
    [Parameter]
    [OfficePageSizeTransformation]
    public OfficePageSize? PageSize { get; set; }

    /// <summary>PDF page orientation.</summary>
    [Parameter]
    public OfficePageOrientation? Orientation { get; set; }

    /// <summary>Fallback physical PDF page size for sections without page settings.</summary>
    [Parameter, OfficePageSizeTransformation]
    public OfficePageSize? FallbackPageSize { get; set; }

    /// <summary>Fallback page orientation for sections without page settings.</summary>
    [Parameter]
    public OfficePageOrientation? FallbackOrientation { get; set; }

    /// <summary>Left page margin in PDF points.</summary>
    [Parameter]
    [OfficeLengthTransformation]
    public OfficeLength? MarginLeft { get; set; }

    /// <summary>Top page margin in PDF points.</summary>
    [Parameter]
    [OfficeLengthTransformation]
    public OfficeLength? MarginTop { get; set; }

    /// <summary>Right page margin in PDF points.</summary>
    [Parameter]
    [OfficeLengthTransformation]
    public OfficeLength? MarginRight { get; set; }

    /// <summary>Bottom page margin in PDF points.</summary>
    [Parameter]
    [OfficeLengthTransformation]
    public OfficeLength? MarginBottom { get; set; }

    /// <summary>PDF title metadata.</summary>
    [Parameter]
    public string? Title { get; set; }

    /// <summary>PDF author metadata.</summary>
    [Parameter]
    public string? Author { get; set; }

    /// <summary>PDF subject metadata.</summary>
    [Parameter]
    public string? Subject { get; set; }

    /// <summary>PDF keywords metadata.</summary>
    [Parameter]
    public string? Keywords { get; set; }

    /// <summary>Include page numbers in the generated PDF.</summary>
    [Parameter]
    public SwitchParameter IncludePageNumbers { get; set; }

    /// <summary>Page number text format.</summary>
    [Parameter]
    public string? PageNumberFormat { get; set; }

    /// <summary>Draw default borders for tables that do not specify borders.</summary>
    [Parameter]
    public SwitchParameter DefaultTableBorders { get; set; }

    /// <summary>Allow embedding fonts discovered on the current system.</summary>
    [Parameter]
    public SwitchParameter AllowSystemFontEmbedding { get; set; }

    /// <summary>Allow embedding installed fonts selected by a trusted Word document. System-font embedding must also be enabled.</summary>
    [Parameter]
    public SwitchParameter AllowDocumentFontEmbedding { get; set; }

    /// <summary>Chart handling: Strict (default) skips charts with formatting that cannot be drawn exactly; BestEffort draws the closest approximation and reports chart-approximation warnings.</summary>
    [Parameter]
    public OfficeChartFidelity? ChartFidelity { get; set; }

    /// <summary>How comments and tracked changes appear: AllMarkup (default) draws Word's markup pane with comment balloons for comments on body text (comments in headers, footers and notes are left out) and change bars, Inline shows revisions in the text without the pane, Final shows the document with revisions applied and comments left out.</summary>
    [Parameter]
    public WordPdfMarkupView? Markup { get; set; }

    /// <summary>Whose PDF pages to follow where Word for Windows and Word for Mac differ: Automatic (default) follows Word for Mac on macOS and Word for Windows elsewhere.</summary>
    [Parameter]
    public WordPdfWordEdition? WordEdition { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        foreach (OfficeLength? margin in new[] { MarginLeft, MarginTop, MarginRight, MarginBottom })
            if (margin.HasValue && margin.Value < OfficeLength.Zero) throw new PSArgumentOutOfRangeException("Margin", margin, "Margins must not be negative.");
        var options = new WordPdfExportOptions();
        if (PdfOptions != null) options.PdfOptions = PdfOptions.Clone();
        if (!string.IsNullOrWhiteSpace(Font)) options.PdfOptions.FontFamily = Font;
        if (PageSize.HasValue) options.PageSize = PageSize.Value;
        if (Orientation.HasValue) options.Orientation = Orientation.Value;
        if (FallbackPageSize.HasValue) options.FallbackPageSize = FallbackPageSize.Value;
        if (FallbackOrientation.HasValue) options.FallbackOrientation = FallbackOrientation.Value;
        if (HasMargins()) {
            OfficeInsets defaults = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Inches(1));
            options.Margins = new OfficeInsets(
                MarginLeft.HasValue ? MarginLeft.Value : defaults.Left,
                MarginTop.HasValue ? MarginTop.Value : defaults.Top,
                MarginRight.HasValue ? MarginRight.Value : defaults.Right,
                MarginBottom.HasValue ? MarginBottom.Value : defaults.Bottom);
        }
        if (!string.IsNullOrWhiteSpace(Title)) options.PdfOptions.Properties.Title = Title;
        if (!string.IsNullOrWhiteSpace(Author)) options.PdfOptions.Properties.Author = Author;
        if (!string.IsNullOrWhiteSpace(Subject)) options.PdfOptions.Properties.Subject = Subject;
        if (!string.IsNullOrWhiteSpace(Keywords)) options.PdfOptions.Properties.Keywords = Keywords;
        if (IsBound(nameof(IncludePageNumbers))) options.IncludePageNumbers = IncludePageNumbers.IsPresent;
        if (!string.IsNullOrWhiteSpace(PageNumberFormat)) options.PageNumberFormat = PageNumberFormat;
        if (IsBound(nameof(DefaultTableBorders))) options.DefaultTableBorders = DefaultTableBorders.IsPresent;
        if (IsBound(nameof(AllowSystemFontEmbedding))) options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding = AllowSystemFontEmbedding.IsPresent;
        if (IsBound(nameof(AllowDocumentFontEmbedding))) options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding = AllowDocumentFontEmbedding.IsPresent;
        if (ChartFidelity.HasValue) options.ChartRendering.Fidelity = ChartFidelity.Value;
        if (Markup.HasValue) options.Markup = Markup.Value;
        if (WordEdition.HasValue) options.WordEdition = WordEdition.Value;
        WriteObject(options);
    }

    private bool HasMargins() => MarginLeft.HasValue || MarginTop.HasValue || MarginRight.HasValue || MarginBottom.HasValue;
    private bool IsBound(string name) => MyInvocation.BoundParameters.ContainsKey(name);
}
