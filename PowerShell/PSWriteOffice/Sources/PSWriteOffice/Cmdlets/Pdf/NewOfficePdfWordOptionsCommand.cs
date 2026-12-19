using OfficeIMO.Pdf.Word;
using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Creates discoverable PDF-to-Word reconstruction settings.</summary>
/// <example><summary>Reconstruct editable Word content while omitting images.</summary>
/// <code>$options = New-OfficePdfWordOptions -ImageImport None
/// Convert-OfficeDocument -Path ./Source.pdf -To Word -OutputPath ./Rebuilt.docx -Options $options</code></example>
/// <example><summary>Import tables without the surrounding paragraphs.</summary>
/// <code>$options = New-OfficePdfWordOptions -TablesOnly
/// Convert-OfficeDocument -Path ./Tables.pdf -To Word -OutputPath ./Tables.docx -Options $options</code></example>
[Cmdlet(VerbsCommon.New, "OfficePdfWordOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(PdfWordExportOptions))]
public sealed class NewOfficePdfWordOptionsCommand : OfficeCmdlet {
    /// <summary>Use the built-in tables-only import profile.</summary>
    [Parameter(ParameterSetName = "Default")] public SwitchParameter TablesOnly { get; set; }
    /// <summary>Copy PDF metadata into Word properties.</summary>
    [Parameter] public SwitchParameter IncludeMetadata { get; set; }
    /// <summary>Represent source pages with Word page breaks.</summary>
    [Parameter] public SwitchParameter PreservePageBreaks { get; set; }
    /// <summary>Represent empty PDF pages.</summary>
    [Parameter] public SwitchParameter IncludeEmptyPages { get; set; }
    /// <summary>Exclude detected headings.</summary>
    [Parameter] public SwitchParameter NoHeadings { get; set; }
    /// <summary>Exclude detected paragraphs.</summary>
    [Parameter] public SwitchParameter NoParagraphs { get; set; }
    /// <summary>Order of reconstructed content: Logical (default) accounts for crop boxes, rotation and columns; TopToBottom keeps the earlier page sort.</summary>
    [Parameter] public PdfWordReadingOrder? ReadingOrder { get; set; }
    /// <summary>Exclude detected lists.</summary>
    [Parameter] public SwitchParameter NoLists { get; set; }
    /// <summary>Exclude detected tables.</summary>
    [Parameter] public SwitchParameter NoTables { get; set; }
    /// <summary>Do not create Word headers and footers. Text repeated at the page edges stays in the document body; header and footer text marked as a PDF artifact is left out and reported, unless the read options include artifact text.</summary>
    [Parameter] public SwitchParameter NoHeadersAndFooters { get; set; }
    /// <summary>Exclude safe URI links.</summary>
    [Parameter] public SwitchParameter NoUriLinks { get; set; }
    /// <summary>Exclude supported internal links.</summary>
    [Parameter] public SwitchParameter NoInternalLinks { get; set; }
    /// <summary>Prefix for generated Word bookmarks.</summary>
    [Parameter] public string? BookmarkPrefix { get; set; }
    /// <summary>Allowed absolute hyperlink URI schemes.</summary>
    [Parameter] public string[]? AllowedHyperlinkUriScheme { get; set; }
    /// <summary>How images reach Word: Embedded (default), EmbeddedWithPlaceholders for images that cannot be embedded, Placeholders instead of pixels, or None.</summary>
    [Parameter] public PdfWordImageImport? ImageImport { get; set; }
    /// <summary>Where embedded images sit: Inline at the PDF placement size (default), InlineIntrinsicSize, Positioned or PositionedIntrinsicSize.</summary>
    [Parameter] public PdfWordImagePlacement? ImagePlacement { get; set; }
    /// <summary>Represent AcroForm widgets with editable placeholders.</summary>
    [Parameter] public SwitchParameter IncludeFormFieldPlaceholders { get; set; }
    /// <summary>Maximum body rows imported per table; omit to import all rows.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxTableRows { get; set; }
    /// <summary>Word table style for imported tables.</summary>
    [Parameter] public WordTableStyle? TableStyle { get; set; }
    /// <summary>Repeat inferred table header rows.</summary>
    [Parameter] public SwitchParameter RepeatHeaderRows { get; set; }
    /// <summary>Fit imported tables to page width.</summary>
    [Parameter] public SwitchParameter FitTablesToPageWidth { get; set; }
    /// <summary>Right-align inferred numeric columns.</summary>
    [Parameter] public SwitchParameter AlignNumericColumns { get; set; }
    /// <summary>Text used when no supported content is detected.</summary>
    [Parameter] public string? EmptyDocumentMessage { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        PdfWordExportOptions options = TablesOnly.IsPresent ? PdfWordExportOptions.CreateTablesOnly() : new PdfWordExportOptions();
        Apply(nameof(IncludeMetadata), value => options.IncludeMetadata = value);
        Apply(nameof(PreservePageBreaks), value => options.PreservePageBreaks = value);
        Apply(nameof(IncludeEmptyPages), value => options.IncludeEmptyPages = value);
        Apply(nameof(NoHeadings), value => options.ImportHeadings = !value);
        Apply(nameof(NoParagraphs), value => options.ImportParagraphs = !value);
        if (ReadingOrder.HasValue) options.ReadingOrder = ReadingOrder.Value;
        Apply(nameof(NoLists), value => options.ImportLists = !value);
        Apply(nameof(NoTables), value => options.ImportTables = !value);
        Apply(nameof(NoHeadersAndFooters), value => options.ImportHeadersAndFooters = !value);
        Apply(nameof(NoUriLinks), value => options.ImportUriLinks = !value);
        Apply(nameof(NoInternalLinks), value => options.ImportInternalLinks = !value);
        if (ImageImport.HasValue) options.ImageImport = ImageImport.Value;
        if (ImagePlacement.HasValue) options.ImagePlacement = ImagePlacement.Value;
        Apply(nameof(IncludeFormFieldPlaceholders), value => options.IncludeFormFieldPlaceholders = value);
        Apply(nameof(RepeatHeaderRows), value => options.RepeatHeaderRows = value);
        Apply(nameof(FitTablesToPageWidth), value => options.FitTablesToPageWidth = value);
        Apply(nameof(AlignNumericColumns), value => options.AlignNumericColumns = value);
        if (!string.IsNullOrWhiteSpace(BookmarkPrefix)) options.BookmarkPrefix = BookmarkPrefix!;
        if (AllowedHyperlinkUriScheme != null) {
            options.AllowedHyperlinkUriSchemes.Clear();
            foreach (string scheme in AllowedHyperlinkUriScheme) if (!string.IsNullOrWhiteSpace(scheme)) options.AllowedHyperlinkUriSchemes.Add(scheme);
        }
        options.MaxTableRows = MaxTableRows ?? options.MaxTableRows;
        if (TableStyle.HasValue) options.TableStyle = TableStyle.Value;
        if (EmptyDocumentMessage != null) options.EmptyDocumentMessage = EmptyDocumentMessage;
        WriteObject(options);
    }

    private void Apply(string name, System.Action<bool> setter) {
        if (BoundSwitch(name) is bool value) setter(value);
    }
}
