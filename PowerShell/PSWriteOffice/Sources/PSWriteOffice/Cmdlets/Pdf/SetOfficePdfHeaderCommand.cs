using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Composes running PDF Header text, child runs or the native builder inside New-OfficePdf.</summary>
/// <example><summary>Add a styled running Header.</summary>
/// <code>New-OfficePdf ./Report.pdf { Set-OfficePdfHeader { PdfText 'Internal' -Italic }; PdfParagraph 'Report' }</code></example>
/// <example>
///   <summary>Build a header from runs and a logo.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficePdf -Path .\Reports\Quarterly-Ops.pdf {
///     Set-OfficePdfHeader -Alignment Right {
///         PdfImage .\Branding\Logo.png -Height 0.8cm
///         PdfText ' Quarterly operations report' -Bold
///     }
///     PdfHeading 'Quarterly operations report'
/// }</code>
///   <para>Combines a logo and a bold report name, aligned right, using child commands.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficePdfHeader", DefaultParameterSetName = "Text")]
[OutputType(typeof(void))]
public sealed class SetOfficePdfHeaderCommand : PSCmdlet {
    /// <summary>Running text supporting {page} and {pages} tokens.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Text"), AllowEmptyString]
    public string Text { get; set; } = string.Empty;
    /// <summary>Styled PdfText child commands.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Content")]
    public ScriptBlock? Content { get; set; }
    /// <summary>Advanced native Header builder, passed as the script argument.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Builder")]
    public ScriptBlock? Compose { get; set; }
    /// <summary>Text alignment.</summary>
    [Parameter(ParameterSetName = "Text"), Parameter(ParameterSetName = "Content")]
    public OfficeAlignment Alignment { get; set; } = OfficeAlignment.Center;
    /// <summary>Text size; bare numbers mean points.</summary>
    [Parameter(ParameterSetName = "Text"), Parameter(ParameterSetName = "Content"), OfficeLengthTransformation]
    public OfficeLength? Size { get; set; }
    /// <summary>Pages the header appears on: Default (every page without its own variant), First or Even.</summary>
    [Parameter(ParameterSetName = "Text"), Parameter(ParameterSetName = "Content")]
    public OfficeHeaderFooterKind Type { get; set; } = OfficeHeaderFooterKind.Default;
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var runs = new PdfRunningTextContent();
        if (Content != null) {
            using (OfficeDocumentContext.Push(runs)) Content.InvokeReturnAsIs();
        }
        var compose = Compose?.GetNewClosure();
        string text = Text;
        OfficeHeaderFooterKind kind = Type;
        PdfDslContext.Require(this).ConfigurePage(page => page.Header(builder => {
            if (compose != null) { compose.Invoke(builder); return; }
            builder.Alignment(Alignment);
            if (Size.HasValue) builder.FontSize(Size.Value);
            if (Content == null) {
                if (kind == OfficeHeaderFooterKind.First) builder.FirstPageText(text);
                else if (kind == OfficeHeaderFooterKind.Even) builder.EvenPagesText(text);
                else builder.Text(text);
            } else {
                System.Action<PdfHeaderTextBuilder> add = runs.Apply;
                if (kind == OfficeHeaderFooterKind.First) builder.FirstPageText(add);
                else if (kind == OfficeHeaderFooterKind.Even) builder.EvenPagesText(add);
                else builder.Text(add);
            }
        }));
    }
}
