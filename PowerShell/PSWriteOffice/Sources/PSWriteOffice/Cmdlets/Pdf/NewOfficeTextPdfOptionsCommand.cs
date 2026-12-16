using System.Management.Automation;
using System.Text;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Creates literal text decoding and PDF layout settings for Convert-OfficeDocument -To Pdf.</summary>
/// <para>Pass the result to Convert-OfficeDocument -Options when converting plain text files to PDF.</para>
/// <example><summary>Read UTF-16 text with four-column tabs.</summary><prefix>PS&gt; </prefix>
/// <code>$options = New-OfficeTextPdfOptions -Encoding utf-16 -TabSize 4
/// Convert-OfficeDocument -To Pdf -Path .\Report.txt -OutputPath .\Report.pdf -Options $options</code></example>
/// <example>
///   <summary>Archive server logs as PDF.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$text = New-OfficeTextPdfOptions -Encoding utf-8 -TabSize 4 -MaxPages 200
/// Get-ChildItem -Path .\Logs -Filter *.log | Convert-OfficeDocument -To Pdf -OutputDirectory .\Archive\Logs -Options $text</code>
///   <para>Reads the logs as UTF-8 and caps each PDF at 200 pages.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeTextPdfOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(PdfTextImportOptions))]
public sealed class NewOfficeTextPdfOptionsCommand : PSCmdlet {
    /// <summary>Encoding of the text: a name such as utf8 or unicode, a code page number or an Encoding object. Otherwise use a Unicode BOM or strict UTF-8.</summary>
    [Parameter(ParameterSetName = "Default")] [OfficeEncodingTransformation] public Encoding? Encoding { get; set; }
    /// <summary>Source columns per tab stop.</summary>
    [Parameter] [ValidateRange(1, 32)] public int TabSize { get; set; } = 8;
    /// <summary>Maximum decoded and expanded characters.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int MaxCharacters { get; set; } = 16 * 1024 * 1024;
    /// <summary>Maximum generated pages.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int MaxPages { get; set; } = 10_000;
    /// <summary>PDF fonts and page geometry; default is ten-point Courier.</summary>
    [Parameter] public PdfCreateOptions? PdfOptions { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new PdfTextImportOptions { EncodingName = Encoding?.WebName, TabSize = TabSize,
            MaxCharacters = MaxCharacters, MaxPages = MaxPages };
        if (PdfOptions != null) options.PdfOptions = PdfOptions.Clone();
        WriteObject(options.Clone());
    }
}
