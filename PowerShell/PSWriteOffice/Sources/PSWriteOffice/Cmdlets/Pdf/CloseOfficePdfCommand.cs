using System.Management.Automation;
using OfficeIMO.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Completes a live PDF document's lifetime without saving.</summary>
/// <example><summary>Finish using a PDF without writing pending changes.</summary>
/// <code>$pdf | Close-OfficePdf</code></example>
/// <example>
///   <summary>Read form values and close.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$pdf = Open-OfficePdf -Path .\Requests\Access-Request-4711.pdf
/// try {
///     Get-OfficePdfFormField -Document $pdf |
///         Select-Object Name, Value |
///         Export-Csv -Path .\Requests\Access-Request-4711.csv -NoTypeInformation
/// } finally {
///     Close-OfficePdf -Document $pdf
/// }</code>
///   <para>Opens a submitted form, exports its values for a ticket system and always releases the file, even if reading fails.</para>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficePdf", DefaultParameterSetName = "Document")]
[OutputType(typeof(void))]
public sealed class CloseOfficePdfCommand : PSCmdlet {
    /// <summary>Live PDF document to close.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document"), ValidateNotNull]
    public PdfDocument Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() => Document.Dispose();
}
