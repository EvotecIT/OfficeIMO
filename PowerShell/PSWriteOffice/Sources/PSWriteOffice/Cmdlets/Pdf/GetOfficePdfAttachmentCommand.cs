using System.Management.Automation;
using System.Security;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Lists the files embedded in a PDF. Use Export-OfficePdfAttachment to write them to files.</summary>
/// <example><summary>List the attachments of an invoice.</summary>
/// <code>Get-OfficePdfAttachment -Path ./invoice.pdf</code></example>
[Cmdlet(VerbsCommon.Get, "OfficePdfAttachment", DefaultParameterSetName = "Path")]
[OutputType(typeof(PdfExtractedAttachment))]
public sealed class GetOfficePdfAttachmentCommand : PSCmdlet {
    /// <summary>PDF file with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Literal PDF file, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();
    /// <summary>Live PDF document.</summary>
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true)]
    public PdfDocument? Document { get; set; }
    /// <summary>Password that opens an encrypted file.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }
    /// <summary>Read a file whose permissions restrict content extraction.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public SwitchParameter IgnorePermissionRestrictions { get; set; }
    /// <summary>Load options or a hashtable of their properties.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [OfficeOptionsTransformation(typeof(PdfLoadOptions))]
    public PdfLoadOptions? LoadOptions { get; set; }
    /// <summary>Attachment name or file name to select. All attachments by default.</summary>
    [Parameter]
    public string? Name { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() => PdfInspectionSource.Visit(this, ParameterSetName, Path, LiteralPath, Document, LoadOptions, Password, IgnorePermissionRestrictions, document => {
        foreach (var attachment in document.Attachments.Extract())
            if (PdfAttachmentSelection.Matches(attachment, Name)) WriteObject(attachment);
    });
}

internal static class PdfAttachmentSelection {
    internal static bool Matches(PdfExtractedAttachment attachment, string? name) => name == null
        || string.Equals(attachment.Name, name, StringComparison.OrdinalIgnoreCase)
        || string.Equals(attachment.FileName, name, StringComparison.OrdinalIgnoreCase)
        || string.Equals(attachment.UnicodeFileName, name, StringComparison.OrdinalIgnoreCase);
}
