using System.Management.Automation;
using OfficeIMO.Email;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Saves an email document as EML, EMLX, MSG, or TNEF with fidelity diagnostics.</summary>
/// <example>
///   <summary>Save a message and report accepted loss.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeEmailSaveOptions -AllowLoss
/// $message | Save-OfficeEmail -Path .\Message.eml -SaveOptions $options -ReportVariable report
/// $report.NativeDiagnostics</code>
/// </example>
/// <example>
///   <summary>Convert Outlook messages to .eml.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Get-ChildItem -Path .\Export -Filter *.msg | ForEach-Object {
///     $mail = Open-OfficeEmail -LiteralPath $_.FullName
///     Save-OfficeEmail -Document $mail -Path (Join-Path .\Eml "$($_.BaseName).eml") -Format Eml -PassThru
/// }</code>
///   <para>Converts every .msg in a folder for a mail system that only imports MIME files.</para>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeEmail", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeEmailCommand : OfficeSaveCmdlet {
    /// <summary>Email document to save.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public EmailDocument Document { get; set; } = null!;

    /// <summary>Destination file. Defaults to the document's associated path.</summary>
    [Parameter(Position = 0), ValidateNotNullOrEmpty]
    public string? Path { get; set; }

    /// <summary>Optional explicit output format. By default it is inferred from the filename.</summary>
    [Parameter]
    public EmailFileFormat? Format { get; set; }

    /// <summary>Optional preservation, projection, encoding, and output limits.</summary>
    [Parameter]
    public EmailSaveOptions? SaveOptions { get; set; }

    /// <summary>Accept the content loss the save reports. Without it, a save that would lose content is refused.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string output = SavePath(Path, Document.FilePath);
        SaveDocument(output, "Save email artifact", () => Save(output));
    }

    private EmailSaveReport Save(string output) {
        EmailSaveOptions options = SaveOptions?.Clone() ?? new EmailSaveOptions();
        ApplySavePolicies(options, SaveOptions);
        if (Format.HasValue) options.Format = Format;
        return Document.Save(output, options);
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);
}
