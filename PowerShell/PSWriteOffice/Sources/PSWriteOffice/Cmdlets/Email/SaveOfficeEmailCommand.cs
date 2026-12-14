using System.Management.Automation;
using OfficeIMO.Email;
using OfficeIMO.Email.Store;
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
[Cmdlet(VerbsData.Save, "OfficeEmail", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeEmailCommand : OfficeSaveCmdlet {
    /// <summary>Email document to save.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public EmailDocument Document { get; set; } = null!;

    /// <summary>Destination path.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Path { get; set; } = string.Empty;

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
        string output = ResolveOutputPath(Path);
        SaveDocument(output, "Save email artifact", () => Save(output));
    }

    private EmailWriteResult Save(string output) {
        EmailSaveOptions options = SaveOptions?.Clone() ?? new EmailSaveOptions();
        if (MyInvocation.BoundParameters.ContainsKey(nameof(AllowLoss))) options.LossPolicy = AllowLoss.IsPresent ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
        if (Format.HasValue) options.Format = Format;
        if (options.Format != EmailFileFormat.Emlx &&
            (options.Format.HasValue || !string.Equals(System.IO.Path.GetExtension(output), ".emlx", StringComparison.OrdinalIgnoreCase))) {
            return Document.Save(output, options);
        }
        options.Format = null;
        EmailWriteResult result = new EmailStoreEmlxWriter(new EmailStoreEmlxWriterOptions {
            LossPolicy = options.LossPolicy,
            FileConflict = options.FileConflict,
            MaxOutputBytes = options.MaxOutputBytes,
            Progress = options.Progress,
            MessageOptions = options
        }).Write(Document, output);
        if (result.HasErrors) result.ThrowIfLoss();
        return result;
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);
}
