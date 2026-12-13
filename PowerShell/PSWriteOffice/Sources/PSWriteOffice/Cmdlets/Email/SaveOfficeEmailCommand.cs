using System.Management.Automation;
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Saves an email document as EML, EMLX, MSG, or TNEF with fidelity diagnostics.</summary>
/// <example>
///   <summary>Save a message and report accepted loss.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeEmailWriterOptions -AllowLoss
/// $message | Save-OfficeEmail -Path .\Message.eml -Options $options -PassThru</code>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeEmail", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(EmailWriteResult))]
public sealed class SaveOfficeEmailCommand : OfficeMutationCmdlet {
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
    public EmailWriterOptions? Options { get; set; }

    private EmailStoreEmlxWriterOptions CreateEmlxOptions() {
        if (Options == null) return new EmailStoreEmlxWriterOptions();
        return new EmailStoreEmlxWriterOptions {
            LossPolicy = Options.LossPolicy,
            FileConflict = Options.FileConflict,
            MaxOutputBytes = Options.MaxOutputBytes,
            Progress = Options.Progress,
            MessageOptions = Options
        };
    }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var output = SessionState.Path.GetUnresolvedProviderPathFromPSPath(Path);
        if (!ShouldProcess(output, "Save email artifact")) return;
        Directory.CreateDirectory(System.IO.Path.GetDirectoryName(output) ?? SessionState.Path.CurrentFileSystemLocation.Path);
        if (Format == EmailFileFormat.Emlx ||
            (!Format.HasValue && string.Equals(System.IO.Path.GetExtension(output), ".emlx", System.StringComparison.OrdinalIgnoreCase))) {
            var writer = new EmailStoreEmlxWriter(CreateEmlxOptions());
            var result = writer.Write(Document, output);
            if (result.HasErrors) {
                result.ThrowIfLoss();
            }

            WritePassThru(result);
            return;
        }

        var saveResult = Format.HasValue
            ? Document.Save(output, Format.Value, Options)
            : Document.Save(output, Options);
        WritePassThru(saveResult);
    }
}
