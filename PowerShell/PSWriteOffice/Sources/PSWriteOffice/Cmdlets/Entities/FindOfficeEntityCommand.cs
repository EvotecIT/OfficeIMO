using System.Management.Automation;
using OfficeIMO.Entities;
using OfficeIMO.Reader;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Reader;

namespace PSWriteOffice.Cmdlets.Entities;

/// <summary>Finds identifiers in text or the extracted text of a supported document.</summary>
/// <example><summary>Find national identifiers in a document without returning their values.</summary>
/// <code>Find-OfficeEntity -Path ./contract.docx -Kind NationalId</code></example>
/// <example>
///   <summary>Find email addresses.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$text | Find-OfficeEntity -Entity Email -IncludeValue</code>
///   <para>Include matched values in the result.</para>
/// </example>
[Cmdlet(VerbsCommon.Find, "OfficeEntity", DefaultParameterSetName = "Text")]
[OutputType(typeof(PSObject))]
public sealed class FindOfficeEntityCommand : PSCmdlet {
    private EntityFinder _finder = null!;

    /// <summary>Text to inspect.</summary>
    [Parameter(ParameterSetName = "Text", Mandatory = true, ValueFromPipeline = true, Position = 0)]
    [AllowEmptyString] public string Text { get; set; } = null!;
    /// <summary>Document paths supporting wildcards.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true)]
    [SupportsWildcards] public string[] Path { get; set; } = null!;
    /// <summary>Document paths taken literally.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("FullName")] public string[] LiteralPath { get; set; } = null!;
    /// <summary>Entity kinds or scheme IDs. Omit to search the whole catalog.</summary>
    [Parameter] [Alias("Kind", "Scheme")] [ValidateNotNullOrEmpty] public string[]? Entity { get; set; }
    /// <summary>Lowest confidence to report.</summary>
    [Parameter] [ValidateRange(0.0, 1.0)] public double MinimumConfidence { get; set; } = 0.5;
    /// <summary>Return the source spelling and normalized and formatted values.</summary>
    [Parameter] public SwitchParameter IncludeValue { get; set; }

    /// <inheritdoc />
    protected override void BeginProcessing() => _finder = EntityCommands.Finder(Entity, MinimumConfidence);

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (ParameterSetName == "Text") {
            Inspect(Text, null);
            return;
        }
        bool literal = ParameterSetName == "LiteralPath";
        foreach (var file in OfficePath.ResolveInputs(this, literal ? LiteralPath : Path, literal)) {
            OfficeDocumentReadResult document;
            try {
                document = ReaderCommandUtilities.Reader.ReadDocument(file);
            } catch (Exception error) when (error is not (OperationCanceledException or PipelineStoppedException or ActionPreferenceStopException)) {
                WriteError(OfficeError.Create(error, "input-unreadable", file));
                continue;
            }
            if (ReaderCommandUtilities.HasSourceLimit(document)) WriteWarning("Document processing reached a source limit. Results may be incomplete.");
            Inspect(document.GetText(), file);
        }
    }

    private void Inspect(string text, string? file) {
        foreach (var match in EntityCommands.Find(_finder, text)) {
            var item = EntityCommands.Project(match.Validation, IncludeValue ? text.Substring(match.Start, match.Length) : null);
            item.Properties.Add(new PSNoteProperty("Path", file));
            item.Properties.Add(new PSNoteProperty("Start", match.Start));
            item.Properties.Add(new PSNoteProperty("Length", match.Length));
            item.Properties.Add(new PSNoteProperty("Confidence", match.Confidence));
            WriteObject(item);
        }
    }
}
