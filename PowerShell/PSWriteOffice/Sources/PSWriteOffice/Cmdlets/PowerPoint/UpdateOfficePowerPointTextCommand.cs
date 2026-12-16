using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Replaces text in the selected slide or document, including tables by default.</summary>
/// <para>Uses the current slide inside PowerPointSlide and the current document inside an open document block. Pattern is a regular expression unless SimpleMatch is set, and matching ignores case unless CaseSensitive is set. Notes are included only with IncludeNotes.</para>
/// <example><summary>Update tokens across an existing deck.</summary>
/// <code>Open-OfficePowerPoint -Path .\Account-Review.pptx {
///     Update-OfficePowerPointText '{{Customer}}' 'Northwind Traders' -SimpleMatch -IncludeNotes
/// }</code></example>
/// <example><summary>Update a slide while preserving its table data.</summary>
/// <code>$count = Update-OfficePowerPointText -Document $deck -Slide 2 -Pattern 'FY(\d\d)' -Replacement 'Fiscal $1' -NoTables -PassThru</code></example>
[Cmdlet(VerbsData.Update, "OfficePowerPointText", DefaultParameterSetName = "Document")]
[OutputType(typeof(int))]
public sealed class UpdateOfficePowerPointTextCommand : OfficeMutationCmdlet {
    /// <summary>Document to update or to resolve a one-based slide position against; omission uses the current block.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public PowerPointDocument? Document { get; set; }

    /// <summary>Native slide or one-based slide position; omission updates the current slide or whole document.</summary>
    [Parameter, PowerPointSlideTransformation]
    public PowerPointSlideSelector? Slide { get; set; }

    /// <summary>Regular expression to find, or literal text with <c>-SimpleMatch</c>.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateNotNullOrEmpty]
    public string Pattern { get; set; } = string.Empty;

    /// <summary>Replacement text; a regular-expression replacement may refer to captured groups such as <c>$1</c>. Null clears each match.</summary>
    [Parameter(Mandatory = true, Position = 1), AllowNull, AllowEmptyString]
    public string? Replacement { get; set; }

    /// <summary>Match Pattern as literal text instead of a regular expression.</summary>
    [Parameter]
    public SwitchParameter SimpleMatch { get; set; }

    /// <summary>Use case-sensitive matching. Omission ignores case.</summary>
    [Parameter]
    public SwitchParameter CaseSensitive { get; set; }

    /// <summary>Leave table cell text unchanged.</summary>
    [Parameter]
    public SwitchParameter NoTables { get; set; }

    /// <summary>Include speaker notes in the replacement operation.</summary>
    [Parameter]
    public SwitchParameter IncludeNotes { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try {
            var document = Document ?? OfficeDocumentContext.Find<PowerPointDocument>();
            var slide = Slide?.Resolve(document);
            if (Slide == null && Document == null) slide = PowerPointContentScope.Current?.NativeSlide;
            var options = new PowerPointTextSearchOptions {
                MatchCase = CaseSensitive.IsPresent,
                MatchMode = SimpleMatch.IsPresent ? OfficeTextMatchMode.Literal : OfficeTextMatchMode.RegularExpression,
                IncludeTables = !NoTables, IncludeNotes = IncludeNotes
            };
            int replacements = slide != null
                ? slide.ReplaceAll(Pattern, Replacement ?? string.Empty, options)
                : (document ?? throw new ArgumentException("Supply Document or Slide, or invoke this command inside a PowerPoint content block."))
                    .ReplaceAll(Pattern, Replacement ?? string.Empty, options);
            WritePassThru(replacements);
        } catch (Exception error) {
            if (error is PipelineStoppedException or ActionPreferenceStopException) throw;
            if (PowerPointContentScope.Current != null)
                ThrowTerminatingError(OfficeError.Create(error, "powerpoint-text-replace-failed", Document ?? (object?)Slide, ErrorCategory.InvalidArgument));
            WriteError(new ErrorRecord(error, "PowerPointUpdateTextFailed", ErrorCategory.InvalidOperation, Document ?? (object?)Slide));
        }
    }
}
