using System.Management.Automation;
using OfficeIMO.OneNote;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.OneNote;

/// <summary>Closes a OneNote section or notebook that Open-OfficeOneNote returned, releasing what it holds.</summary>
/// <example><summary>Close a section after reading its pages.</summary>
/// <code>$section = Open-OfficeOneNote -Path .\Operations.one
/// $section.Pages | Select-Object Title
/// $section | Close-OfficeOneNote</code></example>
/// <example>
///   <summary>Close the selected section.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Close-OfficeOneNote -Section $section</code>
///   <para>Closes the object returned by Open-OfficeOneNote.</para>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficeOneNote", DefaultParameterSetName = "Section", SupportsShouldProcess = true)]
[OutputType(typeof(void))]
public sealed class CloseOfficeOneNoteCommand : OfficeCmdlet {
    /// <summary>Section to close.</summary>
    [Parameter(ParameterSetName = "Section", Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public OneNoteSection? Section { get; set; }

    /// <summary>Notebook to close.</summary>
    [Parameter(ParameterSetName = "Notebook", Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public OneNoteNotebook? Notebook { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        IDisposable target = (IDisposable?)Section ?? Notebook!;
        if (!ShouldProcess(Section?.FilePath ?? Notebook?.FilePath ?? "OneNote document", "Close OneNote document")) return;
        target.Dispose();
    }
}
