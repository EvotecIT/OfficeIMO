using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO.OneNote;

namespace PSWriteOffice.Cmdlets.OneNote;

/// <summary>Reads an offline OneNote section, notebook hierarchy, or packaged notebook.</summary>
/// <example>
///   <summary>Read a OneNote section and inspect its pages.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$section = Open-OfficeOneNote -Path .\Operations.one
/// $section.Pages | Select-Object Title, CreatedUtc, LastModifiedUtc</code>
/// </example>
/// <example>
///   <summary>Find recently changed pages.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$section = Open-OfficeOneNote -Path .\Notebooks\Operations.one
/// $section.Pages | Where-Object LastModifiedUtc -gt (Get-Date).ToUniversalTime().AddDays(-7) | Select-Object Title, LastModifiedUtc
/// Convert-OfficeDocument -Path .\Notebooks\Operations.one -To Markdown -OutputPath .\Notebooks\Operations.md</code>
///   <para>Lists the pages edited in the last week, then exports the section to Markdown.</para>
/// </example>
[Cmdlet(VerbsCommon.Open, "OfficeOneNote", DefaultParameterSetName = "Path")]
[OutputType(typeof(OneNoteSection), typeof(OneNoteNotebook))]
public sealed class OpenOfficeOneNoteCommand : PSCmdlet
{
    /// <summary>Path to a .one section, .onetoc2 notebook index, or .onepkg archive.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    public string Path { get; set; } = string.Empty;

    /// <summary>Exact input path without wildcard expansion.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName")]
    public string LiteralPath { get; set; } = string.Empty;


    /// <summary>Load options, or a hashtable of their properties: input, object and asset limits and validation.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(OneNoteLoadOptions)), ValidateNotNull]
    public OneNoteLoadOptions? LoadOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        foreach (var path in OfficePath.ResolveInput(SessionState, ParameterSetName == "LiteralPath" ? LiteralPath : Path, ParameterSetName == "LiteralPath", allowDirectory: true)) ReadPath(path);
    }
    private void ReadPath(string inputPath) {
        WriteObject(OneNoteCommandUtilities.Read(inputPath, LoadOptions));
    }
}
