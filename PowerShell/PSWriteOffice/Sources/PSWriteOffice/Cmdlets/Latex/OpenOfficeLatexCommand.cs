using PSWriteOffice.Foundation;
using PSWriteOffice.Services;
using System.Management.Automation;
using OfficeIMO.Latex;

namespace PSWriteOffice.Cmdlets.Latex;

/// <summary>Parses a LaTeX file or source string into OfficeIMO's native document model, with its parser diagnostics on <c>Diagnostics</c>.</summary>
/// <example>
///   <summary>Open a LaTeX file</summary>
///   <code>$doc = Open-OfficeLatex -Path .\paper.tex</code>
///   <para>Parses the file into a LatexDocument.</para>
/// </example>
/// <example>
///   <summary>Check a thesis for parse problems</summary>
///   <code>Get-ChildItem -Path .\thesis\chapters -Filter *.tex | ForEach-Object {
///     $doc = Open-OfficeLatex -LiteralPath $_.FullName
///     [pscustomobject]@{ File = $_.Name; Diagnostics = $doc.Diagnostics.Count }
/// }</code>
///   <para>Counts the parse diagnostics for each chapter file.</para>
/// </example>
[Cmdlet(VerbsCommon.Open, "OfficeLatex", DefaultParameterSetName = ParameterSetPath)]
[OutputType(typeof(LatexDocument))]
public sealed class OpenOfficeLatexCommand : PSCmdlet
{
    private const string ParameterSetPath = "Path";
    private const string ParameterSetText = "Text";

    /// <summary>Path to a LaTeX file.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    public string Path { get; set; } = string.Empty;

    /// <summary>Exact input path without wildcard expansion.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName")]
    public string LiteralPath { get; set; } = string.Empty;


    /// <summary>LaTeX source text.</summary>
    [Parameter(Mandatory = true, ParameterSetName = ParameterSetText)]
    public string Text { get; set; } = string.Empty;

    /// <summary>Load options, or a hashtable of their properties: parser settings, limits and encoding.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(LatexLoadOptions)), ValidateNotNull]
    public LatexLoadOptions? LoadOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (ParameterSetName == "Text") { ReadPath(null); return; }
        foreach (var path in OfficePath.ResolveInput(SessionState, ParameterSetName == "LiteralPath" ? LiteralPath : Path, ParameterSetName == "LiteralPath")) ReadPath(path);
    }
    private void ReadPath(string? inputPath) {
        LatexDocument result;
        if (ParameterSetName != ParameterSetText)
        {
            var path = inputPath!;
            if (!File.Exists(path)) throw new FileNotFoundException($"File '{path}' was not found.", path);
            result = LatexDocument.Load(path, LoadOptions);
        }
        else
        {
            result = LatexDocument.Parse(Text ?? string.Empty, LoadOptions);
        }
        WriteObject(result);
    }
}
