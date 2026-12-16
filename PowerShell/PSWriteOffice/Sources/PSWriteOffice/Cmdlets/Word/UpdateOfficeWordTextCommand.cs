using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Replaces text in a Word document.</summary>
/// <para>Supports direct document objects, file paths, and the active DSL document. Body, table, header, footer and note text,
/// including hyperlink display text, is always searched; hyperlink addresses, anchors (with the bookmarks they point to) and
/// screen tips are updated when requested.</para>
/// <example>
///   <summary>Replace text in an open document.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$count = $doc | Update-OfficeWordText -Pattern 'FY24' -Replacement 'FY25' -SimpleMatch -PassThru</code>
///   <para>Updates matching text in the loaded document and returns the number of replacements.</para>
/// </example>
/// <example>
///   <summary>Replace hyperlink targets in a file.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Update-OfficeWordText -Path .\Report.docx -Pattern 'old\.example\.com' -Replacement 'new.example.com' -IncludeHyperlinkUri</code>
///   <para>Loads the document, updates matching hyperlink URLs, saves the file, and closes it.</para>
/// </example>
[Cmdlet(VerbsData.Update, "OfficeWordText", DefaultParameterSetName = ParameterSetAuto, SupportsShouldProcess = true)]
[OutputType(typeof(int))]
public sealed class UpdateOfficeWordTextCommand : PSWriteOffice.Cmdlets.OfficeMutationCmdlet {
    private const string ParameterSetAuto = "Context";
    private const string ParameterSetDocument = "Document";
    private const string ParameterSetPath = "Path";

    /// <summary>Document to update.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public WordDocument? Document { get; set; }

    /// <summary>Path to the .docx file to update in place.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = ParameterSetPath)]
    [Alias("InputPath", "FilePath")]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Literal input files, including FileInfo.FullName.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();

    /// <summary>Regular expression to find, or literal text with <c>-SimpleMatch</c>.</summary>
    [Parameter(Mandatory = true, Position = 1)]
    public string Pattern { get; set; } = string.Empty;

    /// <summary>Replacement text; a regular-expression replacement may refer to captured groups such as <c>$1</c>.</summary>
    [Parameter(Mandatory = true, Position = 2)]
    [AllowNull, AllowEmptyString]
    public string? Replacement { get; set; }

    /// <summary>Match Pattern as literal text instead of a regular expression.</summary>
    [Parameter]
    public SwitchParameter SimpleMatch { get; set; }

    /// <summary>Use case-sensitive matching. Omission ignores case.</summary>
    [Parameter]
    public SwitchParameter CaseSensitive { get; set; }

    /// <summary>Also replace hyperlink addresses. A replacement that does not form a valid URI leaves that address unchanged.</summary>
    [Parameter]
    public SwitchParameter IncludeHyperlinkUri { get; set; }

    /// <summary>Also replace hyperlink anchors and the names of the bookmarks they point to.</summary>
    [Parameter]
    public SwitchParameter IncludeHyperlinkAnchor { get; set; }

    /// <summary>Also replace hyperlink tooltips.</summary>
    [Parameter]
    public SwitchParameter IncludeHyperlinkTooltip { get; set; }

    /// <summary>Open the file after saving when using <c>-Path</c>.</summary>
    [Parameter(ParameterSetName = ParameterSetPath), Parameter(ParameterSetName = "LiteralPath")]
    public SwitchParameter Show { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (ParameterSetName == ParameterSetPath || ParameterSetName == "LiteralPath") {
            foreach (var input in OfficePath.ResolveInputs(this, ParameterSetName == "LiteralPath" ? LiteralPath : Path, ParameterSetName == "LiteralPath"))
                Update(input);
        } else Update(null);
    }

    private void Update(string? inputPath) {
        if (string.IsNullOrEmpty(Pattern)) {
            throw new PSArgumentException("Provide a pattern to replace.", nameof(Pattern));
        }

        WordDocument? document = null;
        var dispose = false;

        try {
            switch (ParameterSetName) {
                case ParameterSetDocument:
                    document = Document;
                    break;
                case "LiteralPath":
                case ParameterSetPath:
                    var resolvedPath = inputPath!;
                    if (!ShouldProcess(resolvedPath, "Update Word document text")) {
                        return;
                    }

                    document = WordDocumentService.LoadDocument(resolvedPath, readOnly: false, autoSave: false);
                    dispose = true;
                    break;
                default:
                    document = WordDslContext.Current?.Document ?? WordDocumentService.GetCurrentTrackedDocument();
                    break;
            }

            if (document == null) {
                throw new InvalidOperationException("Specify -Document, -Path, or run inside New-OfficeWord.");
            }

            if (inputPath == null && !ShouldProcess(GetDocumentTarget(document), "Update Word document text")) {
                return;
            }

            var replacements = document.ReplaceAll(Pattern, Replacement ?? string.Empty, new WordTextSearchOptions {
                MatchCase = CaseSensitive.IsPresent,
                MatchMode = SimpleMatch.IsPresent ? OfficeTextMatchMode.Literal : OfficeTextMatchMode.RegularExpression,
                IncludeHyperlinkAddresses = IncludeHyperlinkUri.IsPresent,
                IncludeHyperlinkAnchors = IncludeHyperlinkAnchor.IsPresent,
                IncludeHyperlinkTooltips = IncludeHyperlinkTooltip.IsPresent
            });

            if (inputPath != null) {
                WordDocumentService.SaveDocument(document, Show.IsPresent, null);
                dispose = false;
            }

            WritePassThru(replacements);
        } finally {
            if (dispose && document != null) {
                WordDocumentService.CloseDocument(document);
            }
        }
    }

    private static string GetDocumentTarget(WordDocument document) {
        return !string.IsNullOrWhiteSpace(document.FilePath)
            ? document.FilePath!
            : "Word document";
    }
}
