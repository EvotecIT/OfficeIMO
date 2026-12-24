using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Permanently removes (redacts) text, pattern matches or areas from a PDF and writes a new PDF.</summary>
/// <example><summary>Redact a name everywhere it appears.</summary><code>Remove-OfficePdfContent -Path .\Contracts\MSA-Contoso.pdf -OutputPath .\Contracts\MSA-Redacted.pdf -Text 'Contoso Ltd'</code></example>
/// <example>
///   <summary>Redact a signature area.</summary>
///   <code>Remove-OfficePdfContent -Path .\Contracts\Signed-NDA.pdf -OutputPath .\Contracts\Signed-NDA-Shareable.pdf -Page 3 -X 72 -Y 90 -Width 240 -Height 60 -Label 'Signature'</code>
///   <para>Removes everything inside a rectangle on page 3, measured in points from the bottom-left corner of the page.</para>
/// </example>
[Cmdlet("Remove", "OfficePdfContent", DefaultParameterSetName = "Text", SupportsShouldProcess = true)]
[OutputType(typeof(object))]
public sealed class RemoveOfficePdfContentCommand : OfficeCmdlet {
    private readonly List<string> _inputs = new();
    /// <summary>PDF paths with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Text", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "TextDirectory", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "Pattern", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "Entity", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "PatternDirectory", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "EntityDirectory", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "Area", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "AreaDirectory", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "Rectangle", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "RectangleDirectory", Mandatory = true, Position = 0)]
    public string[]? Path { get; set; }
    /// <summary>Destination file for a single input.</summary>
    [Parameter(ParameterSetName = "Text", Mandatory = true)]
    [Parameter(ParameterSetName = "TextLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "Pattern", Mandatory = true)]
    [Parameter(ParameterSetName = "Entity", Mandatory = true)]
    [Parameter(ParameterSetName = "PatternLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "EntityLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "Area", Mandatory = true)]
    [Parameter(ParameterSetName = "AreaLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "Rectangle", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPath", Mandatory = true)]
    public string? OutputPath { get; set; }
    /// <summary>Literal text to find and redact.</summary>
    [Parameter(ParameterSetName = "Text", Mandatory = true)]
    [Parameter(ParameterSetName = "TextDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "TextLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "TextLiteralPathDirectory", Mandatory = true)]
    public string[]? Text { get; set; }
    /// <summary>Replaces -MatchCase.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "TextDirectory")]
    [Parameter(ParameterSetName = "TextLiteralPath")]
    [Parameter(ParameterSetName = "TextLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Pattern")]
    [Parameter(ParameterSetName = "Entity")]
    [Parameter(ParameterSetName = "PatternDirectory")]
    [Parameter(ParameterSetName = "EntityDirectory")]
    [Parameter(ParameterSetName = "PatternLiteralPath")]
    [Parameter(ParameterSetName = "EntityLiteralPath")]
    [Parameter(ParameterSetName = "PatternLiteralPathDirectory")]
    [Parameter(ParameterSetName = "EntityLiteralPathDirectory")]
    public SwitchParameter CaseSensitive { get; set; }
    /// <summary>Color of the redaction marks; black by default.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "TextDirectory")]
    [Parameter(ParameterSetName = "TextLiteralPath")]
    [Parameter(ParameterSetName = "TextLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Pattern")]
    [Parameter(ParameterSetName = "Entity")]
    [Parameter(ParameterSetName = "PatternDirectory")]
    [Parameter(ParameterSetName = "EntityDirectory")]
    [Parameter(ParameterSetName = "PatternLiteralPath")]
    [Parameter(ParameterSetName = "EntityLiteralPath")]
    [Parameter(ParameterSetName = "PatternLiteralPathDirectory")]
    [Parameter(ParameterSetName = "EntityLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Area")]
    [Parameter(ParameterSetName = "AreaDirectory")]
    [Parameter(ParameterSetName = "AreaLiteralPath")]
    [Parameter(ParameterSetName = "AreaLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Rectangle")]
    [Parameter(ParameterSetName = "RectangleDirectory")]
    [Parameter(ParameterSetName = "RectangleLiteralPath")]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory")]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? FillColor { get; set; }
    /// <summary>Draw marks only where content was removed, leaving areas without a match unpainted.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "TextDirectory")]
    [Parameter(ParameterSetName = "TextLiteralPath")]
    [Parameter(ParameterSetName = "TextLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Pattern")]
    [Parameter(ParameterSetName = "Entity")]
    [Parameter(ParameterSetName = "PatternDirectory")]
    [Parameter(ParameterSetName = "EntityDirectory")]
    [Parameter(ParameterSetName = "PatternLiteralPath")]
    [Parameter(ParameterSetName = "EntityLiteralPath")]
    [Parameter(ParameterSetName = "PatternLiteralPathDirectory")]
    [Parameter(ParameterSetName = "EntityLiteralPathDirectory")]
    public SwitchParameter OnlyPaintMatches { get; set; }
    /// <summary>Argument transformation also accepts a plain string (with a warning) or a PSCredential (its password).</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "TextDirectory")]
    [Parameter(ParameterSetName = "TextLiteralPath")]
    [Parameter(ParameterSetName = "TextLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Pattern")]
    [Parameter(ParameterSetName = "Entity")]
    [Parameter(ParameterSetName = "PatternDirectory")]
    [Parameter(ParameterSetName = "EntityDirectory")]
    [Parameter(ParameterSetName = "PatternLiteralPath")]
    [Parameter(ParameterSetName = "EntityLiteralPath")]
    [Parameter(ParameterSetName = "PatternLiteralPathDirectory")]
    [Parameter(ParameterSetName = "EntityLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Area")]
    [Parameter(ParameterSetName = "AreaDirectory")]
    [Parameter(ParameterSetName = "AreaLiteralPath")]
    [Parameter(ParameterSetName = "AreaLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Rectangle")]
    [Parameter(ParameterSetName = "RectangleDirectory")]
    [Parameter(ParameterSetName = "RectangleLiteralPath")]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory")]
    [OfficePasswordTransformation]
    public System.Security.SecureString? Password { get; set; }
    /// <summary>After successful authentication only; never bypasses a missing password.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "TextDirectory")]
    [Parameter(ParameterSetName = "TextLiteralPath")]
    [Parameter(ParameterSetName = "TextLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Pattern")]
    [Parameter(ParameterSetName = "Entity")]
    [Parameter(ParameterSetName = "PatternDirectory")]
    [Parameter(ParameterSetName = "EntityDirectory")]
    [Parameter(ParameterSetName = "PatternLiteralPath")]
    [Parameter(ParameterSetName = "EntityLiteralPath")]
    [Parameter(ParameterSetName = "PatternLiteralPathDirectory")]
    [Parameter(ParameterSetName = "EntityLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Area")]
    [Parameter(ParameterSetName = "AreaDirectory")]
    [Parameter(ParameterSetName = "AreaLiteralPath")]
    [Parameter(ParameterSetName = "AreaLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Rectangle")]
    [Parameter(ParameterSetName = "RectangleDirectory")]
    [Parameter(ParameterSetName = "RectangleLiteralPath")]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory")]
    public SwitchParameter IgnorePermissionRestrictions { get; set; }
    /// <summary>Native source parsing, authentication and resource settings.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "TextDirectory")]
    [Parameter(ParameterSetName = "TextLiteralPath")]
    [Parameter(ParameterSetName = "TextLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Pattern")]
    [Parameter(ParameterSetName = "Entity")]
    [Parameter(ParameterSetName = "PatternDirectory")]
    [Parameter(ParameterSetName = "EntityDirectory")]
    [Parameter(ParameterSetName = "PatternLiteralPath")]
    [Parameter(ParameterSetName = "EntityLiteralPath")]
    [Parameter(ParameterSetName = "PatternLiteralPathDirectory")]
    [Parameter(ParameterSetName = "EntityLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Area")]
    [Parameter(ParameterSetName = "AreaDirectory")]
    [Parameter(ParameterSetName = "AreaLiteralPath")]
    [Parameter(ParameterSetName = "AreaLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Rectangle")]
    [Parameter(ParameterSetName = "RectangleDirectory")]
    [Parameter(ParameterSetName = "RectangleLiteralPath")]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory")]
    [OfficeOptionsTransformation(typeof(PdfLoadOptions))]
    public PdfLoadOptions? LoadOptions { get; set; }
    /// <summary>Refuse to replace an existing output file.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "TextDirectory")]
    [Parameter(ParameterSetName = "TextLiteralPath")]
    [Parameter(ParameterSetName = "TextLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Pattern")]
    [Parameter(ParameterSetName = "Entity")]
    [Parameter(ParameterSetName = "PatternDirectory")]
    [Parameter(ParameterSetName = "EntityDirectory")]
    [Parameter(ParameterSetName = "PatternLiteralPath")]
    [Parameter(ParameterSetName = "EntityLiteralPath")]
    [Parameter(ParameterSetName = "PatternLiteralPathDirectory")]
    [Parameter(ParameterSetName = "EntityLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Area")]
    [Parameter(ParameterSetName = "AreaDirectory")]
    [Parameter(ParameterSetName = "AreaLiteralPath")]
    [Parameter(ParameterSetName = "AreaLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Rectangle")]
    [Parameter(ParameterSetName = "RectangleDirectory")]
    [Parameter(ParameterSetName = "RectangleLiteralPath")]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory")]
    public SwitchParameter NoClobber { get; set; }
    /// <summary>Return the edited PdfDocument instead of the FileInfo of each written file. A live document is always returned.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "TextDirectory")]
    [Parameter(ParameterSetName = "TextLiteralPath")]
    [Parameter(ParameterSetName = "TextLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Pattern")]
    [Parameter(ParameterSetName = "Entity")]
    [Parameter(ParameterSetName = "PatternDirectory")]
    [Parameter(ParameterSetName = "EntityDirectory")]
    [Parameter(ParameterSetName = "PatternLiteralPath")]
    [Parameter(ParameterSetName = "EntityLiteralPath")]
    [Parameter(ParameterSetName = "PatternLiteralPathDirectory")]
    [Parameter(ParameterSetName = "EntityLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Area")]
    [Parameter(ParameterSetName = "AreaDirectory")]
    [Parameter(ParameterSetName = "AreaLiteralPath")]
    [Parameter(ParameterSetName = "AreaLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Rectangle")]
    [Parameter(ParameterSetName = "RectangleDirectory")]
    [Parameter(ParameterSetName = "RectangleLiteralPath")]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory")]
    public SwitchParameter PassThru { get; set; }
    /// <summary>Destination folder; each output keeps its input file name.</summary>
    [Parameter(ParameterSetName = "TextDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "TextLiteralPathDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "PatternDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "EntityDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "PatternLiteralPathDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "EntityLiteralPathDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "AreaDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "AreaLiteralPathDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory", Mandatory = true)]
    public string? OutputDirectory { get; set; }
    /// <summary>Literal PDF paths, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(ParameterSetName = "TextLiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "TextLiteralPathDirectory", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "PatternLiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "EntityLiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "PatternLiteralPathDirectory", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "EntityLiteralPathDirectory", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "AreaLiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "AreaLiteralPathDirectory", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[]? LiteralPath { get; set; }
    /// <summary>Bounded regular expressions matched with the same case policy as Get-OfficePdfRedactionPlan.</summary>
    [Parameter(ParameterSetName = "Pattern", Mandatory = true)]
    [Parameter(ParameterSetName = "PatternDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "PatternLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "PatternLiteralPathDirectory", Mandatory = true)]
    public string[]? Pattern { get; set; }
    /// <summary>Entity kinds or scheme ids such as NationalId or PL.PESEL.</summary>
    [Parameter(ParameterSetName = "Entity", Mandatory = true)]
    [Parameter(ParameterSetName = "EntityDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "EntityLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "EntityLiteralPathDirectory", Mandatory = true)]
    [ValidateNotNullOrEmpty]
    public string[]? Entity { get; set; }
    /// <summary>Lowest confidence accepted for an entity match.</summary>
    [Parameter(ParameterSetName = "Entity")]
    [Parameter(ParameterSetName = "EntityDirectory")]
    [Parameter(ParameterSetName = "EntityLiteralPath")]
    [Parameter(ParameterSetName = "EntityLiteralPathDirectory")]
    [ValidateRange(0.0, 1.0)]
    public double MinimumConfidence { get; set; } = 0.5;
    /// <summary>Areas to redact, from New-OfficePdfRedactionArea.</summary>
    [Parameter(ParameterSetName = "Area", Mandatory = true)]
    [Parameter(ParameterSetName = "AreaDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "AreaLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "AreaLiteralPathDirectory", Mandatory = true)]
    public PdfRedactionArea[]? Area { get; set; }
    /// <summary>Pages that get the area, such as 3, 2-4 or 1,3.</summary>
    [Parameter(ParameterSetName = "Rectangle", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory", Mandatory = true)]
    [OfficePageRangeTransformation]
    public OfficePageRange? Page { get; set; }
    /// <summary>X coordinate of the left edge of a single area to redact, in native PDF page space.</summary>
    [Parameter(ParameterSetName = "Rectangle", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory", Mandatory = true)]
    [OfficeLengthTransformation]
    public OfficeLength? X { get; set; }
    /// <summary>Y coordinate of the bottom edge of a single area to redact, in native PDF page space.</summary>
    [Parameter(ParameterSetName = "Rectangle", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory", Mandatory = true)]
    [OfficeLengthTransformation]
    public OfficeLength? Y { get; set; }
    /// <summary>Width of a single area to redact.</summary>
    [Parameter(ParameterSetName = "Rectangle", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory", Mandatory = true)]
    [OfficeLengthTransformation]
    public OfficeLength? Width { get; set; }
    /// <summary>Height of a single area to redact.</summary>
    [Parameter(ParameterSetName = "Rectangle", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory", Mandatory = true)]
    [OfficeLengthTransformation]
    public OfficeLength? Height { get; set; }
    /// <summary>Text shown on the redaction mark.</summary>
    [Parameter(ParameterSetName = "Rectangle")]
    [Parameter(ParameterSetName = "RectangleDirectory")]
    [Parameter(ParameterSetName = "RectangleLiteralPath")]
    [Parameter(ParameterSetName = "RectangleLiteralPathDirectory")]
    public string? Label { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        _inputs.AddRange(OfficePath.ResolveInputs(this, LiteralPath ?? Path ?? Array.Empty<string>(), LiteralPath != null));
    }

    /// <inheritdoc />
    protected override void EndProcessing() {
        foreach (var pair in PdfFileCommandInputs.Resolve(this, null, _inputs.ToArray(), OutputPath, OutputDirectory, NoClobber)) {
            if (!ShouldProcess(pair.Output, "Remove PDF content permanently")) continue;
            var document = PdfDocument.Load(pair.Input, PdfRedactionCommandOptions.ReadOptions(LoadOptions, Password, OfficeSwitch.Get(MyInvocation.BoundParameters, nameof(IgnorePermissionRestrictions))));
            bool transferred = false;
            try {
                var options = new PdfRedactionApplyOptions { FillColor = FillColor ?? OfficeColor.Black, PaintUnmatchedAreas = !OnlyPaintMatches };
                if (Text != null || Pattern != null || Entity != null) {
                    var search = PdfRedactionCommandOptions.Create(Text, Pattern, CaseSensitive.IsPresent, Entity, MinimumConfidence);
                    var plan = document.Redactions.Search(search);
                    if (!plan.HasMatches) throw new PSInvalidOperationException("No PDF text matched. The output was not written.");
                    document.Redactions.Apply(plan, options).ThrowIfUnverified();
                } else {
                    var areas = Area ?? Page!.Selection.Resolve(document.Pages.Count)
                    .Select(page => new PdfRedactionArea(page, X!.Value.ToPoints(), Y!.Value.ToPoints(), Width!.Value.ToPoints(), Height!.Value.ToPoints(), Label)).ToArray();
                    foreach (var finding in document.Redactions.Plan(areas).Findings) {
                        if (finding.Code == "redaction-plan-text-copies") WriteWarning(finding.Message);
                    }
                    document.Redactions.Apply(areas, options);
                }
                PdfCommandUtilities.EnsureDirectory(pair.Output);
                document.Save(pair.Output, new PdfSaveOptions { FileConflict = NoClobber
                    ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace });
                WriteObject(PassThru ? (object)document : new FileInfo(pair.Output));
                transferred = PassThru.IsPresent;
            } finally { if (!transferred) document.Dispose(); }
        }
    }
}
