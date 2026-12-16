using System.Management.Automation;
using OfficeIMO.Markdown;
using OfficeIMO.PowerPoint;
using OfficeIMO.Workflows;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Creates native Markdown slide boundaries, speaker-note, front-matter and image policies.</summary>
/// <example><summary>Start slides at level-two headings.</summary><code>$options = New-OfficeMarkdownPowerPointOptions -SlideBreak Heading -TitleHeadingLevel 2
/// Convert-OfficeDocument -Path ./Kickoff.md -To PowerPoint -OutputPath ./Kickoff.pptx -Options $options</code></example>
/// <example>
///   <summary>Turn a folder of runbooks into themed decks.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$deck = New-OfficeMarkdownPowerPointOptions -SlideBreak Heading -TitleHeadingLevel 2 -AllowLocalImages -AllowedImageDirectory .\docs\images
/// Get-ChildItem -Path .\docs -Filter *.md |
///     Convert-OfficeDocument -To PowerPoint -OutputDirectory .\Decks -Theme Boardroom -Options $deck</code>
///   <para>Each level-2 heading becomes a slide title, local images are read from one folder and every deck uses the Boardroom theme from Convert-OfficeDocument -Theme.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeMarkdownPowerPointOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(MarkdownPowerPointExportOptions))]
public sealed class NewOfficeMarkdownPowerPointOptionsCommand : OfficeCmdlet {
    /// <summary>Native boundaries that begin a slide.</summary>
    [Parameter]
    public MarkdownSlideBreak? SlideBreak { get; set; }
    /// <summary>Heading level used for slide titles.</summary>
    [Parameter, ValidateRange(1, 6)]
    public int? TitleHeadingLevel { get; set; }
    /// <summary>Keep blockquotes visible instead of placing them in speaker notes.</summary>
    [Parameter]
    public SwitchParameter NoBlockquoteNotes { get; set; }
    /// <summary>Ignore title, subtitle and author front matter.</summary>
    [Parameter]
    public SwitchParameter NoFrontMatter { get; set; }
    /// <summary>Native presentation canvas preset.</summary>
    [Parameter]
    public PowerPointSlideSizePreset? SlideSize { get; set; }
    /// <summary>Base directory for relative images.</summary>
    [Parameter]
    public string? BaseDirectory { get; set; }
    /// <summary>Allow native local image loading within the configured roots.</summary>
    [Parameter]
    public SwitchParameter AllowLocalImages { get; set; }
    /// <summary>Allowed local image directories.</summary>
    [Parameter]
    public string[]? AllowedImageDirectory { get; set; }
    /// <summary>Allow the native bounded HTTP image loader.</summary>
    [Parameter]
    public SwitchParameter AllowRemoteImages { get; set; }
    /// <summary>Disable data URI images.</summary>
    [Parameter]
    public SwitchParameter NoDataUriImages { get; set; }
    /// <summary>Maximum decoded data URI image bytes.</summary>
    [Parameter, ValidateRange(1, long.MaxValue)]
    public long? MaxDataUriImageBytes { get; set; }
    /// <summary>Native Markdown dialect profile; mutually exclusive with LoadOptions.</summary>
    [Parameter(ParameterSetName = "Default")]
    public MarkdownLoadOptions.MarkdownDialectProfile? Profile { get; set; }
    /// <summary>Native parser, normalization and input-limit policy, captured independently.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "LoadOptions"), OfficeOptionsTransformation(typeof(MarkdownLoadOptions)), ValidateNotNull]
    public MarkdownLoadOptions? LoadOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new MarkdownPowerPointExportOptions();
        if (LoadOptions != null) options.ReaderOptions = LoadOptions.Clone();
        else if (Profile.HasValue) options.ReaderOptions = MarkdownLoadOptions.CreateProfile(Profile.Value);
        if (SlideBreak.HasValue) options.SlideBreak = SlideBreak.Value;
        if (TitleHeadingLevel.HasValue) options.TitleHeadingLevel = TitleHeadingLevel.Value;
        if (BoundSwitch(nameof(NoBlockquoteNotes)) is bool noNotes) options.BlockquotesAsNotes = !noNotes;
        if (BoundSwitch(nameof(NoFrontMatter)) is bool noFrontMatter) options.IncludeFrontMatter = !noFrontMatter;
        if (SlideSize.HasValue) options.SlideSize = SlideSize.Value;
        if (BaseDirectory != null) options.BaseDirectory = SessionState.Path.GetUnresolvedProviderPathFromPSPath(BaseDirectory);
        if (BoundSwitch(nameof(AllowLocalImages)) is bool local) options.ImageSources.IncludeLocalFiles = local;
        foreach (string directory in AllowedImageDirectory ?? Array.Empty<string>())
            options.ImageSources.AllowedDirectories.Add(SessionState.Path.GetUnresolvedProviderPathFromPSPath(directory));
        if (BoundSwitch(nameof(AllowRemoteImages)) is bool remote) options.ImageSources.IncludeRemoteImages = remote;
        if (BoundSwitch(nameof(NoDataUriImages)) is bool noData) options.ImageSources.IncludeDataUris = !noData;
        if (MaxDataUriImageBytes.HasValue) options.ImageSources.MaxDataUriBytes = MaxDataUriImageBytes.Value;
        WriteObject(options);
    }
}
