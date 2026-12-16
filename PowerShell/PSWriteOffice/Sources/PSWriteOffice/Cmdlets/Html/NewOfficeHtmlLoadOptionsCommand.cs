using System.Management.Automation;
using OfficeIMO.Html;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Html;

/// <summary>Creates HTML load options: the parsing profile, input trust, base URI and what the loaded document keeps.</summary>
/// <example>
///   <summary>Resolve relative resources from a trusted report directory.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeHtmlLoadOptions -BaseUri (Resolve-Path .\Assets) -NoBodyContentsOnly
/// Export-OfficeDocumentImage -Path .\Report.html -OutputPath .\Report.svg -Options $options</code>
/// </example>
/// <example>
///   <summary>Convert saved web pages to Word.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$html = New-OfficeHtmlLoadOptions -Profile Document -BaseUri 'https://intranet.example.com/policies/' -Trust Untrusted
/// Get-ChildItem -Path .\SavedPages -Filter *.html | Convert-OfficeDocument -To Word -OutputDirectory .\Policies -Options $html</code>
///   <para>Uses the document profile and resolves relative links against the original site.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeHtmlLoadOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(HtmlLoadOptions))]
public sealed class NewOfficeHtmlLoadOptionsCommand : OfficeCmdlet {
    /// <summary>Built-in conversion profile.</summary>
    [Parameter(ParameterSetName = "Default")] public HtmlConversionProfile? Profile { get; set; }
    /// <summary>Input trust level.</summary>
    [Parameter] public HtmlInputTrust? Trust { get; set; }
    /// <summary>Base URI used to resolve relative references.</summary>
    [Parameter] public string? BaseUri { get; set; }
    /// <summary>Convert the whole document instead of only the body contents.</summary>
    [Parameter] public SwitchParameter NoBodyContentsOnly { get; set; }
    /// <summary>Leave the normalized HTML out of the loaded document.</summary>
    [Parameter] public SwitchParameter NoNormalizedHtml { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new HtmlLoadOptions();
        if (Profile.HasValue) options.Profile = Profile.Value;
        if (Trust.HasValue) options.Trust = Trust.Value;
        if (!string.IsNullOrWhiteSpace(BaseUri)) options.BaseUri = HtmlOptionsCommandUtilities.NormalizeBaseUri(SessionState, BaseUri!);
        if (BoundSwitch(nameof(NoBodyContentsOnly)) is bool noBody) options.BodyContentsOnly = !noBody;
        if (BoundSwitch(nameof(NoNormalizedHtml)) is bool noNormalized) options.IncludeNormalizedHtml = !noNormalized;
        WriteObject(options);
    }
}
