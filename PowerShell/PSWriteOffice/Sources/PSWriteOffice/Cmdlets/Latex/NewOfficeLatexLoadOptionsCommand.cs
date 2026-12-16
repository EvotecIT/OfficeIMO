using System.Management.Automation;
using OfficeIMO.Latex;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Latex;

/// <summary>Creates native LatexLoadOptions settings for document operations.</summary>
/// <example><summary>Create default settings.</summary><code>$options = New-OfficeLatexLoadOptions</code></example>
/// <example>
///   <summary>Bound untrusted LaTeX.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeLatexLoadOptions -MaxTokenCount 500000 -MaxExpansionDepth 8
/// Open-OfficeLatex -Path .\Submissions\abstract.tex -LoadOptions $options</code>
///   <para>Cap tokens and expansion for files submitted through a portal.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeLatexLoadOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(OfficeIMO.Latex.LatexLoadOptions))]
public sealed class NewOfficeLatexLoadOptionsCommand : OfficeCmdlet {
    /// <summary>Profile override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public LatexDocumentProfile? Profile { get; set; }
    /// <summary>MacroExpansion override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public LatexMacroExpansion? MacroExpansion { get; set; }
    /// <summary>MaxInputLength override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxInputLength { get; set; }
    /// <summary>MaxInputBytes override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public long? MaxInputBytes { get; set; }
    /// <summary>MaxTokenCount override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxTokenCount { get; set; }
    /// <summary>MaxNestingDepth override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxNestingDepth { get; set; }
    /// <summary>MaxExpansionDepth override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxExpansionDepth { get; set; }
    /// <summary>MaxExpansionLength override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxExpansionLength { get; set; }
    /// <summary>MaxExpansionInputLength override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxExpansionInputLength { get; set; }
    /// <summary>MaxExpansionTokenCount override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxExpansionTokenCount { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new OfficeIMO.Latex.LatexLoadOptions();
        if (Profile != null) options.Profile = Profile.Value;
        if (MacroExpansion != null) options.MacroExpansion = MacroExpansion.Value;
        if (MaxInputLength != null) options.MaxInputCharacters = MaxInputLength.Value;
        if (MaxInputBytes != null) options.MaxInputBytes = MaxInputBytes.Value;
        if (MaxTokenCount != null) options.MaxTokenCount = MaxTokenCount.Value;
        if (MaxNestingDepth != null) options.MaxNestingDepth = MaxNestingDepth.Value;
        if (MaxExpansionDepth != null) options.MaxExpansionDepth = MaxExpansionDepth.Value;
        if (MaxExpansionLength != null) options.MaxExpansionLength = MaxExpansionLength.Value;
        if (MaxExpansionInputLength != null) options.MaxExpansionInputLength = MaxExpansionInputLength.Value;
        if (MaxExpansionTokenCount != null) options.MaxExpansionTokenCount = MaxExpansionTokenCount.Value;
        WriteObject(options);
    }
}
