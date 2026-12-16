using System.Management.Automation;
using OfficeIMO.AsciiDoc;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.AsciiDoc;

/// <summary>Creates native AsciiDocLoadOptions settings for document operations.</summary>
/// <example><summary>Create default settings.</summary><code>$options = New-OfficeAsciiDocLoadOptions</code></example>
/// <example>
///   <summary>Check uploaded docs before publishing.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeAsciiDocLoadOptions -MaxTableCellCount 100000
/// Get-ChildItem -Path .\Uploads -Filter *.adoc | ForEach-Object {
///     $doc = Open-OfficeAsciiDoc -LiteralPath $_.FullName -LoadOptions $options
///     [pscustomobject]@{ File = $_.Name; Diagnostics = $doc.Diagnostics.Count }
/// }</code>
///   <para>Report parse diagnostics for each file under the same limits.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeAsciiDocLoadOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(OfficeIMO.AsciiDoc.AsciiDocLoadOptions))]
public sealed class NewOfficeAsciiDocLoadOptionsCommand : OfficeCmdlet {
    /// <summary>Profile override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public AsciiDocDocumentProfile? Profile { get; set; }
    /// <summary>MaxInputLength override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxInputLength { get; set; }
    /// <summary>MaxBlockCount override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxBlockCount { get; set; }
    /// <summary>MaxInlineNestingDepth override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxInlineNestingDepth { get; set; }
    /// <summary>MaxInlineNodeCount override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxInlineNodeCount { get; set; }
    /// <summary>MaxTableCellCount override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxTableCellCount { get; set; }
    /// <summary>MaxTableColumnCount override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxTableColumnCount { get; set; }
    /// <summary>MaxTableSpan override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxTableSpan { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new OfficeIMO.AsciiDoc.AsciiDocLoadOptions();
        if (Profile != null) options.Profile = Profile.Value;
        if (MaxInputLength != null) options.MaxInputCharacters = MaxInputLength.Value;
        if (MaxBlockCount != null) options.MaxBlockCount = MaxBlockCount.Value;
        if (MaxInlineNestingDepth != null) options.MaxInlineNestingDepth = MaxInlineNestingDepth.Value;
        if (MaxInlineNodeCount != null) options.MaxInlineNodeCount = MaxInlineNodeCount.Value;
        if (MaxTableCellCount != null) options.MaxTableCellCount = MaxTableCellCount.Value;
        if (MaxTableColumnCount != null) options.MaxTableColumnCount = MaxTableColumnCount.Value;
        if (MaxTableSpan != null) options.MaxTableSpan = MaxTableSpan.Value;
        WriteObject(options);
    }
}
