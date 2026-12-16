using System.Management.Automation;
using OfficeIMO.Reader;

namespace PSWriteOffice.Cmdlets.Reader;

/// <summary>Creates discoverable token and hierarchy settings for Read-OfficeDocument -As Hierarchy.</summary>
/// <example>
///   <summary>Create embedding-ready chunks.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeDocumentHierarchyOptions -MaxTokens 500 -OverlapTokens 50 -IncludeContextInText
/// Read-OfficeDocument -As Hierarchy -Path .\handbook.pdf -HierarchyOptions $options</code>
/// </example>
/// <example>
///   <summary>Chunk policies by heading for retrieval.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$hierarchy = New-OfficeDocumentHierarchyOptions -MaxTokens 800 -OverlapTokens 80 -IncludeContextInText
/// Read-OfficeDocument -Path .\Policies\*.docx -As Hierarchy -HierarchyOptions $hierarchy</code>
///   <para>Splits every policy into heading-aware chunks with overlap and the heading path included in each chunk's text.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeDocumentHierarchyOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(ReaderHierarchicalChunkingOptions))]
public sealed class NewOfficeDocumentHierarchyOptionsCommand : PSCmdlet {
    /// <summary>Maximum tokens per output chunk.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxTokens { get; set; }
    /// <summary>Tokens repeated between adjacent chunks.</summary>
    [Parameter] [ValidateRange(0, int.MaxValue)] public int? OverlapTokens { get; set; }
    /// <summary>Maximum source chunks accepted.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxInputChunks { get; set; }
    /// <summary>Maximum chunks returned.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxOutputChunks { get; set; }
    /// <summary>Maximum heading hierarchy depth.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxHierarchyDepth { get; set; }
    /// <summary>Maximum heading-context characters retained.</summary>
    [Parameter] [ValidateRange(0, int.MaxValue)] public int? MaxContextCharacters { get; set; }
    /// <summary>Prefer Markdown text where the reader supports it.</summary>
    [Parameter] public SwitchParameter PreferMarkdown { get; set; }
    /// <summary>Include hierarchy context in chunk text.</summary>
    [Parameter] public SwitchParameter IncludeContextInText { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new ReaderHierarchicalChunkingOptions();
        if (MaxTokens.HasValue) options.MaxTokens = MaxTokens.Value;
        if (OverlapTokens.HasValue) options.OverlapTokens = OverlapTokens.Value;
        if (MaxInputChunks.HasValue) options.MaxInputChunks = MaxInputChunks.Value;
        if (MaxOutputChunks.HasValue) options.MaxOutputChunks = MaxOutputChunks.Value;
        if (MaxHierarchyDepth.HasValue) options.MaxHierarchyDepth = MaxHierarchyDepth.Value;
        if (MaxContextCharacters.HasValue) options.MaxContextCharacters = MaxContextCharacters.Value;
        if (IsBound(nameof(PreferMarkdown))) options.PreferMarkdown = PreferMarkdown.IsPresent;
        if (IsBound(nameof(IncludeContextInText))) options.IncludeContextInText = IncludeContextInText.IsPresent;
        WriteObject(options);
    }

    private bool IsBound(string name) => MyInvocation.BoundParameters.ContainsKey(name);
}
