using System.Management.Automation;
using OfficeIMO.OneNote;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.OneNote;

/// <summary>Creates native OneNoteLoadOptions settings for reading sections and whole notebooks.</summary>
/// <example><summary>Create default settings.</summary><code>$options = New-OfficeOneNoteLoadOptions</code></example>
/// <example>
///   <summary>Limit embedded files.</summary>
///   <code>$options = New-OfficeOneNoteLoadOptions -MaxAssetBytes 20971520 -MaxTotalAssetBytes 209715200
/// Open-OfficeOneNote -Path \\files\Team\Notebook\Meetings.one -LoadOptions $options</code>
///   <para>Cap embedded asset sizes when reading sections from a shared drive.</para>
/// </example>
/// <example>
///   <summary>Read a whole notebook strictly.</summary>
///   <code>$options = New-OfficeOneNoteLoadOptions -StopOnSectionError -IncludeRecycleBin -MaxObjects 2000000
/// Open-OfficeOneNote -Path .\Notebooks\Operations -LoadOptions $options</code>
///   <para>Stop at the first unreadable section and include the recycle bin.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeOneNoteLoadOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(OfficeIMO.OneNote.OneNoteLoadOptions))]
public sealed class NewOfficeOneNoteLoadOptionsCommand : OfficeCmdlet {
    /// <summary>MaxInputBytes override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public long? MaxInputBytes { get; set; }
    /// <summary>MaxObjects override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxObjects { get; set; }
    /// <summary>MaxAssetBytes override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public long? MaxAssetBytes { get; set; }
    /// <summary>MaxTotalAssetBytes override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public long? MaxTotalAssetBytes { get; set; }
    /// <summary>NoStrictHeaderValidation override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public SwitchParameter NoStrictHeaderValidation { get; set; }
    /// <summary>NoChecksumValidation override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public SwitchParameter NoChecksumValidation { get; set; }
    /// <summary>NoUnknownData override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public SwitchParameter NoUnknownData { get; set; }
    /// <summary>NoSectionContent override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public SwitchParameter NoSectionContent { get; set; }
    /// <summary>StopOnSectionError override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public SwitchParameter StopOnSectionError { get; set; }
    /// <summary>NoSectionGroupRecursion override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public SwitchParameter NoSectionGroupRecursion { get; set; }
    /// <summary>IncludeRecycleBin override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public SwitchParameter IncludeRecycleBin { get; set; }
    /// <summary>MaxSectionGroupDepth override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxSectionGroupDepth { get; set; }
    /// <summary>MaxNotebookEntries override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxNotebookEntries { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new OfficeIMO.OneNote.OneNoteLoadOptions();
        if (MaxInputBytes != null) options.MaxInputBytes = MaxInputBytes.Value;
        if (MaxObjects != null) options.MaxObjects = MaxObjects.Value;
        if (MaxAssetBytes != null) options.MaxAssetBytes = MaxAssetBytes.Value;
        if (MaxTotalAssetBytes != null) options.MaxTotalAssetBytes = MaxTotalAssetBytes.Value;
        if (BoundSwitch(nameof(NoStrictHeaderValidation)) is bool valueNoStrictHeaderValidation) options.StrictHeaderValidation = !valueNoStrictHeaderValidation;
        if (BoundSwitch(nameof(NoChecksumValidation)) is bool valueNoChecksumValidation) options.ValidateTransactionChecksums = !valueNoChecksumValidation;
        if (BoundSwitch(nameof(NoUnknownData)) is bool valueNoUnknownData) options.PreserveUnknownData = !valueNoUnknownData;
        if (BoundSwitch(nameof(NoSectionContent)) is bool valueNoSectionContent) options.LoadSectionContent = !valueNoSectionContent;
        if (BoundSwitch(nameof(StopOnSectionError)) is bool valueStopOnSectionError) options.ContinueOnSectionError = !valueStopOnSectionError;
        if (BoundSwitch(nameof(NoSectionGroupRecursion)) is bool valueNoSectionGroupRecursion) options.RecurseSectionGroups = !valueNoSectionGroupRecursion;
        if (BoundSwitch(nameof(IncludeRecycleBin)) is bool valueIncludeRecycleBin) options.IncludeRecycleBin = valueIncludeRecycleBin;
        if (MaxSectionGroupDepth != null) options.MaxSectionGroupDepth = MaxSectionGroupDepth.Value;
        if (MaxNotebookEntries != null) options.MaxNotebookEntries = MaxNotebookEntries.Value;
        WriteObject(options);
    }
}
