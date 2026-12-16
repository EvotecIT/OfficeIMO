using System.ComponentModel;
using OfficeIMO.IWork;

namespace OfficeIMO.Tool.Agent;

/// <summary>The iWork choices a tool call can make. Output, overwrite and size settings are separate tool parameters.</summary>
internal sealed class AgentIWorkOptions {
    /// <summary>Whether conversion prefers editable content or requires one representation.</summary>
    [Description("Auto prefers editable content; EditableOnly and VisualOnly require that representation.")]
    public IWorkConversionMode Mode { get; set; } = IWorkConversionMode.Auto;

    /// <summary>Whether recovered editable content is kept when some details are missing.</summary>
    [Description("Keep recovered editable content and report what is missing.")]
    public bool AllowPartialEditableReconstruction { get; set; }

    /// <summary>Whether a visual result must cover the complete source.</summary>
    [Description("Require a preview known to cover the complete document.")]
    public bool RequireCompleteVisualCoverage { get; set; } = true;

    /// <summary>Whether worksheet names may be changed to valid Excel names.</summary>
    [Description("Change worksheet names that Excel does not accept.")]
    public bool NormalizeWorksheetNames { get; set; }

    internal IWorkConversionOptions ToConversionOptions() => new IWorkConversionOptions {
        Mode = Mode,
        KeepPartialEditableContent = AllowPartialEditableReconstruction,
        RequireCompleteVisualCoverage = RequireCompleteVisualCoverage,
        NormalizeWorksheetNames = NormalizeWorksheetNames
    };
}
