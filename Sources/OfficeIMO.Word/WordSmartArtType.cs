namespace OfficeIMO.Word;

/// <summary>
/// Built-in SmartArt templates; the public surface selects them through <see cref="OfficeDiagramKind"/>.
/// </summary>
internal enum WordSmartArtType {
    /// <summary>Basic process diagram.</summary>
    BasicProcess,
    /// <summary>Hierarchy layout diagram.</summary>
    Hierarchy,
    /// <summary>Cycle diagram layout.</summary>
    Cycle,
    /// <summary>Picture organization chart layout.</summary>
    PictureOrgChart,
    /// <summary>Continuous block process layout.</summary>
    ContinuousBlockProcess,
    /// <summary>Custom SmartArt template 1 (from exported design).</summary>
    CustomSmartArt1,
    /// <summary>Custom SmartArt template 2 (from exported design).</summary>
    CustomSmartArt2
}
