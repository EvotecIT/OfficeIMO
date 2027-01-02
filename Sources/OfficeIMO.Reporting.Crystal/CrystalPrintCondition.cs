namespace OfficeIMO.Reporting.Crystal;

internal enum CrystalPrintProperty {
    FontColor = 1,
    BackgroundColor = 2,
    NewPageBefore = 22,
    ObjectVisibility,
    SectionVisibility,
    SectionBackgroundColor,
    DisplayString,
    ToolTip
}

/// <summary>Source text and wire identity for a formula attached to a print property.</summary>
internal sealed record CrystalPrintCondition(string Name, CrystalPrintProperty Property, string Source,
    (string Name, int Pool, int Index)[] References) {
    // A print formula may be attached to fields of different types. Capture its
    // declared operands once and bind CurrentFieldValue at each actual placement.
    internal sealed record FieldInputs(int Slot, IReadOnlyDictionary<string,
        (CrystalDeclarativeFormula.ReferenceKind Kind, CrystalDeclarativeFormula.Operand Value)> Arguments, string? Group);
    internal FieldInputs? Inputs { get; init; }
    internal CrystalDeclarativeFormula? Formula { get; init; }
    internal bool IsEmpty { get; init; }
    internal bool AllowsReportTotal { get; init; }
    internal bool AllowsPageNumber { get; init; }
    internal bool UsesRepeatedHeader { get; init; }
    internal bool UsesRecordNumber { get; init; }
    internal bool UsesFooterCount { get; init; }
    internal bool UsesGroupName { get; init; }
    internal bool UsesGroupSummary { get; init; }
    internal bool UsesPrintCounter { get; init; }
    internal bool UsesXiRecordNumber { get; init; }
    internal bool UsesCalculatedBackgroundPredicate { get; init; }
    internal bool DisplaysCurrentNumber { get; init; }
    internal bool GridDisplay { get; init; }
    internal bool BasicSyntax { get; init; }
    internal CrystalSavedFieldType? DisplayFieldType { get; init; }
    internal string? ToolTip { get; init; }
    internal string? BindingError { get; init; }
}
