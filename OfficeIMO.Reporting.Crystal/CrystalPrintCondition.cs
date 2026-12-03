namespace OfficeIMO.Reporting.Crystal;

internal enum CrystalPrintProperty {
    FontColor = 1,
    BackgroundColor = 2,
    NewPageBefore = 22
}

/// <summary>Source text and wire identity for a formula attached to a print property.</summary>
internal sealed record CrystalPrintCondition(string Name, CrystalPrintProperty Property, string Source);
