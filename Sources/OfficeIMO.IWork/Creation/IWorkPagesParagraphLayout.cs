namespace OfficeIMO.IWork;

/// <summary>Immutable spacing and custom tab stops for an owned native Pages body paragraph.</summary>
/// <remarks>Paragraphs remain left-aligned, with zero indents and a 36-point default tab interval.
/// Custom layout uses a period for decimal tabs. No tab leaders are authored.</remarks>
public sealed class IWorkPagesParagraphLayout {
    internal static IWorkPagesParagraphLayout Default { get; } = new();

    /// <summary>Creates a paragraph layout with positive relative line spacing and nonnegative before/after spacing.</summary>
    /// <param name="lineSpacingMultiplier">Relative line height; 1 means single spacing.</param>
    /// <param name="spacingBefore">Additional space before the paragraph; unset is zero.</param>
    /// <param name="spacingAfter">Additional space after the paragraph; unset is zero.</param>
    /// <param name="tabStops">Custom stops, copied and sorted by position. Positions must be unique.</param>
    public IWorkPagesParagraphLayout(float lineSpacingMultiplier = 1, OfficeLength? spacingBefore = null,
        OfficeLength? spacingAfter = null, IEnumerable<IWorkTabStop>? tabStops = null) {
        IWorkCreationValidation.ValidatePositive(lineSpacingMultiplier, nameof(lineSpacingMultiplier));
        foreach (var (value, name) in new[] { (IWorkUnits.ToPoints(spacingBefore, 0f), nameof(spacingBefore)), (IWorkUnits.ToPoints(spacingAfter, 0f), nameof(spacingAfter)) }) {
            IWorkCreationValidation.ValidateFinite(value, name);
            if (value < 0) throw new ArgumentOutOfRangeException(name, "Paragraph spacing cannot be negative.");
        }
        IWorkTabStop[] stops = (tabStops ?? Array.Empty<IWorkTabStop>()).ToArray();
        if (stops.Any(stop => stop == null)) throw new ArgumentException("Tab stops cannot contain null.", nameof(tabStops));
        stops = stops.Select(stop => IWorkTabStop.Create(IWorkUnits.FromPoints((float)stop.PositionPoints), stop.Alignment))
            .OrderBy(stop => stop.PositionPoints).ToArray();
        if (stops.Select(stop => stop.PositionPoints).Distinct().Count() != stops.Length)
            throw new ArgumentException("Custom tab positions must be unique.", nameof(tabStops));
        LineSpacingMultiplier = lineSpacingMultiplier;
        SpaceBeforePoints = IWorkUnits.ToPoints(spacingBefore, 0f) == 0 ? 0 : IWorkUnits.ToPoints(spacingBefore, 0f);
        SpaceAfterPoints = IWorkUnits.ToPoints(spacingAfter, 0f) == 0 ? 0 : IWorkUnits.ToPoints(spacingAfter, 0f);
        TabStops = Array.AsReadOnly(stops);
    }

    /// <summary>Gets the relative line-height multiplier.</summary>
    public float LineSpacingMultiplier { get; }
    internal float SpaceBeforePoints { get; }
    /// <summary>Gets additional space before the paragraph.</summary>
    public OfficeLength SpacingBefore => IWorkUnits.FromPoints(SpaceBeforePoints);
    internal float SpaceAfterPoints { get; }
    /// <summary>Gets additional space after the paragraph.</summary>
    public OfficeLength SpacingAfter => IWorkUnits.FromPoints(SpaceAfterPoints);
    /// <summary>Gets custom tab stops in increasing position order.</summary>
    public IReadOnlyList<IWorkTabStop> TabStops { get; }

    internal bool HasCustomProperties => LineSpacingMultiplier != 1 || SpaceBeforePoints != 0
        || SpaceAfterPoints != 0 || TabStops.Count != 0;
}
