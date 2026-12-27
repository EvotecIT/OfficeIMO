namespace OfficeIMO.Pdf;

/// <summary>
/// Reusable horizontal rule appearance and rhythm style.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfHorizontalRuleStyle {
    private global::OfficeIMO.OfficeLength _thickness = global::OfficeIMO.OfficeLength.Points(0.5);
    private global::OfficeIMO.OfficeLength _spacingBefore = global::OfficeIMO.OfficeLength.Points(6);
    private global::OfficeIMO.OfficeLength _spacingAfter = global::OfficeIMO.OfficeLength.Points(6);

    /// <summary>Rule thickness in points.</summary>
    public global::OfficeIMO.OfficeLength Thickness {
        get => _thickness;
        set {
            ValidatePositiveFiniteValue(value.ToPoints(), nameof(Thickness), "Horizontal rule thickness must be a positive finite value.");
            _thickness = value;
        }
    }

    /// <summary>Rule stroke color.</summary>
    public global::OfficeIMO.OfficeColor Color { get; set; } = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D);

    /// <summary>Vertical space before the rule in the surrounding document flow, in points.</summary>
    public global::OfficeIMO.OfficeLength SpacingBefore {
        get => _spacingBefore;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(SpacingBefore), "Horizontal rule spacing before must be a non-negative finite value.");
            _spacingBefore = value;
        }
    }

    /// <summary>Vertical space after the rule in the surrounding document flow, in points.</summary>
    public global::OfficeIMO.OfficeLength SpacingAfter {
        get => _spacingAfter;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(SpacingAfter), "Horizontal rule spacing after must be a non-negative finite value.");
            _spacingAfter = value;
        }
    }

    /// <summary>
    /// Space between the top of the rule's frame and its stroke, kept with the stroke when the rule moves to a new page
    /// (for example the line of a Word paragraph mark that the rule sits under). Unlike <see cref="SpacingBefore"/> it never collapses.
    /// </summary>
    internal double LeadingOffset { get; set; }

    /// <summary>
    /// Whether the rule is the border above (<see langword="true"/>) or below (<see langword="false"/>) a paragraph, whose
    /// first or last line then includes the rule and its spacing. A rule on its own has no value.
    /// </summary>
    internal bool? LeadsParagraph { get; set; }

    /// <summary>How far the stroke reaches past each side of its frame, as the border of a Word paragraph does.</summary>
    internal double SideOutset { get; set; }

    /// <summary>Height the rule occupies in the flow, excluding spacing: its leading offset and stroke.</summary>
    internal double FrameHeight => LeadingOffset + Thickness.ToPoints();

    /// <summary>When true, the rule moves to the next page when it would otherwise be separated from the following flow block.</summary>
    public bool KeepWithNext { get; set; }

    /// <summary>Creates a copy of this horizontal rule style.</summary>
    public PdfHorizontalRuleStyle Clone() {
        return new PdfHorizontalRuleStyle {
            Thickness = Thickness,
            Color = Color,
            SpacingBefore = SpacingBefore,
            SpacingAfter = SpacingAfter,
            KeepWithNext = KeepWithNext,
            LeadingOffset = LeadingOffset,
            LeadsParagraph = LeadsParagraph,
            SideOutset = SideOutset
        };
    }

    private static void ValidatePositiveFiniteValue(double value, string paramName, string message) {
        if (value <= 0 || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new System.ArgumentException(message, paramName);
        }
    }

    private static void ValidateNonNegativeFiniteValue(double value, string paramName, string message) {
        if (value < 0 || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new System.ArgumentException(message, paramName);
        }
    }
}
