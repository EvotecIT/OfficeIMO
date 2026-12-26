namespace OfficeIMO.Pdf;

/// <summary>
/// Reusable placement and rhythm style for OfficeIMO.Drawing-backed flow objects.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfDrawingStyle {
    private OfficeAlignment _align = OfficeAlignment.Start;
    private global::OfficeIMO.OfficeLength _spacingBefore;
    private global::OfficeIMO.OfficeLength _spacingAfter;
    private string? _altText;

    /// <summary>Object alignment within the current content frame.</summary>
    public OfficeAlignment Alignment {
        get => Guard.LeftCenterRightAlign(_align, nameof(Alignment), "Drawing");
        set {
            Guard.LeftCenterRightAlign(value, nameof(Alignment), "Drawing");
            _align = value;
        }
    }
    /// <summary>The alignment as authored: Start and End follow the content direction.</summary>
    internal OfficeAlignment LogicalAlignment => _align;

    /// <summary>Vertical space before the drawing object in the surrounding document flow, in points.</summary>
    public global::OfficeIMO.OfficeLength SpacingBefore {
        get => _spacingBefore;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(SpacingBefore), "Drawing spacing before must be a non-negative finite value.");
            _spacingBefore = value;
        }
    }

    /// <summary>Vertical space after the drawing object in the surrounding document flow, in points.</summary>
    public global::OfficeIMO.OfficeLength SpacingAfter {
        get => _spacingAfter;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(SpacingAfter), "Drawing spacing after must be a non-negative finite value.");
            _spacingAfter = value;
        }
    }

    /// <summary>Moves the drawing object to the next page with the first visible part of the following block when they fit together.</summary>
    public bool KeepWithNext { get; set; }

    /// <summary>Proportionally reduces oversized drawing scenes to the current flow or row-column content width, without enlarging smaller scenes.</summary>
    public bool ConstrainToContentWidth { get; set; }

    /// <summary>Imported document policy reducing a drawing scene taller than a page frame to that frame.</summary>
    internal bool ConstrainToContentHeight { get; set; }

    /// <summary>Optional alternate text for meaningful generated shapes and drawing scenes.</summary>
    public string? AltText {
        get => _altText;
        set {
            if (value != null) {
                Guard.NotNullOrWhiteSpace(value, nameof(AltText));
            }

            _altText = value;
        }
    }

    /// <summary>Marks the generated shape or drawing scene as decorative artifact content when tagged-PDF markers are enabled.</summary>
    public bool Decorative { get; set; }

    /// <summary>Creates a copy of this drawing placement style.</summary>
    public PdfDrawingStyle Clone() {
        return new PdfDrawingStyle {
            Alignment = _align,
            SpacingBefore = SpacingBefore,
            SpacingAfter = SpacingAfter,
            KeepWithNext = KeepWithNext,
            ConstrainToContentWidth = ConstrainToContentWidth,
            ConstrainToContentHeight = ConstrainToContentHeight,
            AltText = AltText,
            Decorative = Decorative
        };
    }

    private static void ValidateNonNegativeFiniteValue(double value, string paramName, string message) {
        if (value < 0 || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new System.ArgumentException(message, paramName);
        }
    }
}
