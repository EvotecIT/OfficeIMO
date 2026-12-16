using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher;

/// <summary>
/// A current publication text-frame snapshot, imported or authored. Assigned text
/// ranges use OfficeIMO's managed layout and can differ from Publisher.
/// </summary>
public sealed class PublisherTextFrame {
    internal PublisherTextFrame(uint id, uint storyId, uint pageId, uint? previous, uint? next, uint order,
        double x, double y, double width, double height, int columns, double columnSpacing,
        int? textStart, int? textLength, bool hasOverflow, IReadOnlyList<uint> wrapObjects, OfficeTransform pageTransform,
        OfficeTextPadding padding, OfficeTextVerticalAlignment verticalAlignment, string? layoutEditLimitation) {
        Id = id; StoryId = storyId; PageId = pageId; PreviousFrameId = previous; NextFrameId = next;
        Order = order; XPoints = x; YPoints = y; WidthPoints = width; HeightPoints = height; ColumnCount = columns;
        ColumnSpacing = columnSpacing; TextStart = textStart; TextLength = textLength; HasOverflow = hasOverflow;
        WrapObjectIds = Array.AsReadOnly(wrapObjects.ToArray());
        PageTransform = pageTransform;
        Padding = padding; VerticalAlignment = verticalAlignment; LayoutEditLimitation = layoutEditLimitation;
    }
    /// <summary>Stable publication object identifier, scoped to this document.</summary>
    public uint Id { get; }
    /// <summary>Identifier of the complete current story in <see cref="PublisherDocument.TextStories"/>.</summary>
    public uint StoryId { get; }
    /// <summary>Owning document or master page identifier.</summary>
    public uint PageId { get; }
    /// <summary>Previous current frame, or null for the first frame.</summary>
    public uint? PreviousFrameId { get; }
    /// <summary>Next current frame, or null for the last frame.</summary>
    public uint? NextFrameId { get; }
    /// <summary>Zero-based current order within the linked story.</summary>
    public uint Order { get; }
    internal double XPoints { get; }
    /// <summary>Left edge in page-local coordinates, before object and enclosing-group rotation or reflection.</summary>
    public OfficeLength X => OfficeLength.Points(XPoints);
    internal double YPoints { get; }
    /// <summary>Top edge in page-local coordinates, before object and enclosing-group rotation or reflection.</summary>
    public OfficeLength Y => OfficeLength.Points(YPoints);
    internal double WidthPoints { get; }
    /// <summary>Frame width.</summary>
    public OfficeLength Width => OfficeLength.Points(WidthPoints);
    internal double HeightPoints { get; }
    /// <summary>Frame height.</summary>
    public OfficeLength Height => OfficeLength.Points(HeightPoints);
    /// <summary>Maps frame-local points into page-local points, including object and enclosing-group rotation/reflection.</summary>
    public OfficeTransform PageTransform { get; }
    /// <summary>Number of equal-width text columns.</summary>
    public int ColumnCount { get; }
    /// <summary>Gap between text columns in points.</summary>
    public double ColumnSpacing { get; }
    /// <summary>Current text insets in points, applied before column layout.</summary>
    public OfficeTextPadding Padding { get; }
    /// <summary>Current Core vertical alignment within each generated text region.</summary>
    public OfficeTextVerticalAlignment VerticalAlignment { get; }
    /// <summary>Whether SetTextFrameLayout can change this resolved non-table frame's layout. The requested content area is validated separately.</summary>
    public bool CanEditLayout => LayoutEditLimitation == null;
    /// <summary>Reason layout editing is unavailable, or null when this frame is eligible. Reading and bounds eligibility are separate contracts.</summary>
    public string? LayoutEditLimitation { get; }
    /// <summary>Native objects referenced by this frame's text-wrap exclusion list.</summary>
    public IReadOnlyList<uint> WrapObjectIds { get; }
    /// <summary>UTF-16 start in the normalized current story, or null when placement is unresolved.</summary>
    public int? TextStart { get; }
    /// <summary>Assigned UTF-16 length, including paragraph separators; null when placement is unresolved.</summary>
    public int? TextLength { get; }
    /// <summary>Whether story content remains after the final current frame.</summary>
    public bool HasOverflow { get; }
}
