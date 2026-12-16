using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher;

/// <summary>An immutable snapshot of a current table grid and its placement on a document or master page.</summary>
public sealed class PublisherTable {
    internal PublisherTable(uint id, uint? storyId, uint pageId, double x, double y, double width, double height,
        OfficeTransform pageTransform, IReadOnlyList<double> columns, IReadOnlyList<double> rows,
        IReadOnlyList<PublisherTableCell> cells, bool hasTextMapping, bool hasPlacement = true,
        string? cellTextEditLimitation = null, string? boundsEditLimitation = null, IReadOnlyList<PublisherTableBorderSegment>? borders = null) {
        Id = id; StoryId = storyId; PageId = pageId; XPoints = x; YPoints = y; WidthPoints = width; HeightPoints = height;
        PageTransform = pageTransform; HasTextMapping = hasTextMapping; HasPlacement = hasPlacement;
        ColumnWidthPoints = Array.AsReadOnly(columns.ToArray()); ColumnWidths = Array.AsReadOnly(ColumnWidthPoints.Select(OfficeLength.Points).ToArray()); RowHeightPoints = Array.AsReadOnly(rows.ToArray()); RowHeights = Array.AsReadOnly(RowHeightPoints.Select(OfficeLength.Points).ToArray());
        Cells = Array.AsReadOnly(cells.ToArray());
        CellTextEditLimitation = cellTextEditLimitation; BoundsEditLimitation = boundsEditLimitation;
        BorderSegments = Array.AsReadOnly((borders ?? Array.Empty<PublisherTableBorderSegment>()).ToArray());
    }
    /// <summary>Stable current publication object identifier.</summary>
    public uint Id { get; }
    /// <summary>Current complete story identifier, or null when no story is declared.</summary>
    public uint? StoryId { get; }
    /// <summary>Owning document or master page identifier.</summary>
    public uint PageId { get; }
    internal double XPoints { get; }
    /// <summary>Left edge in page-local coordinates before object and enclosing-group rotation or reflection.</summary>
    public OfficeLength X => OfficeLength.Points(XPoints);
    internal double YPoints { get; }
    /// <summary>Top edge in page-local coordinates before object and enclosing-group rotation or reflection.</summary>
    public OfficeLength Y => OfficeLength.Points(YPoints);
    internal double WidthPoints { get; }
    /// <summary>Current frame width. Imported grid tracks can retain dimensions differing from the frame.</summary>
    public OfficeLength Width => OfficeLength.Points(WidthPoints);
    internal double HeightPoints { get; }
    /// <summary>Current frame height. Imported grid tracks can retain dimensions differing from the frame.</summary>
    public OfficeLength Height => OfficeLength.Points(HeightPoints);
    /// <summary>Whether the recovered native frame has usable page placement. False retains grid and cell data without paint geometry.</summary>
    public bool HasPlacement { get; }
    /// <summary>Maps table-local points into page-local points, including object and enclosing-group rotation/reflection.</summary>
    public OfficeTransform PageTransform { get; }
    internal IReadOnlyList<double> ColumnWidthPoints { get; }
    /// <summary>Current column widths, in grid order. Imported tracks use saved layout endpoints when available.</summary>
    public IReadOnlyList<OfficeLength> ColumnWidths { get; }
    internal IReadOnlyList<double> RowHeightPoints { get; }
    /// <summary>Current row heights, in grid order. Imported tracks use saved layout endpoints when available; no native reflow is performed.</summary>
    public IReadOnlyList<OfficeLength> RowHeights { get; }
    /// <summary>Number of current grid columns.</summary>
    public int ColumnCount => ColumnWidthPoints.Count;
    /// <summary>Number of current grid rows.</summary>
    public int RowCount => RowHeightPoints.Count;
    /// <summary>Current cells in imported definition order or authored row-major order. A merged cell appears once with its span.</summary>
    public IReadOnlyList<PublisherTableCell> Cells { get; }
    /// <summary>Recovered qualified borders in grid-boundary coordinates. Shared edges appear once, independently of cell ownership.</summary>
    public IReadOnlyList<PublisherTableBorderSegment> BorderSegments { get; }
    /// <summary>Whether native text boundaries resolve to every recovered cell. False retains the grid with empty cell text and an omission report.</summary>
    public bool HasTextMapping { get; }
    /// <summary>Whether anchor-cell paragraph replacement has a qualified, complete and unambiguous story partition.</summary>
    public bool CanEditCellText => CellTextEditLimitation == null;
    /// <summary>Why cell paragraph replacement is unavailable, or null when supported.</summary>
    public string? CellTextEditLimitation { get; }
    /// <summary>Whether the current table can be moved and proportionally resized.</summary>
    public bool CanEditBounds => BoundsEditLimitation == null;
    /// <summary>Why table placement edits are unavailable, or null when supported.</summary>
    public string? BoundsEditLimitation { get; }
}
