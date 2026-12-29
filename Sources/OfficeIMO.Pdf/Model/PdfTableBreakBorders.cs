using System.Collections.Generic;

namespace OfficeIMO.Pdf;

/// <summary>
/// The lines that close a table at the end of a page and open it again on the next one, for each row that can be there.
/// A side that a cell sets itself stays; every other side takes the outer line of the table. Shared by the copies of a style.
/// </summary>
internal sealed class PdfTableBreakBorders {
    internal PdfTableBreakBorders(int rows) {
        Tops = new PdfCellBorderSide?[rows];
        Bottoms = new PdfCellBorderSide?[rows];
        TopOutsets = new double[rows];
        TopPaddings = new double[rows];
        MinimumHeightShifts = new double[rows];
        FixedHeightShifts = new double[rows];
        RulesAbove = new double[rows];
    }

    internal PdfCellBorderSide?[] Tops { get; }
    internal PdfCellBorderSide?[] Bottoms { get; }

    /// <summary>How far the opening line reaches above the row's top edge.</summary>
    internal double[] TopOutsets { get; }

    /// <summary>The space from the row's top edge to its text on a page that the row opens.</summary>
    internal double[] TopPaddings { get; }

    /// <summary>What the opening line adds to a least height and to a set height of the row.</summary>
    internal double[] MinimumHeightShifts { get; }
    internal double[] FixedHeightShifts { get; }

    /// <summary>How far above the row's bottom edge the line below it starts.</summary>
    internal double[] RulesAbove { get; }

    /// <summary>The room a page keeps below its last row for the closing line.</summary>
    internal double BottomRoom { get; set; }

    /// <summary>The borders of a cell in the row that opens a page.</summary>
    internal PdfCellBorder Open(PdfCellBorder source, int row) {
        PdfCellBorder border = source.Clone();
        bool own = source.TopPriority == PdfCellBorderPriority.Cell;
        PdfCellBorderSide? side = own ? source.Top ? source.TopBorderSnapshot ?? source.UniformSide : null : Tops[row];
        border.Top = side?.Color != null && side.Width.ToPoints() > 0D;
        if (!own) border.HiddenTopColumnSegments = null;
        if (!border.Top) return border;
        PdfCellBorderSide outer = side!.Clone();
        outer.CenteredPair = outer.Interior = false;
        outer.PaintRise = TopOutsets[row] - outer.Width.ToPoints() / 2D;
        border.TopBorder = outer;
        return border;
    }
}
