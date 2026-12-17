using OfficeIMO.Pdf;

namespace OfficeIMO.Printing;

/// <summary>Paper orientation.</summary>
public enum PrintOrientation {
    /// <summary>
    /// Choose, for each sheet, the paper orientation that places its source pages largest in the sheet's grid, as print
    /// dialogs turn two-up and six-up sheets of portrait pages to landscape. Ties follow the sheet's first source page.
    /// </summary>
    Automatic,
    /// <summary>Portrait paper.</summary>
    Portrait,
    /// <summary>Landscape paper.</summary>
    Landscape
}

/// <summary>How source pages are scaled onto sheets.</summary>
public enum PrintScaleMode {
    /// <summary>Show the whole source page without cropping.</summary>
    Fit,
    /// <summary>Use the source page's physical point size, reducing only when necessary.</summary>
    ActualSize,
    /// <summary>Fill the target slot and mark overflow as clipped.</summary>
    Fill,
    /// <summary>Apply the explicitly requested percentage of the source page's physical size.</summary>
    Custom
}

/// <summary>Position of a source page within its print-sheet slot, including cropped overflow.</summary>
public enum PrintAlignment {
    /// <summary>Centered horizontally and vertically.</summary>
    Center,
    /// <summary>Top left.</summary>
    TopLeft,
    /// <summary>Top center.</summary>
    Top,
    /// <summary>Top right.</summary>
    TopRight,
    /// <summary>Left center.</summary>
    Left,
    /// <summary>Right center.</summary>
    Right,
    /// <summary>Bottom left.</summary>
    BottomLeft,
    /// <summary>Bottom center.</summary>
    Bottom,
    /// <summary>Bottom right.</summary>
    BottomRight
}

/// <summary>Which of the selected pages to print.</summary>
public enum PrintPageSubset {
    /// <summary>Retain every selected source page.</summary>
    All,
    /// <summary>Retain selected odd-numbered source pages.</summary>
    Odd,
    /// <summary>Retain selected even-numbered source pages.</summary>
    Even
}

/// <summary>Color treatment of the printed sheets.</summary>
public enum PrintColorMode {
    /// <summary>Keep source colors.</summary>
    Color,
    /// <summary>Print in shades of gray.</summary>
    Grayscale
}

/// <summary>How a document's pages are laid out on paper.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PrintLayoutOptions {
    /// <summary>Pages to print, in order, such as <c>OfficePageSelector.Parse("1-3,last")</c>, or null for every page.</summary>
    public OfficePageSelector? PageSelector { get; set; }
    /// <summary>Keeps only the odd or even document pages of <see cref="PageSelector"/>, for manual two-sided printing.</summary>
    public PrintPageSubset PageSubset { get; set; }
    /// <summary>Paper size, or null for the printer's own default paper. A4 is used when no printer names one.</summary>
    public OfficePageSize? PaperSize { get; set; }
    /// <summary>Paper orientation. By default each sheet turns to the orientation that shows its pages largest.</summary>
    public PrintOrientation Orientation { get; set; } = PrintOrientation.Automatic;
    /// <summary>Source pages on each sheet: 1, 2, 4, 6, or 9, row by row.</summary>
    public int PagesPerSheet { get; set; } = 1;
    /// <summary>Margin on every edge. Defaults to a quarter inch (18 points).</summary>
    public OfficeLength Margin { get; set; } = OfficeLength.Points(18);
    /// <summary>Left margin, or null to use <see cref="Margin"/>.</summary>
    public OfficeLength? MarginLeft { get; set; }
    /// <summary>Top margin, or null to use <see cref="Margin"/>.</summary>
    public OfficeLength? MarginTop { get; set; }
    /// <summary>Right margin, or null to use <see cref="Margin"/>.</summary>
    public OfficeLength? MarginRight { get; set; }
    /// <summary>Bottom margin, or null to use <see cref="Margin"/>.</summary>
    public OfficeLength? MarginBottom { get; set; }
    /// <summary>How pages are scaled onto the sheet.</summary>
    public PrintScaleMode ScaleMode { get; set; } = PrintScaleMode.Fit;
    /// <summary>Percentage of the source size, from 1 to 1000, used only with <see cref="PrintScaleMode.Custom"/>. Overflow is cropped.</summary>
    public double CustomScalePercent { get; set; } = 100D;
    /// <summary>Position of each page inside its part of the sheet.</summary>
    public PrintAlignment Alignment { get; set; } = PrintAlignment.Center;
    /// <summary>Color or grayscale.</summary>
    public PrintColorMode ColorMode { get; set; }

    /// <summary>A validated copy that later changes to these options do not affect.</summary>
    internal PrintLayoutOptions Snapshot() {
        if (PagesPerSheet is not (1 or 2 or 4 or 6 or 9)) throw new ArgumentOutOfRangeException(nameof(PagesPerSheet), "Pages per sheet must be 1, 2, 4, 6 or 9.");
        if (PaperSize is { } paper && (paper.Width <= OfficeLength.Zero || paper.Height <= OfficeLength.Zero)) throw new ArgumentOutOfRangeException(nameof(PaperSize));
        if (Margin < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(Margin));
        if (MarginLeft < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(MarginLeft));
        if (MarginTop < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(MarginTop));
        if (MarginRight < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(MarginRight));
        if (MarginBottom < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(MarginBottom));
        if (!OfficeRuntimeCompatibility.IsFinite(CustomScalePercent) || CustomScalePercent is < 1 or > 1000) throw new ArgumentOutOfRangeException(nameof(CustomScalePercent));
        if (!OfficeRuntimeCompatibility.IsDefined(Alignment)) throw new ArgumentOutOfRangeException(nameof(Alignment));
        if (!OfficeRuntimeCompatibility.IsDefined(PageSubset)) throw new ArgumentOutOfRangeException(nameof(PageSubset));
        if (!OfficeRuntimeCompatibility.IsDefined(ColorMode)) throw new ArgumentOutOfRangeException(nameof(ColorMode));
        if (!OfficeRuntimeCompatibility.IsDefined(Orientation)) throw new ArgumentOutOfRangeException(nameof(Orientation));
        if (!OfficeRuntimeCompatibility.IsDefined(ScaleMode)) throw new ArgumentOutOfRangeException(nameof(ScaleMode));
        return (PrintLayoutOptions)MemberwiseClone();
    }
}
