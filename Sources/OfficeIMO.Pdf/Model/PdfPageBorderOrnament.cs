namespace OfficeIMO.Pdf;

/// <summary>The patterns a page border can have besides straight lines, all drawn from plain shapes.</summary>
internal enum PdfPageBorderPattern {
    Wave,
    DoubleWave,
    SlantedDashDot,
    Dashes,
    Dots,
    Squares,
    ThinLines,
    HollowDashes,
    HollowDots,
    HollowSquares,
    WideInner,
    WideMiddle,
    WideOuter,
    CheckedBar,
    Checkers,
    Diamonds
}

/// <summary>A pattern along one side of a page border, and how long one repeat of it is.</summary>
internal sealed record PdfPageBorderOrnament(PdfPageBorderPattern Pattern, double Period);
