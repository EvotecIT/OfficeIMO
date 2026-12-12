using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

/// <summary>A finishing operation; the values are the IPP <c>finishings</c> enums (PWG 5100.1).</summary>
public enum PdfPrintFinishing {
    /// <summary>Staple in the printer's default position.</summary>
    Staple = 4,
    /// <summary>Punch holes in the printer's default position.</summary>
    Punch = 5,
    /// <summary>Saddle-stitch along the fold.</summary>
    SaddleStitch = 8,
    /// <summary>Fold in the printer's default way.</summary>
    Fold = 10,
    /// <summary>One staple in the top-left corner.</summary>
    StapleTopLeft = 20,
    /// <summary>One staple in the bottom-left corner.</summary>
    StapleBottomLeft = 21,
    /// <summary>One staple in the top-right corner.</summary>
    StapleTopRight = 22,
    /// <summary>One staple in the bottom-right corner.</summary>
    StapleBottomRight = 23,
    /// <summary>Two staples along the left edge.</summary>
    StapleDualLeft = 28,
    /// <summary>Two staples along the top edge.</summary>
    StapleDualTop = 29,
    /// <summary>Two staples along the right edge.</summary>
    StapleDualRight = 30,
    /// <summary>Two staples along the bottom edge.</summary>
    StapleDualBottom = 31,
    /// <summary>Two holes along the left edge.</summary>
    PunchDualLeft = 74,
    /// <summary>Two holes along the top edge.</summary>
    PunchDualTop = 75,
    /// <summary>Two holes along the right edge.</summary>
    PunchDualRight = 76,
    /// <summary>Two holes along the bottom edge.</summary>
    PunchDualBottom = 77,
    /// <summary>Three holes along the left edge.</summary>
    PunchTripleLeft = 78,
    /// <summary>Three holes along the top edge.</summary>
    PunchTripleTop = 79,
    /// <summary>Three holes along the right edge.</summary>
    PunchTripleRight = 80,
    /// <summary>Three holes along the bottom edge.</summary>
    PunchTripleBottom = 81,
    /// <summary>Four holes along the left edge.</summary>
    PunchQuadLeft = 82,
    /// <summary>Four holes along the top edge.</summary>
    PunchQuadTop = 83,
    /// <summary>Four holes along the right edge.</summary>
    PunchQuadRight = 84,
    /// <summary>Four holes along the bottom edge.</summary>
    PunchQuadBottom = 85,
    /// <summary>Fold in half.</summary>
    FoldHalf = 93,
    /// <summary>Letter (tri-) fold.</summary>
    FoldLetter = 96,
    /// <summary>Z-fold.</summary>
    FoldZ = 100
}

/// <summary>Print quality; the values above <see cref="PrinterDefault"/> are the IPP <c>print-quality</c> enums.</summary>
public enum PdfPrintQuality {
    /// <summary>Keep the printer's default quality.</summary>
    PrinterDefault = 0,
    /// <summary>Fastest output with the least ink or toner.</summary>
    Draft = 3,
    /// <summary>The printer's normal quality.</summary>
    Normal = 4,
    /// <summary>Best quality.</summary>
    High = 5
}

/// <summary>A media type a printer offers, such as plain paper, glossy photo paper or labels.</summary>
/// <param name="Id">Provider identifier: an IPP <c>media-type</c> keyword or a Windows <c>DMMEDIA</c> code. Pass it as <see cref="PdfPrintDeliveryOptions.MediaTypeId"/>.</param>
/// <param name="Name">Display name.</param>
public sealed record PdfPrinterMediaType(string Id, string Name) {
    /// <inheritdoc />
    public override string ToString() => Name;
}

/// <summary>A range of paper sizes the printer accepts besides its listed sizes, such as custom cut sheets or roll media.</summary>
/// <param name="Minimum">Smallest width and length, on the axes the printer reports: width across the feed, length along it.</param>
/// <param name="Maximum">Largest width and length. Roll media report the longest sheet they cut.</param>
/// <param name="IsRoll">True for roll media, which the printer cuts to each sheet's length.</param>
public sealed record PdfPrinterCustomMediaRange(PdfPageSize Minimum, PdfPageSize Maximum, bool IsRoll) {
    /// <summary>Whether a sheet of this size, in either orientation, fits the range.</summary>
    public bool Contains(PdfPageSize paper) => Fits(paper.Width.ToPoints(), paper.Height.ToPoints()) || Fits(paper.Height.ToPoints(), paper.Width.ToPoints());

    /// <summary>Whether a sheet fits with <paramref name="width"/> across the feed and <paramref name="length"/> along it, in points.</summary>
    internal bool Fits(double width, double length) {
        // Half a point absorbs the rounding of sizes given in hundredths of a millimetre or tenths of an inch.
        const double Tolerance = 0.5;
        return width >= Minimum.Width.ToPoints() - Tolerance && width <= Maximum.Width.ToPoints() + Tolerance
            && length >= Minimum.Height.ToPoints() - Tolerance && length <= Maximum.Height.ToPoints() + Tolerance;
    }
}

/// <summary>Whether a printer is ready, busy or needs attention.</summary>
public enum PdfPrinterState {
    /// <summary>Ready for new jobs.</summary>
    Idle,
    /// <summary>Processing or printing a job.</summary>
    Processing,
    /// <summary>Stopped; the state reasons say why, such as <c>media-empty</c> or <c>paused</c>.</summary>
    Stopped,
    /// <summary>The device did not report a recognized state.</summary>
    Unknown
}

/// <summary>A printer's current state, reported the same way by every transport.</summary>
/// <param name="PrinterName">The printer name or URI that was queried.</param>
/// <param name="State">Current state.</param>
public sealed record PdfPrinterStatus(string PrinterName, PdfPrinterState State) {
    /// <summary>
    /// Machine-readable reasons, using the IPP <c>printer-state-reasons</c> keywords on every transport where one fits, such as
    /// <c>media-empty</c>, <c>media-jam</c>, <c>paused</c>, <c>offline</c>, <c>toner-low</c> or <c>door-open</c>.
    /// A severity suffix (<c>-report</c>, <c>-warning</c>, <c>-error</c>) is kept as the printer sent it.
    /// </summary>
    public IReadOnlyList<string> StateReasons { get; init; } = [];
    /// <summary>Human-readable status text from the printer or spooler.</summary>
    public string? StateMessage { get; init; }
    /// <summary>Whether the printer or queue currently accepts new jobs, when it says.</summary>
    public bool? IsAcceptingJobs { get; init; }

    /// <summary>True when a reason starts with <paramref name="reason"/>, ignoring any severity suffix.</summary>
    public bool HasReason(string reason) {
        ArgumentNullException.ThrowIfNull(reason);
        return StateReasons.Any(item => item == reason || item.StartsWith(reason + "-", StringComparison.Ordinal) && IsSeverity(item.Substring(reason.Length + 1)));
    }

    private static bool IsSeverity(string suffix) => suffix is "report" or "warning" or "error";
}
