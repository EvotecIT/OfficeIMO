using P = OfficeIMO.Drawing.OfficePresetPatternType;

namespace OfficeIMO.Drawing;

/// <summary>The 8 by 8 pixel tiles of the preset pattern fills, as measured on what Office draws.</summary>
internal static class OfficePresetPatterns {
    /// <summary>Whether a pixel shows the foreground color. The tile repeats in both directions.</summary>
    internal static bool IsForeground(P pattern, int x, int y) => (Tile(pattern) >> (63 - (y & 7) * 8 - (x & 7)) & 1UL) != 0UL;

    // Office draws the lines of these three patterns with soft edges: how much of a pixel is covered by its distance from the line.
    private static readonly double[] SoftEdge = { 0.76D, 0.57D, 0.18D, 0D, 0D, 0D, 0.18D, 0.57D };

    /// <summary>How much of a pixel of a pattern has the foreground color, from 0 to 1.</summary>
    internal static double GetCoverage(P pattern, int x, int y) => pattern switch {
        P.DownwardDiagonal => SoftEdge[(x - y) & 7],
        P.UpwardDiagonal => SoftEdge[(x + y + 1) & 7],
        P.DiagonalCross => Math.Max(SoftEdge[(x - y) & 7], SoftEdge[(x + y + 1) & 7]),
        _ => IsForeground(pattern, x, y) ? 1D : 0D
    };

    // The DrawingML names, in the order of the enumeration.
    private static readonly string[] Tokens = {
        "pct5", "pct10", "pct20", "pct25", "pct30", "pct40", "pct50", "pct60", "pct70", "pct75", "pct80", "pct90",
        "horz", "vert", "ltHorz", "ltVert", "dkHorz", "dkVert", "narHorz", "narVert", "dashHorz", "dashVert", "cross", "dnDiag",
        "upDiag", "ltDnDiag", "ltUpDiag", "dkDnDiag", "dkUpDiag", "wdDnDiag", "wdUpDiag", "dashDnDiag", "dashUpDiag", "diagCross", "smCheck", "lgCheck",
        "smGrid", "lgGrid", "dotGrid", "smConfetti", "lgConfetti", "horzBrick", "diagBrick", "solidDmnd", "openDmnd", "dotDmnd", "plaid", "sphere",
        "weave", "divot", "shingle", "wave", "trellis", "zigZag",
    };

    /// <summary>The pattern with a DrawingML name, or null.</summary>
    internal static P? FromToken(string? token) => Array.IndexOf(Tokens, token) is int index and >= 0 ? (P)index : null;

    /// <summary>The DrawingML name of a pattern.</summary>
    internal static string ToToken(P pattern) => Tokens[(int)pattern];

    // One byte for each row from the top, with its leftmost pixel in the highest bit.
    private static ulong Tile(P pattern) => pattern switch {
        P.Percent5 => 0x8000000008000000,
        P.Percent10 => 0x8000080080000800,
        P.Percent20 => 0x8800220088002200,
        P.Percent25 => 0x8822882288228822,
        P.Percent30 => 0xAA44AA11AA44AA11,
        P.Percent40 => 0xAA55AA51AA55AA15,
        P.Percent50 => 0xAA55AA55AA55AA55,
        P.Percent60 => 0xEE55BB55EE55BB55,
        P.Percent70 => 0x77DD77DD77DD77DD,
        P.Percent75 => 0x77FFDDFF77FFDDFF,
        P.Percent80 => 0xEFFFFEFFEFFFFEFF,
        P.Percent90 => 0xFFFFFFF7FFFFFF7F,
        P.Horizontal => 0xFF00000000000000,
        P.Vertical => 0x8080808080808080,
        P.LightHorizontal => 0xFF000000FF000000,
        P.LightVertical => 0x8888888888888888,
        P.DarkHorizontal => 0xFFFF0000FFFF0000,
        P.DarkVertical => 0xCCCCCCCCCCCCCCCC,
        P.NarrowHorizontal => 0xFF00FF00FF00FF00,
        P.NarrowVertical => 0x5555555555555555,
        P.DashedHorizontal => 0xF00000000F000000,
        P.DashedVertical => 0x8080808008080808,
        P.Cross => 0xFF80808080808080,
        P.DownwardDiagonal => 0x8040201008040201,
        P.UpwardDiagonal => 0x0102040810204080,
        P.LightDownwardDiagonal => 0x8844221188442211,
        P.LightUpwardDiagonal => 0x1122448811224488,
        P.DarkDownwardDiagonal => 0xCC663399CC663399,
        P.DarkUpwardDiagonal => 0x3366CC993366CC99,
        P.WideDownwardDiagonal => 0xC1E070381C0E0783,
        P.WideUpwardDiagonal => 0x83070E1C3870E0C1,
        P.DashedDownwardDiagonal => 0x0000884422110000,
        P.DashedUpwardDiagonal => 0x0000112244880000,
        P.DiagonalCross => 0x8142241818244281,
        P.SmallCheckerBoard => 0x9966669999666699,
        P.LargeCheckerBoard => 0xF0F0F0F00F0F0F0F,
        P.SmallGrid => 0xFF888888FF888888,
        P.LargeGrid => 0xFF80808080808080,
        P.DottedGrid => 0xAA00800080008000,
        P.SmallConfetti => 0x8008400210012004,
        P.LargeConfetti => 0xB130031BD8C00C8D,
        P.HorizontalBrick => 0xFF808080FF080808,
        P.DiagonalBrick => 0x0102040818244281,
        P.SolidDiamond => 0x10387CFE7C381000,
        P.OpenDiamond => 0x8244281028448201,
        P.DottedDiamond => 0x8000220008002200,
        P.Plaid => 0xAA55AA55F0F0F0F0,
        P.Sphere => 0x77898F8F7798F8F8,
        P.Weave => 0x8854224588142251,
        P.Divot => 0x0010081000800180,
        P.Shingle => 0x038448300C020101,
        P.Wave => 0x001825C0001825C0,
        P.Trellis => 0xFF66FF99FF66FF99,
        P.ZigZag => 0x8142241881422418,
        _ => 0UL
    };
}
