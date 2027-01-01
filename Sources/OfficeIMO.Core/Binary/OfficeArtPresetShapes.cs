namespace OfficeIMO.Drawing.Binary;

/// <summary>Maps OfficeArt shape types (MSOSPT) to the preset shapes of DrawingML and back.</summary>
internal static class OfficeArtPresetShapes {
    internal const ushort Freeform = 0, RoundRectangle = 2, Trapezoid = 8, Arc = 19, Line = 20, Donut = 23, StraightConnector = 32, PictureFrame = 75, TextBox = 202;
    private const ushort Last = 202;
    // Office measures adjustments in 21,600ths of the shape and DrawingML in 100,000ths.

    internal static bool TryGetPreset(ushort shapeType, out OfficePresetShapeType preset) {
        OfficePresetShapeType? value = shapeType switch {
            1 => OfficePresetShapeType.Rectangle,
            2 => OfficePresetShapeType.RoundRectangle,
            3 => OfficePresetShapeType.Ellipse,
            4 => OfficePresetShapeType.Diamond,
            5 => OfficePresetShapeType.Triangle,
            6 => OfficePresetShapeType.RightTriangle,
            7 => OfficePresetShapeType.Parallelogram,
            8 => OfficePresetShapeType.Trapezoid,
            9 => OfficePresetShapeType.Hexagon,
            10 => OfficePresetShapeType.Octagon,
            11 => OfficePresetShapeType.Plus,
            12 => OfficePresetShapeType.Star5,
            13 or 14 => OfficePresetShapeType.RightArrow,
            15 => OfficePresetShapeType.HomePlate,
            16 => OfficePresetShapeType.Cube,
            17 => OfficePresetShapeType.WedgeRoundRectangleCallout,
            18 => OfficePresetShapeType.Star16,
            19 => OfficePresetShapeType.Arc,
            20 => OfficePresetShapeType.Line,
            21 => OfficePresetShapeType.Plaque,
            22 => OfficePresetShapeType.Can,
            23 => OfficePresetShapeType.Donut,
            32 => OfficePresetShapeType.StraightConnector1,
            33 => OfficePresetShapeType.BentConnector2,
            34 => OfficePresetShapeType.BentConnector3,
            35 => OfficePresetShapeType.BentConnector4,
            36 => OfficePresetShapeType.BentConnector5,
            37 => OfficePresetShapeType.CurvedConnector2,
            38 => OfficePresetShapeType.CurvedConnector3,
            39 => OfficePresetShapeType.CurvedConnector4,
            40 => OfficePresetShapeType.CurvedConnector5,
            41 => OfficePresetShapeType.Callout1,
            42 => OfficePresetShapeType.Callout2,
            43 => OfficePresetShapeType.Callout3,
            44 => OfficePresetShapeType.AccentCallout1,
            45 => OfficePresetShapeType.AccentCallout2,
            46 => OfficePresetShapeType.AccentCallout3,
            47 => OfficePresetShapeType.BorderCallout1,
            48 => OfficePresetShapeType.BorderCallout2,
            49 => OfficePresetShapeType.BorderCallout3,
            50 => OfficePresetShapeType.AccentBorderCallout1,
            51 => OfficePresetShapeType.AccentBorderCallout2,
            52 => OfficePresetShapeType.AccentBorderCallout3,
            53 => OfficePresetShapeType.Ribbon,
            54 => OfficePresetShapeType.Ribbon2,
            55 => OfficePresetShapeType.Chevron,
            56 => OfficePresetShapeType.Pentagon,
            57 => OfficePresetShapeType.NoSmoking,
            58 => OfficePresetShapeType.Star8,
            59 => OfficePresetShapeType.Star16,
            60 => OfficePresetShapeType.Star32,
            61 => OfficePresetShapeType.WedgeRectangleCallout,
            62 => OfficePresetShapeType.WedgeRoundRectangleCallout,
            63 => OfficePresetShapeType.WedgeEllipseCallout,
            64 => OfficePresetShapeType.Wave,
            65 => OfficePresetShapeType.FoldedCorner,
            66 => OfficePresetShapeType.LeftArrow,
            67 => OfficePresetShapeType.DownArrow,
            68 => OfficePresetShapeType.UpArrow,
            69 => OfficePresetShapeType.LeftRightArrow,
            70 => OfficePresetShapeType.UpDownArrow,
            71 => OfficePresetShapeType.IrregularSeal1,
            72 => OfficePresetShapeType.IrregularSeal2,
            73 => OfficePresetShapeType.LightningBolt,
            74 => OfficePresetShapeType.Heart,
            76 => OfficePresetShapeType.QuadArrow,
            77 => OfficePresetShapeType.LeftArrowCallout,
            78 => OfficePresetShapeType.RightArrowCallout,
            79 => OfficePresetShapeType.UpArrowCallout,
            80 => OfficePresetShapeType.DownArrowCallout,
            81 => OfficePresetShapeType.LeftRightArrowCallout,
            82 => OfficePresetShapeType.UpDownArrowCallout,
            83 => OfficePresetShapeType.QuadArrowCallout,
            84 => OfficePresetShapeType.Bevel,
            85 => OfficePresetShapeType.LeftBracket,
            86 => OfficePresetShapeType.RightBracket,
            87 => OfficePresetShapeType.LeftBrace,
            88 => OfficePresetShapeType.RightBrace,
            89 => OfficePresetShapeType.LeftUpArrow,
            90 => OfficePresetShapeType.BentUpArrow,
            91 => OfficePresetShapeType.BentArrow,
            92 => OfficePresetShapeType.Star24,
            93 => OfficePresetShapeType.StripedRightArrow,
            94 => OfficePresetShapeType.NotchedRightArrow,
            95 => OfficePresetShapeType.BlockArc,
            96 => OfficePresetShapeType.SmileyFace,
            97 => OfficePresetShapeType.VerticalScroll,
            98 => OfficePresetShapeType.HorizontalScroll,
            99 or 100 => OfficePresetShapeType.CircularArrow,
            101 => OfficePresetShapeType.UTurnArrow,
            102 => OfficePresetShapeType.CurvedRightArrow,
            103 => OfficePresetShapeType.CurvedLeftArrow,
            104 => OfficePresetShapeType.CurvedUpArrow,
            105 => OfficePresetShapeType.CurvedDownArrow,
            106 => OfficePresetShapeType.CloudCallout,
            107 => OfficePresetShapeType.EllipseRibbon,
            108 => OfficePresetShapeType.EllipseRibbon2,
            109 => OfficePresetShapeType.FlowChartProcess,
            110 => OfficePresetShapeType.FlowChartDecision,
            111 => OfficePresetShapeType.FlowChartInputOutput,
            112 => OfficePresetShapeType.FlowChartPredefinedProcess,
            113 => OfficePresetShapeType.FlowChartInternalStorage,
            114 => OfficePresetShapeType.FlowChartDocument,
            115 => OfficePresetShapeType.FlowChartMultidocument,
            116 => OfficePresetShapeType.FlowChartTerminator,
            117 => OfficePresetShapeType.FlowChartPreparation,
            118 => OfficePresetShapeType.FlowChartManualInput,
            119 => OfficePresetShapeType.FlowChartManualOperation,
            120 => OfficePresetShapeType.FlowChartConnector,
            121 => OfficePresetShapeType.FlowChartPunchedCard,
            122 => OfficePresetShapeType.FlowChartPunchedTape,
            123 => OfficePresetShapeType.FlowChartSummingJunction,
            124 => OfficePresetShapeType.FlowChartOr,
            125 => OfficePresetShapeType.FlowChartCollate,
            126 => OfficePresetShapeType.FlowChartSort,
            127 => OfficePresetShapeType.FlowChartExtract,
            128 => OfficePresetShapeType.FlowChartMerge,
            129 => OfficePresetShapeType.FlowChartOfflineStorage,
            130 => OfficePresetShapeType.FlowChartOnlineStorage,
            131 => OfficePresetShapeType.FlowChartMagneticTape,
            132 => OfficePresetShapeType.FlowChartMagneticDisk,
            133 => OfficePresetShapeType.FlowChartMagneticDrum,
            134 => OfficePresetShapeType.FlowChartDisplay,
            135 => OfficePresetShapeType.FlowChartDelay,
            176 => OfficePresetShapeType.FlowChartAlternateProcess,
            177 => OfficePresetShapeType.FlowChartOffpageConnector,
            178 => OfficePresetShapeType.Callout1,
            179 => OfficePresetShapeType.AccentCallout1,
            180 => OfficePresetShapeType.BorderCallout1,
            181 => OfficePresetShapeType.AccentBorderCallout1,
            182 => OfficePresetShapeType.LeftRightUpArrow,
            183 => OfficePresetShapeType.Sun,
            184 => OfficePresetShapeType.Moon,
            185 => OfficePresetShapeType.BracketPair,
            186 => OfficePresetShapeType.BracePair,
            187 => OfficePresetShapeType.Star4,
            188 => OfficePresetShapeType.DoubleWave,
            189 => OfficePresetShapeType.ActionButtonBlank,
            190 => OfficePresetShapeType.ActionButtonHome,
            191 => OfficePresetShapeType.ActionButtonHelp,
            192 => OfficePresetShapeType.ActionButtonInformation,
            193 => OfficePresetShapeType.ActionButtonForwardNext,
            194 => OfficePresetShapeType.ActionButtonBackPrevious,
            195 => OfficePresetShapeType.ActionButtonEnd,
            196 => OfficePresetShapeType.ActionButtonBeginning,
            197 => OfficePresetShapeType.ActionButtonReturn,
            198 => OfficePresetShapeType.ActionButtonDocument,
            199 => OfficePresetShapeType.ActionButtonSound,
            200 => OfficePresetShapeType.ActionButtonMovie,
            _ => null
        };
        preset = value.GetValueOrDefault();
        return value.HasValue;
    }

    /// <summary>The shape type of a preset. When several types show the same preset, this is the one that shows it exactly.</summary>
    internal static bool TryGetShapeType(OfficePresetShapeType preset, out ushort shapeType) {
        shapeType = 0;
        for (ushort candidate = 1; candidate <= Last; candidate++) {
            if (!TryGetPreset(candidate, out OfficePresetShapeType mapped) || mapped != preset) continue;
            bool exact = !IsApproximation(candidate);
            if (exact || shapeType == 0) shapeType = candidate;
            if (exact) break;
        }
        return shapeType != 0;
    }

    internal static bool IsConnector(ushort shapeType) => shapeType is >= 32 and <= 40;

    /// <summary>
    /// Whether DrawingML draws the preset in another way: its trapezoid is narrow at the top, and its arc is a part of an ellipse that
    /// fills the frame, while the one of OfficeArt fills the frame itself.
    /// </summary>
    internal static bool IsDrawnDifferently(ushort shapeType) => shapeType is Trapezoid or Arc;

    /// <summary>The outline of a shape type that <see cref="IsDrawnDifferently"/>, with the paths that are filled and those with a line.</summary>
    internal static IReadOnlyList<(IReadOnlyList<OfficePathCommand> Commands, bool Filled, bool Stroked)> GetOutline(ushort shapeType, int? adjustment, double width, double height) {
        if (shapeType == Trapezoid) {
            double inset = Math.Max(0, Math.Min(10800, adjustment ?? 5400)) / 21600D * width;
            return new (IReadOnlyList<OfficePathCommand>, bool, bool)[] { (new[] { OfficePathCommand.MoveTo(0D, 0D), OfficePathCommand.LineTo(width, 0D),
                OfficePathCommand.LineTo(width - inset, height), OfficePathCommand.LineTo(inset, height), OfficePathCommand.Close() }, true, true) };
        }
        const double Control = 0.5522847498307936D;
        var arc = new[] { OfficePathCommand.MoveTo(0D, 0D), OfficePathCommand.CubicBezierTo(width * Control, 0D, width, height * (1D - Control), width, height) };
        return new (IReadOnlyList<OfficePathCommand>, bool, bool)[] {
            (arc.Concat(new[] { OfficePathCommand.LineTo(0D, height), OfficePathCommand.Close() }).ToArray(), true, false), (arc, false, true)
        };
    }

    /// <summary>Whether DrawingML only has a similar preset for the shape type.</summary>
    internal static bool IsApproximation(ushort shapeType) => shapeType is 14 or 17 or 18 or 100 or >= 178 and <= 181;

    /// <summary>
    /// The adjustments of a shape type that both formats have, or none when its adjustments don't match. OfficeArt measures them on a grid of
    /// 21,600 units that is stretched over the shape. DrawingML uses shares, often of the shorter side, so also the defaults of the two differ.
    /// </summary>
    internal static IReadOnlyList<OfficeArtPresetAdjustment> GetAdjustments(ushort shapeType) => shapeType switch {
        2 or 21 or 185 => One(3600, 16667, OfficeArtAdjustmentMeasure.Share),
        5 or 184 => One(10800, 50000, OfficeArtAdjustmentMeasure.Share),
        7 or 9 => One(5400, 25000, OfficeArtAdjustmentMeasure.FromLeft),
        10 => One(6326, 29289, OfficeArtAdjustmentMeasure.Share),
        11 or 16 or 23 or 183 => One(5400, 25000, OfficeArtAdjustmentMeasure.Share),
        13 or 93 or 94 => Arrow(16200, OfficeArtAdjustmentMeasure.FromRight),
        15 or 55 => One(16200, 50000, OfficeArtAdjustmentMeasure.FromRight),
        22 => One(5400, 25000, OfficeArtAdjustmentMeasure.FromTop),
        34 or 38 => Connector(1),
        35 or 39 => Connector(2),
        36 or 40 => Connector(3),
        43 or 46 or 49 or 52 => ThreePartCallout,
        58 => One(2538, 37500, OfficeArtAdjustmentMeasure.BeforeMiddle),
        59 or 60 or 92 => One(2700, 37500, OfficeArtAdjustmentMeasure.BeforeMiddle),
        61 or 62 or 63 or 106 => new OfficeArtPresetAdjustment[] {
            new(0, "adj1", 1350, -20833, OfficeArtAdjustmentMeasure.AfterMiddle), new(1, "adj2", 25920, 62500, OfficeArtAdjustmentMeasure.AfterMiddle)
        },
        64 => Wave(2809, 12500),
        65 => One(18900, 16667, OfficeArtAdjustmentMeasure.FromEnd),
        66 => Arrow(5400, OfficeArtAdjustmentMeasure.FromLeft),
        67 => Arrow(16200, OfficeArtAdjustmentMeasure.FromBottom),
        68 => Arrow(5400, OfficeArtAdjustmentMeasure.FromTop),
        69 => Arrow(4320, OfficeArtAdjustmentMeasure.FromLeft),
        70 => Arrow(4320, OfficeArtAdjustmentMeasure.FromTop, headSlot: 1),
        84 => One(2700, 12500, OfficeArtAdjustmentMeasure.Share),
        85 or 86 => One(1800, 8333, OfficeArtAdjustmentMeasure.FromTop),
        87 or 88 => new OfficeArtPresetAdjustment[] {
            new(0, "adj1", 1800, 8333, OfficeArtAdjustmentMeasure.FromTop), new(1, "adj2", 10800, 50000, OfficeArtAdjustmentMeasure.Share)
        },
        186 => One(1800, 8333, OfficeArtAdjustmentMeasure.Share),
        187 => One(8100, 12500, OfficeArtAdjustmentMeasure.BeforeMiddle),
        188 => Wave(1404, 6250),
        _ => Array.Empty<OfficeArtPresetAdjustment>()
    };

    /// <summary>
    /// The OfficeArt adjustments of a preset in a frame of the given size. Also a shape without changed ones can need some, because the
    /// defaults of the two formats differ. Returns false when OfficeArt has no such adjustment or draws the preset in another way.
    /// </summary>
    internal static bool TryWriteAdjustments(ushort shapeType, string presetName, IReadOnlyDictionary<string, long> adjustments, double width, double height,
        out IReadOnlyList<(int Slot, int Value)> values) {
        var result = new List<(int, int)>();
        values = result;
        if (IsDrawnDifferently(shapeType)) return false;
        IReadOnlyList<OfficeArtPresetAdjustment> known = GetAdjustments(shapeType);
        IReadOnlyDictionary<string, long> defaults = OfficeShapePresets.GetDefaultAdjustments(presetName);
        foreach (KeyValuePair<string, long> pair in adjustments) {
            if ((!defaults.TryGetValue(pair.Key, out long usual) || usual != pair.Value) && !known.Any(item => IsNamed(item, pair.Key))) return false;
        }
        foreach (OfficeArtPresetAdjustment item in known.OrderBy(static item => item.Slot)) {
            long? own = adjustments.Where(pair => IsNamed(item, pair.Key)).Select(static pair => (long?)pair.Value).FirstOrDefault();
            // PowerPoint bends a connector that states nothing at its start.
            if (own == null && IsConnector(shapeType)) own = item.DrawingDefault;
            if (item.FromDrawing(own, width, height) is int value) result.Add((item.Slot, value));
        }
        return true;

        // The first adjustment is called adj or adj1.
        static bool IsNamed(OfficeArtPresetAdjustment adjustment, string name) => adjustment.Name == name || adjustment.Name is "adj" or "adj1" && name is "adj" or "adj1";
    }

    /// <summary>The DrawingML adjustments of a preset with OfficeArt adjustments in a frame of the given size. Empty when it shows its usual proportions.</summary>
    internal static IReadOnlyDictionary<string, long> ReadAdjustments(ushort shapeType, string presetName, IReadOnlyList<int?> values, double width, double height) {
        var own = new Dictionary<string, long>();
        foreach (OfficeArtPresetAdjustment adjustment in GetAdjustments(shapeType)) {
            if (adjustment.ToDrawing(values[adjustment.Slot], width, height) is long value) own[adjustment.Name] = value;
        }
        return own.Count == 0 ? own : OfficeShapePresets.GetDefaultAdjustments(presetName)
            .ToDictionary(guide => guide.Key, guide => own.TryGetValue(guide.Key, out long changed) ? changed : guide.Value);
    }

    /// <summary>Whether a shape has adjustments that DrawingML measures in a way that isn't known here, so it gets its usual proportions.</summary>
    internal static bool LosesAdjustments(ushort shapeType, IReadOnlyList<OfficeArtProperty> properties) =>
        shapeType is not (Freeform or TextBox or Trapezoid or Line or StraightConnector or PictureFrame) && OfficeArtShapeGeometry.Decode(properties).HasAdjustments && GetAdjustments(shapeType).Count == 0;

    private static OfficeArtPresetAdjustment[] One(int value, long drawingValue, OfficeArtAdjustmentMeasure measure) =>
        new OfficeArtPresetAdjustment[] { new(0, "adj", value, drawingValue, measure) };

    // OfficeArt has the line of these callouts on the right and DrawingML has it on the left. The points count from the tip, each with its place across and down.
    private static readonly OfficeArtPresetAdjustment[] ThreePartCallout = {
        new(0, "adj8", 23400, -8333, OfficeArtAdjustmentMeasure.Share), new(1, "adj7", 24400, 112963, OfficeArtAdjustmentMeasure.Share),
        new(2, "adj6", 25200, -16667, OfficeArtAdjustmentMeasure.Share), new(3, "adj5", 21600, 100000, OfficeArtAdjustmentMeasure.Share),
        new(4, "adj4", 25200, -16667, OfficeArtAdjustmentMeasure.Share), new(5, "adj3", 4050, 18750, OfficeArtAdjustmentMeasure.Share),
        new(6, "adj2", 23400, -8333, OfficeArtAdjustmentMeasure.Share), new(7, "adj1", 4050, 18750, OfficeArtAdjustmentMeasure.Share)
    };

    // The length of the head, and the thickness of the shaft.
    private static OfficeArtPresetAdjustment[] Arrow(int head, OfficeArtAdjustmentMeasure measure, int headSlot = 0) =>
        new OfficeArtPresetAdjustment[] { new(headSlot, "adj2", head, 50000, measure), new(1 - headSlot, "adj1", 5400, 50000, OfficeArtAdjustmentMeasure.AroundMiddle) };

    private static OfficeArtPresetAdjustment[] Wave(int height, long drawingHeight) => new OfficeArtPresetAdjustment[] {
        new(0, "adj1", height, drawingHeight, OfficeArtAdjustmentMeasure.Share), new(1, "adj2", 10800, 0, OfficeArtAdjustmentMeasure.AfterMiddle)
    };

    private static OfficeArtPresetAdjustment[] Connector(int count) => Enumerable.Range(0, count)
        .Select(static index => new OfficeArtPresetAdjustment(index, "adj" + (char)('1' + index), 10800, 50000, OfficeArtAdjustmentMeasure.Share)).ToArray();

}

/// <summary>What an OfficeArt adjustment measures.</summary>
internal enum OfficeArtAdjustmentMeasure {
    /// <summary>A share of the shape, which DrawingML measures from the same point.</summary>
    Share,
    /// <summary>A share of the shape, which DrawingML measures from the other end.</summary>
    FromEnd,
    /// <summary>The place after the middle.</summary>
    AfterMiddle,
    /// <summary>The place before the middle.</summary>
    BeforeMiddle,
    /// <summary>An edge of a band around the middle, of which DrawingML has the thickness. Past the middle there is no band.</summary>
    AroundMiddle,
    /// <summary>A place on the width, of which DrawingML has the distance from the left as a share of the shorter side.</summary>
    FromLeft,
    /// <summary>As <see cref="FromLeft"/>, from the right.</summary>
    FromRight,
    /// <summary>A place on the height, of which DrawingML has the distance from the top as a share of the shorter side.</summary>
    FromTop,
    /// <summary>As <see cref="FromTop"/>, from the bottom.</summary>
    FromBottom
}

/// <summary>An adjustment that OfficeArt and DrawingML both have.</summary>
/// <param name="Slot">Its place among the OfficeArt adjustments.</param>
/// <param name="Name">Its DrawingML name.</param>
/// <param name="Default">The OfficeArt value of a shape that has none.</param>
/// <param name="DrawingDefault">The DrawingML value of a shape that has none.</param>
/// <param name="Measure">What the OfficeArt value measures.</param>
internal readonly record struct OfficeArtPresetAdjustment(int Slot, string Name, int Default, long DrawingDefault, OfficeArtAdjustmentMeasure Measure) {
    private const double Grid = 21600D, Middle = 10800D, Shares = 100000D;
    // Both defaults are rounded, so smaller differences than this one, in shares, are none.
    private const long Tolerance = 500L;

    /// <summary>The DrawingML value, or null when the shape doesn't need one.</summary>
    internal long? ToDrawing(int? value, double width, double height) {
        double place = (value ?? Default) / Grid, sides = Sides(width, height);
        long result = (long)Math.Round(Shares * (Measure switch {
            OfficeArtAdjustmentMeasure.FromEnd => 1D - place,
            OfficeArtAdjustmentMeasure.AfterMiddle => place - 0.5D,
            OfficeArtAdjustmentMeasure.BeforeMiddle => 0.5D - place,
            OfficeArtAdjustmentMeasure.AroundMiddle => Math.Max(0D, 1D - 2D * place),
            OfficeArtAdjustmentMeasure.FromLeft or OfficeArtAdjustmentMeasure.FromTop => place * sides,
            OfficeArtAdjustmentMeasure.FromRight or OfficeArtAdjustmentMeasure.FromBottom => (1D - place) * sides,
            _ => place
        }), MidpointRounding.AwayFromZero);
        return value == null && Math.Abs(result - DrawingDefault) <= Tolerance ? null : result;
    }

    /// <summary>The OfficeArt value, or null when the shape doesn't need one.</summary>
    internal int? FromDrawing(long? value, double width, double height) {
        double share = (value ?? DrawingDefault) / Shares, sides = Sides(width, height);
        double result = Math.Round(Measure switch {
            OfficeArtAdjustmentMeasure.FromEnd => Grid - share * Grid,
            OfficeArtAdjustmentMeasure.AfterMiddle => Middle + share * Grid,
            OfficeArtAdjustmentMeasure.BeforeMiddle => Middle - share * Grid,
            OfficeArtAdjustmentMeasure.AroundMiddle => Middle - Math.Max(0D, share) * Middle,
            OfficeArtAdjustmentMeasure.FromLeft or OfficeArtAdjustmentMeasure.FromTop => Math.Max(0D, Math.Min(Grid, share / sides * Grid)),
            OfficeArtAdjustmentMeasure.FromRight or OfficeArtAdjustmentMeasure.FromBottom => Math.Max(0D, Math.Min(Grid, Grid - share / sides * Grid)),
            _ => share * Grid
        }, MidpointRounding.AwayFromZero);
        if (value == null && Math.Abs(result - Default) <= Tolerance * Grid / Shares) return null;
        return (int)Math.Max(int.MinValue, Math.Min(int.MaxValue, result));
    }

    // How many times longer than the shorter side the measured one is.
    private double Sides(double width, double height) => width <= 0D || height <= 0D ? 1D
        : (Measure is OfficeArtAdjustmentMeasure.FromTop or OfficeArtAdjustmentMeasure.FromBottom ? height : width) / Math.Min(width, height);
}
