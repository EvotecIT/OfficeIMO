namespace OfficeIMO.Drawing;

/// <summary>The outlines of the icons Excel shows in conditional formats.</summary>
internal enum OfficeConditionalIconShape {
    Circle, RimmedCircle, Diamond, Triangle,
    CircledCheck, CircledExclamation, CircledCross, Check, Exclamation, Cross,
    UpArrow, RisingArrow, SideArrow, FallingArrow, DownArrow,
    Flag, Bars, Quarters, Boxes, Star, SmallUpTriangle, Dash, SmallDownTriangle
}

/// <summary>The colors of the icons.</summary>
internal enum OfficeConditionalIconColor { Red, Gold, Green, Gray, Charcoal, LightGray, Pink, LightRed, LightGreen, Orange }

/// <summary>One icon of a conditional format, as it is drawn. The public kind names the closest icon callers can ask for.</summary>
internal readonly struct OfficeConditionalIcon : IEquatable<OfficeConditionalIcon> {
    internal OfficeConditionalIcon(OfficeConditionalIconKind kind, OfficeConditionalIconShape shape, OfficeConditionalIconColor color = OfficeConditionalIconColor.Gray, int level = 0) {
        Kind = kind;
        Shape = shape;
        Color = color;
        Level = level;
    }

    internal OfficeConditionalIconKind Kind { get; }

    internal OfficeConditionalIconShape Shape { get; }

    internal OfficeConditionalIconColor Color { get; }

    /// <summary>How many bars, quarters or boxes are filled, or how many halves of a star.</summary>
    internal int Level { get; }

    internal static OfficeConditionalIcon None { get; } = new(OfficeConditionalIconKind.None, default);

    public static implicit operator OfficeConditionalIcon(OfficeConditionalIconKind kind) => kind switch {
        OfficeConditionalIconKind.None => None,
        OfficeConditionalIconKind.GreenUpArrow => new(kind, OfficeConditionalIconShape.UpArrow, OfficeConditionalIconColor.Green),
        OfficeConditionalIconKind.YellowUpArrow => new(kind, OfficeConditionalIconShape.RisingArrow, OfficeConditionalIconColor.Gold),
        OfficeConditionalIconKind.YellowSideArrow => new(kind, OfficeConditionalIconShape.SideArrow, OfficeConditionalIconColor.Gold),
        OfficeConditionalIconKind.YellowDownArrow => new(kind, OfficeConditionalIconShape.FallingArrow, OfficeConditionalIconColor.Gold),
        OfficeConditionalIconKind.RedDownArrow => new(kind, OfficeConditionalIconShape.DownArrow, OfficeConditionalIconColor.Red),
        OfficeConditionalIconKind.GreenCheck => new(kind, OfficeConditionalIconShape.Check, OfficeConditionalIconColor.Green),
        OfficeConditionalIconKind.YellowExclamation => new(kind, OfficeConditionalIconShape.Exclamation, OfficeConditionalIconColor.Gold),
        OfficeConditionalIconKind.RedCross => new(kind, OfficeConditionalIconShape.Cross, OfficeConditionalIconColor.LightRed),
        OfficeConditionalIconKind.GreenCircle => new(kind, OfficeConditionalIconShape.Circle, OfficeConditionalIconColor.Green),
        OfficeConditionalIconKind.LightGreenCircle => new(kind, OfficeConditionalIconShape.Circle, OfficeConditionalIconColor.LightGreen),
        OfficeConditionalIconKind.YellowCircle => new(kind, OfficeConditionalIconShape.Circle, OfficeConditionalIconColor.Gold),
        OfficeConditionalIconKind.OrangeCircle => new(kind, OfficeConditionalIconShape.Circle, OfficeConditionalIconColor.Orange),
        OfficeConditionalIconKind.RedCircle => new(kind, OfficeConditionalIconShape.Circle, OfficeConditionalIconColor.Red),
        OfficeConditionalIconKind.GreenFlag => new(kind, OfficeConditionalIconShape.Flag, OfficeConditionalIconColor.Green),
        OfficeConditionalIconKind.YellowFlag => new(kind, OfficeConditionalIconShape.Flag, OfficeConditionalIconColor.Gold),
        OfficeConditionalIconKind.RedFlag => new(kind, OfficeConditionalIconShape.Flag, OfficeConditionalIconColor.Red),
        >= OfficeConditionalIconKind.RatingOne and <= OfficeConditionalIconKind.RatingFive =>
            new(kind, OfficeConditionalIconShape.Bars, level: kind - OfficeConditionalIconKind.RatingOne),
        >= OfficeConditionalIconKind.QuarterEmpty and <= OfficeConditionalIconKind.QuarterFull =>
            new(kind, OfficeConditionalIconShape.Quarters, OfficeConditionalIconColor.Charcoal, kind - OfficeConditionalIconKind.QuarterEmpty),
        _ => throw new ArgumentOutOfRangeException(nameof(kind))
    };

    public bool Equals(OfficeConditionalIcon other) =>
        Kind == other.Kind && Shape == other.Shape && Color == other.Color && Level == other.Level;

    public override bool Equals(object? obj) => obj is OfficeConditionalIcon other && Equals(other);

    public override int GetHashCode() => ((int)Kind * 31 + (int)Shape) * 31 * 31 + (int)Color * 31 + Level;
}
