namespace OfficeIMO.Rtf;

/// <summary>
/// Paragraph tab stop.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfTabStop {
    private OfficeLength _position;

    /// <summary>Creates a tab stop at the specified position.</summary>
    public RtfTabStop(OfficeLength position, RtfTabAlignment alignment = RtfTabAlignment.Left, RtfTabLeader leader = RtfTabLeader.None) {
        Position = position;
        Alignment = alignment;
        Leader = leader;
    }

    /// <summary>Tab stop position, measured from the left indent.</summary>
    public OfficeLength Position {
        get => _position;
        set {
            if (value < OfficeLength.Zero || value.ToTwips() > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(value), "Tab stop position must be non-negative and fit RTF's range.");
            _position = value;
        }
    }

    internal int PositionTwips => RtfNativeUnits.Twips(Position);

    /// <summary>Tab stop alignment.</summary>
    public RtfTabAlignment Alignment { get; set; }

    /// <summary>Tab leader style.</summary>
    public RtfTabLeader Leader { get; set; }

    /// <summary>Sets the tab stop alignment.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTabStop SetAlignment(RtfTabAlignment alignment) {
        Alignment = alignment;
        return this;
    }

    /// <summary>Sets the tab leader style.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTabStop SetLeader(RtfTabLeader leader) {
        Leader = leader;
        return this;
    }
}
