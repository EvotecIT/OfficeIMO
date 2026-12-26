namespace OfficeIMO.Word.Rtf;

public static partial class WordRtfConverterExtensions {
    /// <summary>
    /// Reads the frame that a paragraph or style ends up with. Word merges each setting along the style chain, nearest first,
    /// while an RTF paragraph or style states its whole frame.
    /// </summary>
    private static void CopyParagraphFrame(IEnumerable<OfficeXmlNode> sources, RtfParagraphFrame destination) {
        List<OfficeXmlNode> properties = sources.ToList();
        destination.NoOverlap = ReadToggle(First(properties, "suppressOverlap"));
        List<OfficeXmlNode> frames = properties.Select(static item => item.ModelChild("framePr")).Where(static frame => frame.Exists).ToList();
        if (frames.Count == 0) return;

        destination.WidthTwips = Twips("w");
        int? height = Twips("h");
        destination.HeightTwips = Value("hRule") == "exact" ? -height : height;
        // Word measures from the page when no anchor is given, RTF from the column.
        destination.HorizontalAnchor = Value("hAnchor") switch {
            "text" => RtfFrameHorizontalAnchor.Column,
            "margin" => RtfFrameHorizontalAnchor.Margin,
            _ => RtfFrameHorizontalAnchor.Page
        };
        destination.VerticalAnchor = Value("vAnchor") switch {
            "text" => RtfFrameVerticalAnchor.Paragraph,
            "page" => RtfFrameVerticalAnchor.Page,
            _ => RtfFrameVerticalAnchor.Margin
        };
        destination.HorizontalPosition = Value("xAlign", "x") switch {
            "left" => RtfFrameHorizontalPosition.Left,
            "center" => RtfFrameHorizontalPosition.Center,
            "right" => RtfFrameHorizontalPosition.Right,
            "inside" => RtfFrameHorizontalPosition.Inside,
            "outside" => RtfFrameHorizontalPosition.Outside,
            _ => null
        };
        if (destination.HorizontalPosition == null && ParseInt(Value("x", "xAlign")) is int x) {
            destination.HorizontalPosition = x < 0 ? RtfFrameHorizontalPosition.NegativeAbsolute : RtfFrameHorizontalPosition.Absolute;
            destination.HorizontalPositionTwips = Math.Abs(Math.Max(-int.MaxValue, x));
        }
        destination.VerticalPosition = Value("yAlign", "y") switch {
            "inline" => RtfFrameVerticalPosition.Inline,
            "top" => RtfFrameVerticalPosition.Top,
            "center" => RtfFrameVerticalPosition.Center,
            "bottom" => RtfFrameVerticalPosition.Bottom,
            "inside" => RtfFrameVerticalPosition.Inside,
            "outside" => RtfFrameVerticalPosition.Outside,
            _ => null
        };
        if (destination.VerticalPosition == null && ParseInt(Value("y", "yAlign")) is int y) {
            destination.VerticalPosition = y < 0 ? RtfFrameVerticalPosition.NegativeAbsolute : RtfFrameVerticalPosition.Absolute;
            destination.VerticalPositionTwips = Math.Abs(Math.Max(-int.MaxValue, y));
        }
        destination.TextWrapDistanceHorizontalTwips = Twips("hSpace");
        destination.TextWrapDistanceVerticalTwips = Twips("vSpace");
        destination.NoWrap = Value("wrap") == "notBeside";
        destination.OverlayText = Value("wrap") == "none";
        destination.AnchorLocked = WordXml.ParseOnOff(Value("anchorLock")) == true;
        if (Value("dropCap") is "drop" or "margin") {
            destination.DropCapKind = Value("dropCap") == "margin" ? RtfDropCapKind.Margin : RtfDropCapKind.InText;
            destination.DropCapLines = Twips("lines") ?? 1;
        }

        // An alignment and a distance place the same axis, so the nearer one replaces both.
        string? Value(string name, string? replacedBy = null) {
            foreach (OfficeXmlNode frame in frames) {
                if (frame.WAttr(name) is { } value) return value;
                if (replacedBy != null && frame.WAttr(replacedBy) != null) return null;
            }
            return null;
        }

        int? Twips(string name) => ParseInt(Value(name)) is int value && value > 0 ? value : null;
    }

    /// <summary>
    /// Writes the frame of a paragraph or style. Wrapping settings without a place do not make one. Where the frame replaces one
    /// of a style, its defaults are written out, since Word takes each setting that is left out from the style.
    /// </summary>
    private static void WriteParagraphFrame(OfficeXmlNode properties, RtfParagraphFrame source, RtfParagraphFrame? replaced) {
        bool? noOverlap = source.NoOverlap ?? (replaced?.NoOverlap == true ? false : null);
        if (noOverlap.HasValue) SetParagraphToggle(properties, "suppressOverlap", noOverlap);
        bool leavesFrame = !source.IsPlaced && replaced is { IsPlaced: true };
        if (!source.IsPlaced && !leavesFrame && source.VerticalPosition != RtfFrameVerticalPosition.Inline) return;
        OfficeXmlNode frame = WordXmlEdits.ReplaceChild(properties, "framePr", WPPrView.Order);
        bool dropCap = source.DropCapKind.HasValue || source.DropCapLines > 0;
        if (dropCap) {
            Set("dropCap", source.DropCapKind == RtfDropCapKind.Margin ? "margin" : "drop");
            Set("lines", FormatInt(Math.Max(1, Math.Min(10, source.DropCapLines ?? 1))));
        }
        if (source.WidthTwips > 0) Set("w", FormatInt(Clamp(source.WidthTwips.Value)));
        if (source.HeightTwips is int height && height != 0) {
            Set("h", FormatInt(Math.Abs(Clamp(height))));
            Set("hRule", height < 0 ? "exact" : "atLeast");
        }
        Set("hSpace", FormatInt(Distance(source.TextWrapDistanceHorizontalTwips ?? source.TextWrapDistanceTwips)));
        Set("vSpace", FormatInt(Distance(source.TextWrapDistanceVerticalTwips ?? source.TextWrapDistanceTwips)));
        Set("wrap", source.OverlayText ? "none" : source.NoWrap ? "notBeside" : "around");
        Set("vAnchor", source.VerticalAnchor switch {
            RtfFrameVerticalAnchor.Paragraph => "text",
            RtfFrameVerticalAnchor.Page => "page",
            null when dropCap => "text",
            _ => "margin"
        });
        Set("hAnchor", source.HorizontalAnchor switch {
            RtfFrameHorizontalAnchor.Margin => "margin",
            RtfFrameHorizontalAnchor.Page => "page",
            _ => "text"
        });
        if (source.HorizontalPosition is { } horizontal && source.HorizontalDistancePoints == null) Set("xAlign", horizontal.ToString().ToLowerInvariant());
        else if (source.HorizontalPositionTwips is int x) Set("x", FormatInt(Clamp(source.HorizontalPosition == RtfFrameHorizontalPosition.NegativeAbsolute ? -x : x)));
        if (leavesFrame) Set("yAlign", "inline");
        else if (source.VerticalPosition is { } vertical && source.VerticalDistancePoints == null) Set("yAlign", vertical.ToString().ToLowerInvariant());
        else if (source.VerticalPositionTwips is int y) Set("y", FormatInt(Clamp(source.VerticalPosition == RtfFrameVerticalPosition.NegativeAbsolute ? -y : y)));
        if (source.AnchorLocked) Set("anchorLock", "1");
        if (replaced is { IsPlaced: true }) {
            foreach (string name in new[] { "w", "h", "hSpace", "vSpace", "anchorLock" }) SetDefault(name, "0");
            SetDefault("dropCap", "none");
            SetDefault("hRule", "auto");
            if (frame.WAttr("xAlign") == null) SetDefault("x", "0");
            if (frame.WAttr("yAlign") == null) SetDefault("y", "0");
        }

        void SetDefault(string name, string value) {
            if (frame.WAttr(name) == null) Set(name, value);
        }

        void Set(string name, string? value) => frame.SetAttribute(WordXml.W, name, value);
        // Word accepts positions and sizes up to 22 inches.
        static int Clamp(int twips) => Math.Max(-31680, Math.Min(31680, twips));
        static int? Distance(int? twips) => twips > 0 ? Clamp(twips.Value) : null;
    }
}
