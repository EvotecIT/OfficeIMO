namespace OfficeIMO.Drawing;

/// <summary>The forms of a box and a phantom, which every reader, writer and the renderer look up here.</summary>
internal static class OfficeMathForms {
    // Diagonal strikes without a frame, with their TeX command.
    private static readonly (OfficeMathLayoutHint Hint, string Command, bool Rising, bool Falling)[] Strikes = {
        (OfficeMathLayoutHint.RisingStrike, "cancel", true, false), (OfficeMathLayoutHint.FallingStrike, "bcancel", false, true),
        (OfficeMathLayoutHint.CrossedStrikes, "xcancel", true, true)
    };

    // What a phantom shows, and the sizes it takes away from its content.
    private static readonly (OfficeMathLayoutHint Hint, string Command, OfficeMathPhantomForm Form)[] Phantoms = {
        (OfficeMathLayoutHint.None, "phantom", new OfficeMathPhantomForm(false, false, false, false)),
        (OfficeMathLayoutHint.HorizontalPhantom, "hphantom", new OfficeMathPhantomForm(false, false, true, true)),
        (OfficeMathLayoutHint.VerticalPhantom, "vphantom", new OfficeMathPhantomForm(false, true, false, false)),
        (OfficeMathLayoutHint.Smash, "smash", new OfficeMathPhantomForm(true, false, true, true)),
        (OfficeMathLayoutHint.SmashTop, "smash[t]", new OfficeMathPhantomForm(true, false, true, false)),
        (OfficeMathLayoutHint.SmashBottom, "smash[b]", new OfficeMathPhantomForm(true, false, false, true))
    };

    /// <summary>The strikes of a box; none for a frame.</summary>
    internal static (bool Rising, bool Falling) BoxStrikes(OfficeMathLayoutHint hint) {
        var strike = Strikes.FirstOrDefault(entry => entry.Hint == hint);
        return (strike.Rising, strike.Falling);
    }

    /// <summary>The TeX command of a box or a phantom.</summary>
    internal static string LatexCommand(OfficeMathExpression expression) => expression.Kind == OfficeMathKind.Phantom
        ? Phantoms.First(entry => entry.Hint == PhantomHint(expression)).Command
        : Strikes.FirstOrDefault(entry => entry.Hint == expression.LayoutHint).Command ?? "boxed";

    /// <summary>The node of a TeX command without its backslash, or null for another command.</summary>
    internal static OfficeMathExpression? FromLatexCommand(string command, Func<OfficeMathExpression> content) {
        foreach (var strike in Strikes) if (strike.Command == command) return Box(content(), false, strike.Rising, strike.Falling);
        foreach (var phantom in Phantoms) if (phantom.Command == command) return Phantom(content(), phantom.Form);
        return null;
    }

    /// <summary>Content in a frame, crossed out, or both, where the lines join the corners of the frame.</summary>
    internal static OfficeMathExpression Box(OfficeMathExpression content, bool frame, bool rising, bool falling) {
        if (frame) content = OfficeMath.Box(content);
        return rising || falling ? OfficeMath.Box(content).WithLayoutHint(Strikes.First(entry => entry.Rising == rising && entry.Falling == falling).Hint) : content;
    }

    internal static OfficeMathPhantomForm PhantomForm(OfficeMathExpression phantom) => Phantoms.First(entry => entry.Hint == PhantomHint(phantom)).Form;

    private static OfficeMathLayoutHint PhantomHint(OfficeMathExpression phantom) =>
        Phantoms.Any(entry => entry.Hint == phantom.LayoutHint) ? phantom.LayoutHint : OfficeMathLayoutHint.None;

    /// <summary>
    /// Content in one of these forms, or in two around each other when no single one has the flags. Taking sizes from a plain phantom gives
    /// the same node however a source writes it. Visible content always keeps its width.
    /// </summary>
    internal static OfficeMathExpression Phantom(OfficeMathExpression content, OfficeMathPhantomForm form) {
        if (!form.Visible) return Create(content, form) ?? Phantom(OfficeMath.Phantom(content), form with { Visible = true });
        bool plain = content.Kind == OfficeMathKind.Phantom && content.LayoutHint == OfficeMathLayoutHint.None;
        if (plain && Create(content.Children[0], form with { Visible = false }) is { } merged) return merged;
        if (!form.ZeroWidth) return Create(content, form) ?? content;
        return Phantom(plain ? content.WithLayoutHint(OfficeMathLayoutHint.VerticalPhantom) : content, form with { ZeroWidth = false });
    }

    private static OfficeMathExpression? Create(OfficeMathExpression content, OfficeMathPhantomForm form) {
        foreach (var entry in Phantoms) if (entry.Form == form) return OfficeMath.Phantom(content).WithLayoutHint(entry.Hint);
        return null;
    }

    /// <summary>Reads the lines of a MathML enclosure, or returns <see langword="false"/> when it has others than a box and diagonal strikes.</summary>
    internal static bool TryReadNotation(string? notation, out bool frame, out bool rising, out bool falling) {
        string[] lines = (notation ?? string.Empty).ToLowerInvariant().Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        (frame, rising, falling) = (lines.Contains("box"), lines.Contains("updiagonalstrike"), lines.Contains("downdiagonalstrike"));
        return lines.Length > 0 && lines.All(line => line is "box" or "updiagonalstrike" or "downdiagonalstrike");
    }

    /// <summary>Reads what a MathML <c>mpadded</c> takes away from its content. Other changes of its size or place are not supported.</summary>
    /// <param name="attribute">Reads an attribute of the element.</param>
    /// <param name="hidden">Whether the element holds nothing but a phantom, the only content that can lose its width.</param>
    /// <param name="unsupported">The first attribute that has no effect here, or null.</param>
    internal static OfficeMathPhantomForm ReadPadding(Func<string, string?> attribute, bool hidden, out string? unsupported) {
        unsupported = new[] { "width", "height", "depth", "lspace", "voffset" }.FirstOrDefault(name =>
            !string.IsNullOrWhiteSpace(attribute(name)) && (!IsZeroLength(attribute(name)) || name == "width" && !hidden && IsZeroSize(name)));
        return new OfficeMathPhantomForm(true, IsZeroSize("width"), IsZeroSize("height"), IsZeroSize("depth"));

        // A sign makes the value a change of the size, and a change by zero is none.
        bool IsZeroSize(string name) => IsZeroLength(attribute(name)) && attribute(name)!.Trim()[0] is not ('+' or '-');
    }

    /// <summary>Whether a MathML length is zero in whatever unit.</summary>
    internal static bool IsZeroLength(string? value) => value?.Trim() is { Length: > 0 } text &&
        text.TrimEnd("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ".ToCharArray()).TrimEnd('%') is var number &&
        OfficeCssNumber.TryParse(number, out double length) && length == 0D;
}

/// <summary>What a phantom shows, and which sizes of its content it doesn't take.</summary>
internal readonly record struct OfficeMathPhantomForm(bool Visible, bool ZeroWidth, bool ZeroAscent, bool ZeroDescent);
