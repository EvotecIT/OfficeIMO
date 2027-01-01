namespace OfficeIMO.Pdf;

public sealed partial class PdfTextRun {
    /// <summary>
    /// Opaque marker whose laid-out rectangles each page records in unscaled page coordinates,
    /// so a host can connect page decorations, such as comment balloons, to the text. The comma-separated parts of its
    /// list, such as <c>r;c=1,2^</c>, belong to the whole run, or only to the start of the run when they end with <c>^</c> and to its end when they end with <c>!</c>.
    /// </summary>
    internal string? LayoutAnchor {
        get => _rare?.LayoutAnchor;
        private set { if (_rare != null || value != null) EditRare().LayoutAnchor = value; }
    }

    /// <summary>Starts a part of an anchor list whose number the page keeps, so running content can tell what stands on a page.</summary>
    internal const string PageMarkPrefix = "\u0002";

    /// <summary>The numbers of the page marks in an anchor.</summary>
    internal static IEnumerable<int> ReadPageMarks(string anchor) {
        if (!anchor.Contains(PageMarkPrefix)) yield break;
        foreach (string part in anchor.Substring(anchor.LastIndexOf('=') + 1).Split(','))
            if (part.StartsWith(PageMarkPrefix, StringComparison.Ordinal) &&
                int.TryParse(part.Substring(PageMarkPrefix.Length).TrimEnd('^', '!'), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int mark))
                yield return mark;
    }

    /// <summary>Returns a copy of this run that records its laid-out rectangles under <paramref name="anchor"/>.</summary>
    internal PdfTextRun WithLayoutAnchor(string? anchor) {
        if (string.Equals(LayoutAnchor, anchor, StringComparison.Ordinal)) return this;
        var copy = (PdfTextRun)MemberwiseClone();
        copy.LayoutAnchor = anchor;
        return copy;
    }

    internal static bool HasLayoutAnchorEdges(string? anchor) => anchor != null && (anchor.Contains('^') || anchor.Contains('!'));

    /// <summary>Leaves out the parts of an anchor that belong to the start or the end of a run a piece of it does not hold.</summary>
    internal static string? KeepLayoutAnchorEdges(string? anchor, bool start, bool end) {
        if (!HasLayoutAnchorEdges(anchor) || start && end) return anchor;
        // The first part carries the prefix of the list.
        int list = anchor!.LastIndexOf('=') + 1;
        string kept = string.Join(",", anchor.Substring(list).Split(',')
            .Where(part => (start || !part.Contains('^')) && (end || !part.Contains('!'))));
        string prefix = anchor.Substring(0, list);
        if (kept.Length > 0) return prefix + kept;
        // An empty list goes with its prefix.
        int before = anchor.LastIndexOf(';');
        return before > 0 ? anchor.Substring(0, before) : null;
    }

    /// <summary>The anchor of two pieces of one run that become a run again.</summary>
    internal static string? JoinLayoutAnchorEdges(string? first, string? second) {
        if (string.Equals(first, second, StringComparison.Ordinal)) return first;
        if (first == null || second == null) return first ?? second;
        int list = first.LastIndexOf('=') + 1;
        if (list == 0) return second;
        string prefix = first.Substring(0, list);
        return prefix + string.Join(",", first.Substring(list).Split(',')
            .Concat(!second.Contains('=') ? Array.Empty<string>() : second.Substring(second.LastIndexOf('=') + 1).Split(',')).Distinct());
    }

    /// <summary>Returns a copy drawn at <paramref name="factor"/> times its font size, for text shown at a reduced zoom.</summary>
    internal PdfTextRun WithScaledFontSize(double factor, global::OfficeIMO.OfficeLength fallbackFontSize) {
        var copy = (PdfTextRun)MemberwiseClone();
        copy.FontSize = global::OfficeIMO.OfficeLength.Points((FontSize ?? fallbackFontSize).ToPoints() * factor);
        copy.CharacterSpacing = global::OfficeIMO.OfficeLength.Points(CharacterSpacing.ToPoints() * factor);
        copy.BaselineShift = BaselineShift * factor;
        copy.ScriptLineBox = new PdfScriptLineBox(ScriptLineBox.FontSize * factor, ScriptLineBox.Rise * factor) {
            EffectAbove = ScriptLineBox.EffectAbove * factor, EffectBelow = ScriptLineBox.EffectBelow * factor,
            LineAbove = ScriptLineBox.LineAbove * factor, LineBelow = ScriptLineBox.LineBelow * factor,
            OmitsEastAsianLeading = ScriptLineBox.OmitsEastAsianLeading
        };
        return copy;
    }
}
