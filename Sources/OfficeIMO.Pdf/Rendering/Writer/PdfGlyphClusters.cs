using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Shared source-ownership boundaries for glyph emission and text distribution.</summary>
internal static class PdfGlyphClusters {
    /// <summary>Finds the end of one shaped source cluster, including overlapping GSUB source ownership.</summary>
    internal static int End(IReadOnlyList<PdfGlyphInfo> glyphs, int start, int limit) {
        int index = start;
        int logicalEnd = glyphs[index].LogicalClusterStart;
        do {
            PdfGlyphInfo glyph = glyphs[index++];
            // Multiple substitution followed by a ligature can leave different starts
            // whose source ranges overlap. Keep that entire ownership range together.
            logicalEnd = Math.Max(logicalEnd, Math.Max(glyph.LogicalClusterStart + 1,
                glyph.TextIndex + glyph.UnicodeText.Length));
        } while (index < limit && glyphs[index].LogicalClusterStart < logicalEnd);
        return index;
    }

    /// <summary>Whether the glyphs show right-to-left text, so every later cluster holds earlier source text.</summary>
    internal static bool ReadRightToLeft(IReadOnlyList<PdfGlyphInfo> glyphs, int start, int limit) {
        bool letters = false;
        for (int index = start; index < limit; index++) {
            if (index > start && glyphs[index].LogicalClusterStart > glyphs[index - 1].LogicalClusterStart) return false;
            letters |= PdfExternalTextShaper.ContainsRightToLeftCharacter(glyphs[index].UnicodeText);
        }
        return letters;
    }

    /// <summary>
    /// Whether the glyphs show right-to-left letters in the order such text is painted in, or numbers and punctuation of
    /// a line that has such letters. An override can paint the letters in another order, and a number between letters of
    /// both directions can belong to either; only a replacement text explains those.
    /// </summary>
    internal static bool ShowsRightToLeftText(IReadOnlyList<PdfGlyphInfo> glyphs, bool lineHasRightToLeftLetters) {
        bool rightToLeft = false, letters = false, digits = false;
        int previous = -1;
        for (int index = 0; index < glyphs.Count; index++) {
            PdfGlyphInfo glyph = glyphs[index];
            if (!PdfExternalTextShaper.ContainsRightToLeftCharacter(glyph.UnicodeText)) {
                letters |= glyph.UnicodeText.Length > 0 && char.IsLetter(glyph.UnicodeText, 0);
                digits |= glyph.UnicodeText.Any(char.IsDigit);
                previous = -1;
                continue;
            }
            if (previous >= 0 && glyph.LogicalClusterStart > previous) return false;
            previous = glyph.LogicalClusterStart;
            rightToLeft = true;
        }
        return rightToLeft ? !(letters && digits) : lineHasRightToLeftLetters && !letters;
    }

    /// <summary>Finds the end of the glyphs that go on in the direction the first one reads.</summary>
    internal static int EndOfDirection(IReadOnlyList<PdfGlyphInfo> glyphs, int start) {
        int index = start, sign = 0;
        while (++index < glyphs.Count) {
            int step = Math.Sign(glyphs[index].LogicalClusterStart - glyphs[index - 1].LogicalClusterStart);
            if (step == 0 || step == sign) continue;
            if (sign != 0) break;
            sign = step;
        }
        if (index == glyphs.Count) return index;
        // The cluster where the order turns belongs with the letters of its own direction.
        int turn = index - 1;
        bool rightToLeft = PdfExternalTextShaper.ContainsRightToLeftCharacter(glyphs[turn].UnicodeText);
        while (turn > start && glyphs[turn - 1].LogicalClusterStart == glyphs[turn].LogicalClusterStart)
            rightToLeft |= PdfExternalTextShaper.ContainsRightToLeftCharacter(glyphs[--turn].UnicodeText);
        return turn > start && rightToLeft != sign < 0 ? turn : index;
    }

    /// <summary>Finds the end of one source cluster among glyphs for which <see cref="ReadRightToLeft"/> holds.</summary>
    internal static int EndRightToLeft(IReadOnlyList<PdfGlyphInfo> glyphs, int start, int limit) {
        int index = start + 1;
        // A glyph whose source text reaches into the cluster before it belongs to that cluster.
        while (index < limit && Math.Max(glyphs[index].LogicalClusterStart + 1, glyphs[index].TextIndex + glyphs[index].UnicodeText.Length)
            > glyphs[index - 1].LogicalClusterStart) index++;
        return index;
    }

    // Readers turn the letters of a replacement text around with the line, which would swap this pair. Unicode has one
    // character for it, and readers expand that into the two letters in reading order.
    internal static string JoinLamAlef(string text) => text switch {
        "\u0644\u0622" => "\uFEF5",
        "\u0644\u0623" => "\uFEF7",
        "\u0644\u0625" => "\uFEF9",
        "\u0644\u0627" => "\uFEFB",
        _ => text
    };

    /// <summary>The replacement text of one right-to-left cluster: plain letters, with the two of a joined lam-alef as one character.</summary>
    internal static string GetReplacementText(string text) => JoinLamAlef(OfficeArabicTextShaper.ToLogicalText(text));

    /// <summary>The letters of a replacement text that is only the joined pair, isolated or at the end of a word.</summary>
    internal static string SplitLamAlef(string text) => text switch {
        "\uFEF5" or "\uFEF6" => "\u0644\u0622",
        "\uFEF7" or "\uFEF8" => "\u0644\u0623",
        "\uFEF9" or "\uFEFA" => "\u0644\u0625",
        "\uFEFB" or "\uFEFC" => "\u0644\u0627",
        _ => text
    };

    /// <summary>
    /// Reports the source text of every cluster that contains glyphs without text of their own, such as the
    /// second and later glyphs of a conjunct or a reordered mark. Each such glyph receives the whole cluster's
    /// logical text so its ToUnicode entry is never empty; the writer keeps those clusters inside ActualText.
    /// </summary>
    internal static void ReportClusterText(IReadOnlyList<PdfGlyphInfo> glyphs, Action<int, string> record) {
        Dictionary<int, List<int>>? clusters = null;
        for (int index = 0; index < glyphs.Count; index++) {
            if (glyphs[index].GlyphId <= 0 || glyphs[index].UnicodeText.Length != 0) continue;
            clusters ??= new Dictionary<int, List<int>>();
            int clusterStart = glyphs[index].LogicalClusterStart;
            if (!clusters.ContainsKey(clusterStart)) clusters[clusterStart] = new List<int>();
        }
        if (clusters != null) ReportClusters(glyphs, clusters, record);
    }

    // Kept apart so the common run without such clusters allocates no ordering closure.
    private static void ReportClusters(IReadOnlyList<PdfGlyphInfo> glyphs, Dictionary<int, List<int>> clusters, Action<int, string> record) {
        for (int index = 0; index < glyphs.Count; index++) {
            if (clusters.TryGetValue(glyphs[index].LogicalClusterStart, out List<int>? members)) members.Add(index);
        }
        foreach (List<int> members in clusters.Values) {
            // Glyphs are in paint order; the cluster text is the source (logical) order.
            var text = new System.Text.StringBuilder();
            foreach (int member in members.OrderBy(member => glyphs[member].TextIndex).ThenBy(member => member)) text.Append(glyphs[member].UnicodeText);
            if (text.Length == 0) continue;
            string clusterText = text.ToString();
            foreach (int member in members) {
                if (glyphs[member].GlyphId > 0 && glyphs[member].UnicodeText.Length == 0) record(glyphs[member].GlyphId, clusterText);
            }
        }
    }
}
