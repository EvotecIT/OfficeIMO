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
        if (limit <= start || !PdfExternalTextShaper.ContainsRightToLeftCharacter(glyphs[limit - 1].UnicodeText)) return false;
        for (int index = start + 1; index < limit; index++)
            if (glyphs[index].LogicalClusterStart > glyphs[index - 1].LogicalClusterStart) return false;
        return limit - start == 1 || glyphs[limit - 1].LogicalClusterStart < glyphs[start].LogicalClusterStart;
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
