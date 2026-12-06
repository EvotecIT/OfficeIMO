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
