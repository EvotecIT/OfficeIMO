namespace OfficeIMO.Pdf;

/// <summary>Lists the content streams a page's /Contents names.</summary>
internal static class PdfPageContentReferences {
    private const int MaximumEntries = 1_000_000;

    /// <summary>
    /// Returns the stream references in painting order, repeated streams and arrays each time. An array inside itself
    /// is skipped. Shared nested arrays can multiply without end, so too many entries are refused.
    /// </summary>
    internal static List<PdfReference> Enumerate(Dictionary<int, PdfIndirectObject> objects, PdfObject contents) {
        var references = new List<PdfReference>();
        var openArrays = new HashSet<PdfArray>();
        var pending = new Stack<(PdfObject Value, bool Leave)>();
        pending.Push((contents, false));
        long entries = 0L;
        while (pending.Count > 0) {
            (PdfObject value, bool leave) = pending.Pop();
            var array = value as PdfArray;
            if (leave) {
                openArrays.Remove(array!);
                continue;
            }
            if (value is PdfReference reference) {
                array = PdfObjectLookup.TryGet(objects, reference, out PdfIndirectObject? indirect) ? indirect.Value as PdfArray : null;
                if (array is null) references.Add(reference);
            }
            if (array is null || !openArrays.Add(array)) continue;
            entries += array.Items.Count;
            if (entries > MaximumEntries) throw PdfReadLimit.Exceeded("PageContentReferences", MaximumEntries, entries);
            pending.Push((array, true));
            for (int index = array.Items.Count - 1; index >= 0; index--) pending.Push((array.Items[index], false));
        }
        return references;
    }
}
