namespace OfficeIMO.Pdf;

/// <summary>Lists the content streams a page's /Contents names.</summary>
internal static class PdfPageContentReferences {
    /// <summary>
    /// Returns the stream references in painting order, a repeated stream each time. An array that contains itself is
    /// entered once.
    /// </summary>
    internal static List<PdfReference> Enumerate(Dictionary<int, PdfIndirectObject> objects, PdfObject contents) {
        var references = new List<PdfReference>();
        var enteredArrays = new HashSet<PdfArray>();
        var pending = new Stack<PdfObject>();
        pending.Push(contents);
        while (pending.Count > 0) {
            PdfObject value = pending.Pop();
            var array = value as PdfArray;
            if (value is PdfReference reference) {
                array = PdfObjectLookup.TryGet(objects, reference, out PdfIndirectObject? indirect) ? indirect.Value as PdfArray : null;
                if (array is null) references.Add(reference);
            }
            if (array is null || !enteredArrays.Add(array)) continue;
            for (int index = array.Items.Count - 1; index >= 0; index--) pending.Push(array.Items[index]);
        }
        return references;
    }
}
