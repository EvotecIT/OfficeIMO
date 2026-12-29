namespace OfficeIMO.Pdf;

internal static partial class PdfTaggedPageOrganizer {
    // Well below the tokens a reader accepts in one object, also with UntrustedDefaults. Smaller trees stay in one node.
    private const int MaximumTreeNodeItems = 8_192;

    /// <summary>
    /// Divides the rebuilt parent and ID trees of a long document into nodes, so that none becomes too large to read back.
    /// Returns the numbers of the objects it adds.
    /// </summary>
    private static List<int> SplitStructureTrees(Dictionary<int, PdfIndirectObject> objects, PdfDictionary root, CancellationToken token) {
        var added = new List<int>();
        Split("ParentTree", "Nums");
        Split("IDTree", "Names");
        return added;

        void Split(string treeName, string entriesName) {
            if (root.Get<PdfDictionary>(treeName) is not { } tree || tree.Get<PdfArray>(entriesName) is not { } entries) return;
            long total = 0;
            for (int index = 1; index < entries.Items.Count; index += 2) total += CountItems(entries.Items[index]);
            if (total <= MaximumTreeNodeItems) return;
            int number = objects.Keys.Max();
            var kids = new PdfArray(); var node = new PdfArray(); long nodeItems = 0;
            for (int index = 0; index < entries.Items.Count; index += 2) {
                token.ThrowIfCancellationRequested();
                long items = CountItems(entries.Items[index + 1]);
                if (node.Items.Count > 0 && nodeItems + items > MaximumTreeNodeItems) AddNode();
                node.Items.Add(entries.Items[index]); node.Items.Add(entries.Items[index + 1]);
                nodeItems += items;
            }
            AddNode();
            var replacement = new PdfDictionary(); replacement.Items["Kids"] = kids; root.Items[treeName] = replacement;

            void AddNode() {
                var limits = new PdfArray(); limits.Items.Add(node.Items[0]); limits.Items.Add(node.Items[node.Items.Count - 2]);
                var dictionary = new PdfDictionary(); dictionary.Items[entriesName] = node; dictionary.Items["Limits"] = limits;
                number = checked(number + 1);
                objects.Add(number, new PdfIndirectObject(number, 0, dictionary));
                kids.Items.Add(new PdfReference(number, 0)); added.Add(number);
                node = new PdfArray(); nodeItems = 0;
            }
        }

        static long CountItems(PdfObject value) => value is PdfArray array ? array.Items.Count + 1L : 1L;
    }
}
