using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private sealed partial class NativeNoteNumbering {
        // In document order, without the notes that show a mark of their own.
        private readonly List<(WordSection Section, NativeNoteKey Key, int Token)> numberedFootnotes = new();
        private readonly Dictionary<int, PdfCore.PdfPageNumberText> pageNumbers = new();
        private readonly HashSet<int> customMarkTokens = new();
        private bool? restartsOnPages;

        /// <summary>The number of a footnote that the layout keeps current, or null where the numbers of the document don't depend on its pages.</summary>
        internal PdfCore.PdfPageNumberText? GetPageNumber(int token) {
            if (!(restartsOnPages ??= RestartsOnPages()) || customMarkTokens.Contains(token)) return null;
            if (!pageNumbers.TryGetValue(token, out PdfCore.PdfPageNumberText? number)) {
                // A label that is blank for a start at 0 can get a number on its page.
                string label = GetLabel(token);
                pageNumbers.Add(token, number = new PdfCore.PdfPageNumberText(label.Length == 0 ? "1" : label));
            }
            return number;
        }

        private bool RestartsOnPages() {
            var formats = new WordNoteLabels(document);
            foreach (WordSection section in document.Sections) {
                formats.BeginSection(section);
                if (formats.RestartsFootnotesOnPage) return true;
            }
            return false;
        }

        /// <summary>Lets the layout renumber the footnotes once it knows the pages of their references.</summary>
        internal void FollowPages(PdfCore.PdfDocument pdf) {
            if (pageNumbers.Count == 0) return;
            pdf.UpdateFootnoteNumbers = (pages, keep) => Renumber(key =>
                pageFootnotes.TryGetValue(key, out NativePageFootnoteSource? source) && pages.TryGetValue(source.Definition, out int page) ? page : null, keep);
            // Numbers about as wide as the final ones save a pass.
            int index = 0;
            Renumber(key => pageFootnotes.ContainsKey(key) ? index++ / 3 : null, keep: false);
        }

        private bool Renumber(Func<NativeNoteKey, int?> getPage, bool keep) {
            bool modern = UsesModernNativeWordLayout(document), unchanged = true;
            var current = new WordNoteLabels(document) { StartsPagesAtOne = modern };
            WordSection? section = null;
            int? lastPage = null;
            bool unplaced = false;
            foreach (var note in numberedFootnotes) {
                bool startsSection = !ReferenceEquals(note.Section, section);
                if (startsSection) current.BeginSection(section = note.Section);
                int? page = getPage(note.Key);
                // Before Word 2013 layout, a section that starts within a page starts its numbers again.
                // The page where a section without page notes ends is not known, so a section that goes on below it goes on counting, unless it starts a page itself.
                bool continues = modern && unplaced && startsSection && section!.SectionNode.WChild("type").WAttr("val") == "continuous" &&
                    !(section.Elements.FirstOrDefault() is WordParagraph first && HasNativePageBreakBefore(first));
                if (page != null && !continues && (page != lastPage || startsSection && !modern)) current.StartFootnotePage();
                lastPage = page ?? lastPage;
                unplaced = page == null;
                string label = current.Next(endnote: false, chicagoLimit ?? int.MaxValue);
                if (pageNumbers.TryGetValue(note.Token, out PdfCore.PdfPageNumberText? number) && number.Change(label, keep)) unchanged = false;
            }
            return unchanged;
        }
    }
}
