using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        // Fonts the document carries in its font table stand in for families the machine does not have, so they are
        // registered under their declared names before substitutions are looked up. An installed family wins: documents
        // often embed a common font with only some faces (Arial regular alone), and the installed family keeps its real
        // bold and italic. A family that is already registered (by the caller, for example) keeps its registration.
        // Those checks run on the declared name before any face is read, so skipped families use none of the extraction
        // budget, and registration stops at the first family the named-font registry has no room for. The extractor
        // yields one array per font part, so families that share a part reuse its validation, rejected ones included.
        private static void RegisterNativeDocumentEmbeddedFonts(WordDocument document, PdfCore.PdfCreateOptions pdfOptions, NativeFontMap nativeFontMap) {
            var faces = new PdfCore.PdfEmbeddedFontFamily.ReadableFaceCache();
            foreach (WordEmbeddedFontFamily embedded in document.EmbeddedFontFamilies(name =>
                         !pdfOptions.HasNamedFontFamily(name) && !PdfCore.PdfEmbeddedFontFamily.TryFromSystem(name, out _))) {
                // Faces the PDF engine cannot read are left out; a family with none stays on the substitution path.
                if (!PdfCore.PdfEmbeddedFontFamily.TryFromReadableFaces(embedded.FamilyName, embedded.Regular,
                        embedded.Bold, embedded.Italic, embedded.BoldItalic, out PdfCore.PdfEmbeddedFontFamily? family, faces)) continue;
                if (!pdfOptions.TryRegisterNamedFontFamily(family!)) return;
                if (embedded.CharacterSet != null) nativeFontMap.AddEmbeddedFont(embedded.FamilyName, embedded.CharacterSet.ToUpperInvariant() is "80" or "81" or "82" or "86" or "88");
            }
        }
    }
}
