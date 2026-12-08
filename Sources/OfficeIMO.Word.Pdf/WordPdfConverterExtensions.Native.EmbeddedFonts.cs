using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        // Fonts the document carries in its font table stand in for families the machine does not have, so they are
        // registered under their declared names before substitutions are looked up. An installed family wins: documents
        // often embed a common font with only some faces (Arial regular alone), and the installed family keeps its real
        // bold and italic. A family that is already registered (by the caller, for example) keeps its registration.
        private static void RegisterNativeDocumentEmbeddedFonts(WordDocument document, PdfCore.PdfCreateOptions pdfOptions) {
            foreach (WordEmbeddedFontFamily embedded in document.EmbeddedFontFamilies()) {
                if (pdfOptions.HasNamedFontFamily(embedded.FamilyName)) continue;
                if (PdfCore.PdfEmbeddedFontFamily.TryFromSystem(embedded.FamilyName, out _)) continue;
                // Faces the PDF engine cannot read are left out; a family with none stays on the substitution path.
                if (!PdfCore.PdfEmbeddedFontFamily.TryFromReadableFaces(embedded.FamilyName, embedded.Regular,
                        embedded.Bold, embedded.Italic, embedded.BoldItalic, out PdfCore.PdfEmbeddedFontFamily? family)) continue;
                if (!pdfOptions.TryRegisterNamedFontFamily(family!)) return;
            }
        }
    }
}
