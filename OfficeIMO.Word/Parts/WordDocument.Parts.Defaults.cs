using DocumentFormat.OpenXml.Packaging;

namespace OfficeIMO.Word {
    // The default parts and style elements of a new document, written from the markup in Parts/Defaults.
    public partial class WordDocument {
        internal static void GenerateThemePart1Content(ThemePart themePart1) =>
            WordEmbeddedMarkup.FeedDefaultPart(themePart1, "theme.xml");

        internal static void GenerateFootNotesPart1Content(FootnotesPart footnotesPart1) =>
            WordEmbeddedMarkup.FeedDefaultPart(footnotesPart1, "footnotes.xml");

        internal static void GenerateEndNotesPart1Content(EndnotesPart endnotesPart1) =>
            WordEmbeddedMarkup.FeedDefaultPart(endnotesPart1, "endnotes.xml");

    }
}
