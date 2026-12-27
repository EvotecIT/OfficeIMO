using OfficeIMO.OpenDocument;
using OfficeIMO.Word;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static int CopyRepeatedHeaderFooter(OdtHeaderFooter source, WordHeaderFooter target, OdtImportContext context) {
        // This writes a source story to another page slot or section; it is not another source item.
        var duplicate = new OdtImportContext(context.Document, context.Target, context.Styles, context.WordStyles, context.Options, context.TextCaseCulture,
            new OdfConversionReport("ODT", "DOCX"), new NoteMappingStats { Images = context.Notes.Images }) { ForRendering = context.ForRendering, TextWidth = context.TextWidth };
        CopyBlocks(source.Element, OdtWordTarget.For(target), duplicate);
        context.HandledFieldElements.UnionWith(duplicate.HandledFieldElements);
        return context.Options.IncludeImages && context.Notes.Images.Exhausted
            ? Math.Max(0, EnumerateStoryParagraphs(context.Document, source.Element).Sum(paragraph => paragraph.Images.Count)
                - duplicate.Images - duplicate.ReplacedImages) : 0;
    }
}
