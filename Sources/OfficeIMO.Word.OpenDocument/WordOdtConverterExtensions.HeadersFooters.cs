using OfficeIMO.OpenDocument;
using OfficeIMO.Word;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static IEnumerable<(OdtHeaderFooter? Story, OfficeHeaderFooterKind Kind, bool IsHeader)> EnumerateOdtHeaderFooterVariants(OdtPageLayout layout) {
        yield return (layout.HasHeader ? layout.Header : null, OfficeHeaderFooterKind.Default, true);
        yield return (layout.HasFooter ? layout.Footer : null, OfficeHeaderFooterKind.Default, false);
        yield return (layout.FirstHeader, OfficeHeaderFooterKind.First, true);
        yield return (layout.FirstFooter, OfficeHeaderFooterKind.First, false);
        yield return (layout.LeftHeader, OfficeHeaderFooterKind.Even, true);
        yield return (layout.LeftFooter, OfficeHeaderFooterKind.Even, false);
    }

    private static IEnumerable<OdtHeaderFooter> EnumerateOdtHeaderFooters(OdtPageLayout layout) {
        foreach ((OdtHeaderFooter? story, _, _) in EnumerateOdtHeaderFooterVariants(layout))
            if (story != null) yield return story;
    }

    private static OdtHeaderFooter? ResolveOdtHeaderFooterFallback(OdtPageLayout layout,
        OfficeHeaderFooterKind kind, bool isHeader) {
        bool alternateApplies = kind == OfficeHeaderFooterKind.First
            ? layout.FirstHeader != null || layout.FirstFooter != null
            : kind == OfficeHeaderFooterKind.Even && (layout.LeftHeader != null || layout.LeftFooter != null);
        if (!alternateApplies) return null;
        return isHeader ? (layout.HasHeader ? layout.Header : null) : (layout.HasFooter ? layout.Footer : null);
    }

    private static int CopyOdtHeaderFooterFallback(OdtHeaderFooter source, WordHeaderFooter target, OdtImportContext context) {
        // The fallback renders the same source story in another page slot; it is not another source item.
        var duplicate = new OdtImportContext(context.Document, context.Target, context.Styles, context.WordStyles, context.Options, context.TextCaseCulture,
            new OdfConversionReport("ODT", "DOCX"), new NoteMappingStats { Images = context.Notes.Images }) { ForRendering = context.ForRendering, TextWidth = context.TextWidth };
        CopyBlocks(source.Element, OdtWordTarget.For(target), duplicate);
        context.HandledFieldElements.UnionWith(duplicate.HandledFieldElements);
        return context.Options.IncludeImages && context.Notes.Images.Exhausted
            ? Math.Max(0, EnumerateStoryParagraphs(context.Document, source.Element).Sum(paragraph => paragraph.Images.Count)
                - duplicate.Images - duplicate.ReplacedImages) : 0;
    }
}
