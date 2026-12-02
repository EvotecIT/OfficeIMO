using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>
/// Applies format-specific normalization before an alternative-format fragment is embedded.
/// </summary>
internal static class EmbeddedFragmentContentNormalizer {
    internal static string Normalize(
        WordDocument document,
        WordPartView mainPart,
        string content,
        WordAlternativeFormatImportPartType partType) {
        return partType switch {
            WordAlternativeFormatImportPartType.Html => HtmlEmbeddedDocumentNormalizer.Normalize(content),
            WordAlternativeFormatImportPartType.Rtf => RtfListSemanticsNormalizer.Normalize(content, document, mainPart),
            _ => content
        };
    }
}
