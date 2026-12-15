using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Watermark {
        private static WordHeader GetRequiredHeader(WordSection section) {
            return GetRequiredHeader(section, OfficeHeaderFooterKind.Default);
        }

        private static WordHeader GetRequiredHeader(WordSection section, OfficeHeaderFooterKind type) {
            ArgumentNullException.ThrowIfNull(section);

            return section.PageSetup.GetHeader(type)
                ?? throw new InvalidOperationException($"The {type} header is not available.");
        }
    }
}
