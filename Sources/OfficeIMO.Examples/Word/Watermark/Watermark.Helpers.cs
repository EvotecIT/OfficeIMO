using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Watermark {
        private static WordHeader GetRequiredHeader(WordSection section) {
            return GetRequiredHeader(section, WordHeaderFooterType.Default);
        }

        private static WordHeader GetRequiredHeader(WordSection section, WordHeaderFooterType type) {
            ArgumentNullException.ThrowIfNull(section);

            return section.PageSetup.GetHeader(type)
                ?? throw new InvalidOperationException($"The {type} header is not available.");
        }
    }
}
