using System.Text.RegularExpressions;

namespace OfficeIMO.Markdown;

public static partial class MarkdownInputNormalizer {
    private static readonly Regex LeadingWhitespaceInsideStrongOpenRegex = new(
        @"(?:(?<=^)|(?<=[\s(\[{>]))\*\*[ \t]+(?=[^\s*\r\n])",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private static readonly Regex CompactSignalFlowLabelSpacingRegex = new(
        @"->\s*(?:\*\*[^*\r\n]{1,120}:\*\*(?=\S)|[\p{L}][^:\r\n]{0,120}:(?=[^\s/\\]))",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);

    // Repairs that look at how a line or a bold run ends would change again once the rest of it arrives, so text that is
    // still arriving only gets them when it already contains a mistake that nothing else can fix.
    private static string NormalizePartialProse(string value, MarkdownInputNormalizationOptions options) {
        if (options.NormalizeZeroWidthSpacingArtifacts) {
            value = ZeroWidthWhitespaceRegex.Replace(value, string.Empty);
        }

        if (RequiresFullRepair(value, options)) {
            return NormalizeProse(value, options);
        }

        if (options.NormalizeHostLabelBulletArtifacts) {
            value = NormalizeHostLabelBulletArtifacts(value);
        }

        return options.NormalizeLooseStrongDelimiters
            ? LeadingWhitespaceInsideStrongOpenRegex.Replace(value, "**")
            : value;
    }

    private static bool RequiresFullRepair(string text, MarkdownInputNormalizationOptions options) =>
        (options.NormalizeLooseStrongDelimiters && text.IndexOf("****", StringComparison.Ordinal) >= 0)
        || (options.NormalizeTightArrowStrongBoundaries && text.IndexOf("->**", StringComparison.Ordinal) >= 0)
        || (options.NormalizeSignalFlowLabelSpacing
            && text.IndexOf("->", StringComparison.Ordinal) >= 0
            && CompactSignalFlowLabelSpacingRegex.IsMatch(text));
}
