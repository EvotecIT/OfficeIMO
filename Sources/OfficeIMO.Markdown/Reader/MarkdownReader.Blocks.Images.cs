using System.Globalization;
using System.Text;

namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    private readonly struct MarkdownImageSyntaxRanges(
        int? altStart,
        int? altLength,
        int? sourceStart,
        int? sourceLength,
        int? titleStart,
        int? titleLength,
        int? linkTargetStart,
        int? linkTargetLength,
        int? linkTitleStart,
        int? linkTitleLength,
        int? genericAttributeStart = null,
        int? genericAttributeLength = null) {
        public int? AltStart { get; } = altStart;
        public int? AltLength { get; } = altLength;
        public int? SourceStart { get; } = sourceStart;
        public int? SourceLength { get; } = sourceLength;
        public int? TitleStart { get; } = titleStart;
        public int? TitleLength { get; } = titleLength;
        public int? LinkTargetStart { get; } = linkTargetStart;
        public int? LinkTargetLength { get; } = linkTargetLength;
        public int? LinkTitleStart { get; } = linkTitleStart;
        public int? LinkTitleLength { get; } = linkTitleLength;
        public int? GenericAttributeStart { get; } = genericAttributeStart;
        public int? GenericAttributeLength { get; } = genericAttributeLength;
    }

    private static bool IsImageLine(string line) {
        ImageBlock image;
        string? sizeSpec;
        MarkdownImageSyntaxRanges ranges;
        return TryParseImage(line, out image, out sizeSpec, out ranges);
    }
    private static bool TryParseImage(string line, out ImageBlock image, out string? sizeSpec) =>
        TryParseImage(line, out image, out sizeSpec, out _);

    private static bool TryParseImage(string line, out ImageBlock image, out string? sizeSpec, out MarkdownImageSyntaxRanges ranges) {
        // Paragraph scanning probes every line. Default reader options register the built-in
        // extensions, so they are only created once the line can actually start an image.
        if (!StartsWithImageMarker(line)) {
            image = null!;
            sizeSpec = null;
            ranges = default;
            return false;
        }

        return TryParseImage(line, new MarkdownLoadOptions(), new MarkdownReaderState(), out image, out sizeSpec, out ranges);
    }

    private static bool StartsWithImageMarker(string? line) {
        if (string.IsNullOrEmpty(line)) {
            return false;
        }

        int index = 0;
        while (index < line!.Length && char.IsWhiteSpace(line[index])) {
            index++;
        }

        return index + 1 < line.Length && line[index] == '!' && line[index + 1] == '[';
    }

    private static bool TryParseImage(string line, MarkdownLoadOptions options, MarkdownReaderState state, out ImageBlock image, out string? sizeSpec) =>
        TryParseImage(line, options, state, out image, out sizeSpec, out _);

    private static bool TryParseImage(string line, MarkdownLoadOptions options, MarkdownReaderState state, out ImageBlock image, out string? sizeSpec, out MarkdownImageSyntaxRanges ranges) {
        image = null!;
        sizeSpec = null;
        ranges = default;
        if (string.IsNullOrEmpty(line)) return false;
        var t = line.Trim();
        if (!t.StartsWith("![", StringComparison.Ordinal)) return false;
        int altEnd = FindMatchingBracket(t, 1);
        if (altEnd < 2) return false;
        if (altEnd + 1 >= t.Length || t[altEnd + 1] != '(') return false;
        int parenClose = FindMatchingParen(t, altEnd + 1);
        if (parenClose <= altEnd + 2) return false;
        string alt = t.Substring(2, altEnd - 2);
        string inner = t.Substring(altEnd + 2, parenClose - (altEnd + 2));
        if (!TrySplitUrlAndOptionalTitle(inner, out var src, out var title, out int srcStart, out int srcLength, out int? titleStart, out int? titleLength)) {
            if (!TryParseTrimmedLiteralDestination(inner, out src, out srcStart, out srcLength)) return false;
            title = null;
            titleStart = null;
            titleLength = null;
        }
        string plainAlt = ExtractImageAltPlainText(alt, options, state);
        image = new ImageBlock(src, alt, title, plainAltText: plainAlt);
        int? attributeStart = null;
        int? attributeLength = null;
        ranges = new MarkdownImageSyntaxRanges(
            altStart: 2,
            altLength: altEnd - 2,
            sourceStart: altEnd + 2 + srcStart,
            sourceLength: srcLength,
            titleStart: titleStart.HasValue ? altEnd + 2 + titleStart.Value : null,
            titleLength: titleLength,
            linkTargetStart: null,
            linkTargetLength: null,
            linkTitleStart: null,
            linkTitleLength: null);
        if (!ConsumeImageTrailingBlocks(t.Substring(parenClose + 1), parenClose + 1, image, options, ref sizeSpec, ref attributeStart, ref attributeLength)) return false;
        ranges = new MarkdownImageSyntaxRanges(
            ranges.AltStart,
            ranges.AltLength,
            ranges.SourceStart,
            ranges.SourceLength,
            ranges.TitleStart,
            ranges.TitleLength,
            ranges.LinkTargetStart,
            ranges.LinkTargetLength,
            ranges.LinkTitleStart,
            ranges.LinkTitleLength,
            attributeStart,
            attributeLength);
        return true;
    }

    private static bool TryParseLinkedImageBlock(string line, out ImageBlock image, out string? sizeSpec) =>
        TryParseLinkedImageBlock(line, new MarkdownLoadOptions(), new MarkdownReaderState(), out image, out sizeSpec, out _);

    private static bool TryParseLinkedImageBlock(string line, out ImageBlock image, out string? sizeSpec, out MarkdownImageSyntaxRanges ranges) =>
        TryParseLinkedImageBlock(line, new MarkdownLoadOptions(), new MarkdownReaderState(), out image, out sizeSpec, out ranges);

    private static bool TryParseLinkedImageBlock(string line, MarkdownLoadOptions options, MarkdownReaderState state, out ImageBlock image, out string? sizeSpec) =>
        TryParseLinkedImageBlock(line, options, state, out image, out sizeSpec, out _);

    private static bool TryParseLinkedImageBlock(string line, MarkdownLoadOptions options, MarkdownReaderState state, out ImageBlock image, out string? sizeSpec, out MarkdownImageSyntaxRanges ranges) {
        image = null!;
        sizeSpec = null;
        ranges = default;
        if (string.IsNullOrEmpty(line)) {
            return false;
        }

        var t = line.Trim();
        if (!TryParseImageLink(
            t,
            0,
            null,
            out int consumed,
            out var alt,
            out var src,
            out var title,
            out var href,
            out var hrefTitle,
            out int altStart,
            out int altLength,
            out int srcStart,
            out int srcLength,
            out int? titleStart,
            out int? titleLength,
            out int hrefStart,
            out int hrefLength,
            out int? hrefTitleStart,
            out int? hrefTitleLength) || consumed <= 0) {
            return false;
        }

        string plainAlt = ExtractImageAltPlainText(alt, options, state);
        image = new ImageBlock(src, alt, title, plainAltText: plainAlt) {
            Hyperlink = href,
            LinkTitle = hrefTitle
        };
        int? attributeStart = null;
        int? attributeLength = null;
        ranges = new MarkdownImageSyntaxRanges(
            altStart,
            altLength,
            srcStart,
            srcLength,
            titleStart,
            titleLength,
            hrefStart,
            hrefLength,
            hrefTitleStart,
            hrefTitleLength);

        if (!ConsumeImageTrailingBlocks(t.Substring(consumed), consumed, image, options, ref sizeSpec, ref attributeStart, ref attributeLength)) return false;
        ranges = new MarkdownImageSyntaxRanges(
            ranges.AltStart,
            ranges.AltLength,
            ranges.SourceStart,
            ranges.SourceLength,
            ranges.TitleStart,
            ranges.TitleLength,
            ranges.LinkTargetStart,
            ranges.LinkTargetLength,
            ranges.LinkTitleStart,
            ranges.LinkTitleLength,
            attributeStart,
            attributeLength);

        return true;
    }

    // Returns false when text follows the image, which makes it an inline image of a paragraph.
    private static bool ConsumeImageTrailingBlocks(
        string? suffix,
        int suffixStart,
        ImageBlock image,
        MarkdownLoadOptions options,
        ref string? sizeSpec,
        ref int? genericAttributeStart,
        ref int? genericAttributeLength) {
        suffix ??= string.Empty;
        var restStart = 0;
        while (restStart < suffix.Length && char.IsWhiteSpace(suffix[restStart])) {
            restStart++;
        }

        while (restStart < suffix.Length && suffix[restStart] == '{') {
            var rest = suffix.Substring(restStart);
            int close = MarkdownGenericAttributeParser.FindMatchingClosingBrace(rest, 0);
            if (close <= 0) {
                break;
            }

            var block = rest.Substring(1, close - 1).Trim();
            if (TryApplyImageSizeSpec(block, image)) {
                sizeSpec = block;
            } else if (options.GenericAttributes && MarkdownGenericAttributeParser.TryParseAttributeBlock(block, out var attributes)) {
                image.SetAttributes(attributes);
                genericAttributeStart = suffixStart + restStart;
                genericAttributeLength = close + 1;
            } else {
                break;
            }

            restStart += close + 1;
            while (restStart < suffix.Length && char.IsWhiteSpace(suffix[restStart])) {
                restStart++;
            }
        }

        if (restStart == suffix.Length) return true;
        // An attribute block that isn't understood is left out, but text behind it is not.
        int end = suffix[restStart] == '{' ? MarkdownGenericAttributeParser.FindMatchingClosingBrace(suffix, restStart) : -1;
        return end > 0 && string.IsNullOrWhiteSpace(suffix.Substring(end + 1));
    }

    // OfficeLength's bare numbers are points; Markdown's bare image dimensions are CSS pixels.
    private static bool TryParseImageLength(string value, out OfficeLength length) =>
        OfficeLength.TryParse(value + "px", out length) || OfficeLength.TryParse(value, out length);

    private static bool TryApplyImageSizeSpec(string? block, ImageBlock image) {
        bool applied = false;
        foreach (var part in (block ?? string.Empty).Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
            int eq = part.IndexOf('=');
            if (eq <= 0) {
                continue;
            }

            var key = part.Substring(0, eq).Trim();
            var val = part.Substring(eq + 1).Trim();
            if (!TryParseImageLength(val, out var length)) {
                continue;
            }

            if (string.Equals(key, "width", StringComparison.OrdinalIgnoreCase)) {
                image.Width = length;
                applied = true;
            } else if (string.Equals(key, "height", StringComparison.OrdinalIgnoreCase)) {
                image.Height = length;
                applied = true;
            }
        }

        return applied;
    }
}
