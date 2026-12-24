using AngleSharp.Css.Dom;
using AngleSharp.Css.Parser;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Html;

internal sealed class HtmlCssFontFaceDefinition {
    // An embedded font is most of its descriptor, so the descriptor is kept in parts that share
    // the URL string instead of holding the payload twice.
    private readonly string[] _sourceParts;

    internal HtmlCssFontFaceDefinition(string familyName, string source, string weight, string stretch, string style, string unicodeRange) {
        FamilyName = CleanFamilyName(familyName);
        Urls = HtmlResourcePipeline.ExtractCssUrls(source);
        _sourceParts = SplitSource(source ?? string.Empty, Urls);
        Weight = weight ?? string.Empty;
        Stretch = stretch ?? string.Empty;
        Style = style ?? string.Empty;
        UnicodeRange = unicodeRange ?? string.Empty;
    }

    internal string FamilyName { get; }
    internal string Source => string.Concat(_sourceParts);
    /// <summary>The URLs of the source descriptor in fallback order.</summary>
    internal IReadOnlyList<string> Urls { get; }
    internal string Weight { get; }
    internal string Stretch { get; }
    internal string Style { get; }
    internal string UnicodeRange { get; }

    private static string[] SplitSource(string source, IReadOnlyList<string> urls) {
        List<string>? parts = null;
        int cursor = 0;
        foreach (string url in urls) {
            if (!HtmlResourcePipeline.IsEmbeddedPayload(url)) continue;
            int start = source.IndexOf(url, cursor, StringComparison.Ordinal);
            if (start < 0) continue;
            parts ??= new List<string>();
            parts.Add(source.Substring(cursor, start - cursor));
            parts.Add(url);
            cursor = start + url.Length;
        }
        if (parts == null) return new[] { source };
        parts.Add(source.Substring(cursor));
        return parts.ToArray();
    }

    private static string CleanFamilyName(string value) {
        string family = (value ?? string.Empty).Trim();
        while (family.Length >= 2
               && ((family[0] == '"' && family[family.Length - 1] == '"')
                   || (family[0] == '\'' && family[family.Length - 1] == '\''))) {
            family = family.Substring(1, family.Length - 2).Trim();
        }

        return family;
    }
}

public static partial class HtmlResourcePipeline {
    internal static IReadOnlyList<HtmlCssFontFaceDefinition> ExtractFontFaces(string css, HtmlResourcePipelineOptions options, bool includeInactiveResources = false) {
        var definitions = new List<HtmlCssFontFaceDefinition>();
        if (string.IsNullOrWhiteSpace(css)) {
            return definitions.AsReadOnly();
        }

        FontFaceSheet sheet = FontFaceSheets.GetOrParse(css, options.Limits);
        sheet.AddApplicable(options, includeInactiveResources, definitions);
        return definitions.AsReadOnly();
    }

    /// <summary>
    /// The @font-face rules of one stylesheet text, independent of the media environment. A sheet
    /// that embeds its fonts is megabytes of text, parsed again by every conversion of the same
    /// document, so large sheets are remembered by their exact text.
    /// </summary>
    private sealed class FontFaceSheet {
        private readonly int _maximumNestingDepth;
        private readonly IReadOnlyList<(HtmlCssFontFaceDefinition Definition, FontFaceCondition[] Conditions)> _faces;

        private FontFaceSheet(int maximumNestingDepth, IReadOnlyList<(HtmlCssFontFaceDefinition, FontFaceCondition[])> faces) {
            _maximumNestingDepth = maximumNestingDepth;
            _faces = faces;
            // A URL that decoding leaves alone stands for every occurrence of the same text.
            EmbeddedUrls = faces.SelectMany(static face => face.Item1.Urls)
                .Where(static url => IsEmbeddedPayload(url) && ReferenceEquals(DecodeCssEscapes(url), url)).ToArray();
        }

        /// <summary>The embedded font URLs of the sheet, which other readers of the same text share.</summary>
        internal IReadOnlyList<string> EmbeddedUrls { get; }

        internal static FontFaceSheet Parse(string css, HtmlConversionLimits? limits) {
            // Raw descriptors are matched with the provider's rules by family name, so both read the same text.
            css = HtmlCssProviderParsers.ReplaceNulls(css);
            // The validation scan also yields the rule blocks that raw descriptor recovery needs.
            IReadOnlyDictionary<int, int> closures = HtmlCssRuleBlockScanner.Scan(
                css, new HtmlCssProcessingBudget(limits), out int maximumDepth);
            var faces = new List<(HtmlCssFontFaceDefinition, FontFaceCondition[])>();
            // The style cascade parses every stylesheet already; a full parse here only pays off when the
            // text can contain an @font-face rule.
            if (!MayContainFontFaceRule(css)) {
                return new FontFaceSheet(maximumDepth, faces);
            }

            int[] fontFaceBlocks = closures.Keys.Where(open => HtmlCssRuleBlockScanner.IsFontFaceBlock(css, open))
                .OrderBy(static open => open).ToArray();
            IReadOnlyList<IReadOnlyDictionary<string, string>> rawRules = ExtractRawFontFaceDescriptors(css, closures, fontFaceBlocks);
            // The provider supplies the rule structure and the descriptors come from the text itself, so the
            // provider does not need the embedded fonts. If it has to describe such a face after all, it reads the whole text.
            string outline = ShortenFontPayloads(css, closures, fontFaceBlocks);
            if (!TryReadFaces(outline, rawRules, isOutline: !ReferenceEquals(outline, css), faces)) {
                faces.Clear();
                TryReadFaces(css, rawRules, isOutline: false, faces);
            }
            return new FontFaceSheet(maximumDepth, faces);
        }

        private static bool TryReadFaces(string css, IReadOnlyList<IReadOnlyDictionary<string, string>> rawRules, bool isOutline,
            List<(HtmlCssFontFaceDefinition, FontFaceCondition[])> faces) {
            ICssStyleSheet stylesheet = HtmlCssProviderParsers.ParseStyleSheet(css);
            var rawDescriptors = new Dictionary<ICssFontFaceRule, IReadOnlyDictionary<string, string>>();
            int rawRuleIndex = 0;
            foreach (ICssRule rule in stylesheet.Rules) {
                MapRawFontFaceDescriptors(rule, rawRules, rawDescriptors, ref rawRuleIndex);
            }
            var conditions = new List<FontFaceCondition>();
            foreach (ICssRule rule in stylesheet.Rules) {
                if (!TryCollectFontFaces(rule, faces, conditions, rawDescriptors, isOutline)) return false;
            }
            return true;
        }

        private const int ShortenedPayloadLength = 64;

        // Drops the end of each long base64 payload in a font-face block. The payload is lexically inert
        // and what remains is still a payload, so the text keeps its rules, declarations and conditions.
        private static string ShortenFontPayloads(string css, IReadOnlyDictionary<int, int> closures, int[] fontFaceBlocks) {
            StringBuilder? outline = null;
            int copied = 0;
            foreach (int open in fontFaceBlocks) {
                int close = closures[open];
                for (int comma = css.IndexOf(',', Math.Max(open, copied)); comma >= 0 && comma < close; comma = css.IndexOf(',', comma + 1)) {
                    int last = HtmlInlinePayload.SkipFrom(css, comma);
                    if (last - comma < EmbeddedPayloadMinimumLength) continue;
                    outline ??= new StringBuilder();
                    outline.Append(css, copied, comma + 1 + ShortenedPayloadLength - copied);
                    copied = last + 1;
                    comma = last;
                }
            }
            return outline == null ? css : outline.Append(css, copied, css.Length - copied).ToString();
        }

        /// <summary>Replays the scan's limit check, then adds the faces whose media and supports conditions apply.</summary>
        internal void AddApplicable(HtmlResourcePipelineOptions options, bool includeInactiveResources,
            ICollection<HtmlCssFontFaceDefinition> definitions) {
            var budget = new HtmlCssProcessingBudget(options.Limits);
            for (int depth = 1; depth <= _maximumNestingDepth; depth++) budget.RecordNestingDepth(depth);
            foreach ((HtmlCssFontFaceDefinition definition, FontFaceCondition[] conditions) in _faces) {
                if (includeInactiveResources || AllApply(conditions, options)) definitions.Add(definition);
            }
        }

        private static bool AllApply(FontFaceCondition[] conditions, HtmlResourcePipelineOptions options) {
            foreach (FontFaceCondition condition in conditions) {
                if (condition.IsMedia ? !IsApplicableMedia(condition.Text, options)
                    : !HtmlComputedStyleEngine.IsApplicableSupports(condition.Text)) return false;
            }
            return true;
        }

        // Mirrors the environment-dependent traversal: a face applies when every enclosing media
        // and supports rule applies, in the same document order.
        private static bool TryCollectFontFaces(
            ICssRule rule,
            List<(HtmlCssFontFaceDefinition, FontFaceCondition[])> faces,
            List<FontFaceCondition> conditions,
            IReadOnlyDictionary<ICssFontFaceRule, IReadOnlyDictionary<string, string>> rawDescriptors,
            bool isOutline) {
            int added = 0;
            if (rule is ICssMediaRule mediaRule) {
                conditions.Add(new FontFaceCondition(true, mediaRule.ConditionText));
                added++;
            }
            if (rule is ICssSupportsRule supportsRule) {
                conditions.Add(new FontFaceCondition(false, supportsRule.ConditionText));
                added++;
            }
            try {
                if (rule is ICssFontFaceRule fontFace) {
                    rawDescriptors.TryGetValue(fontFace, out IReadOnlyDictionary<string, string>? raw);
                    var definition = new HtmlCssFontFaceDefinition(
                        ReadRaw(raw, "font-family") ?? fontFace.Family,
                        ReadRaw(raw, "src") ?? fontFace.Source,
                        ReadRaw(raw, "font-weight") ?? fontFace.Weight,
                        ReadRaw(raw, "font-stretch") ?? fontFace.Stretch,
                        ReadRaw(raw, "font-style") ?? fontFace.Style,
                        ReadRaw(raw, "unicode-range") ?? fontFace.Range);
                    if (isOutline && MayHoldShortenedPayload(fontFace, raw)) return false;
                    faces.Add((definition, conditions.ToArray()));
                    return true;
                }

                if (rule is ICssGroupingRule groupingRule) {
                    foreach (ICssRule child in groupingRule.Rules) {
                        if (!TryCollectFontFaces(child, faces, conditions, rawDescriptors, isOutline)) return false;
                    }
                }
                return true;
            } finally {
                conditions.RemoveRange(conditions.Count - added, added);
            }
        }

        private static bool MayHoldShortenedPayload(ICssFontFaceRule fontFace, IReadOnlyDictionary<string, string>? raw) {
            return IsLong("font-family", fontFace.Family) || IsLong("src", fontFace.Source) || IsLong("font-weight", fontFace.Weight)
                || IsLong("font-stretch", fontFace.Stretch) || IsLong("font-style", fontFace.Style) || IsLong("unicode-range", fontFace.Range);

            bool IsLong(string name, string? value) => ReadRaw(raw, name) == null && value?.Length >= ShortenedPayloadLength;
        }

        private static string? ReadRaw(IReadOnlyDictionary<string, string>? descriptors, string name) =>
            descriptors != null && descriptors.TryGetValue(name, out string? value) ? value : null;
    }

    private readonly struct FontFaceCondition {
        internal FontFaceCondition(bool isMedia, string text) {
            IsMedia = isMedia;
            Text = text;
        }

        internal bool IsMedia { get; }
        internal string Text { get; }
    }

    private static readonly FontFaceSheetCache FontFaceSheets = new();

    /// <summary>
    /// Parsed sheets bounded by the text they retain, least recently used first. The older half
    /// is dropped under high memory load; a conversion holding a sheet keeps using it.
    /// </summary>
    private sealed class FontFaceSheetCache {
        // Small sheets parse quickly; only sheets that carry font or image payloads are worth keeping.
        private const int MinimumLength = 64 * 1024;
        private const long MaximumRetainedCharacters = 32L * 1024 * 1024;
        private readonly OfficeIMO.Drawing.OfficeSizedLruCache<string, FontFaceSheet> _sheets =
            new(MaximumRetainedCharacters, static (css, _) => css.Length, new SheetTextComparer());

        /// <summary>The embedded font URLs of a sheet whose fonts this conversion loads as well.</summary>
        internal IReadOnlyList<string> GetEmbeddedUrls(string css, HtmlConversionLimits? limits) =>
            css.Length < MinimumLength || css.Length > MaximumRetainedCharacters
                ? Array.Empty<string>()
                : GetOrParse(css, limits).EmbeddedUrls;

        internal FontFaceSheet GetOrParse(string css, HtmlConversionLimits? limits) {
            if (css.Length < MinimumLength || css.Length > MaximumRetainedCharacters) return FontFaceSheet.Parse(css, limits);
            if (_sheets.TryGet(css, out FontFaceSheet known)) return known;
            // A scan that exceeds this operation's limits throws here and remembers nothing.
            FontFaceSheet sheet = FontFaceSheet.Parse(css, limits);
            _sheets.Add(css, sheet);
            return sheet;
        }

        // Hashing reads a sample of the text and equality reads all of it. Texts that share a hash cost
        // no more than comparing the retained characters once, which the cache already bounds.
        private sealed class SheetTextComparer : IEqualityComparer<string> {
            private const int Samples = 64;

            public bool Equals(string? left, string? right) => string.Equals(left, right, StringComparison.Ordinal);

            public int GetHashCode(string css) {
                unchecked {
                    int hash = css.Length;
                    int step = Math.Max(1, css.Length / Samples);
                    for (int index = css.Length - 1; index >= 0; index -= step) hash = (hash * 397) ^ css[index];
                    return hash;
                }
            }
        }
    }

    // Shorter URLs cost less to copy than to look up.
    private const int EmbeddedPayloadMinimumLength = 4096;

    internal static bool IsEmbeddedPayload(string url) => url.Length >= EmbeddedPayloadMinimumLength;

    internal static IReadOnlyList<string> ExtractCssUrls(string? source) {
        var urls = new List<string>();
        if (string.IsNullOrWhiteSpace(source)) {
            return urls.AsReadOnly();
        }

        foreach (Match match in CssUrlExpression.Matches(source!)) {
            if (!IsValidCssUrlMatch(source!, match) || !IsCssFunctionNameAt(source!, match.Index, "url") || IsInsideCssString(source!, match.Index)) {
                continue;
            }

            string value = ReadCssUrl(source!, match, Array.Empty<string>());
            if (!string.IsNullOrWhiteSpace(value) && !IsFragmentOnlyReference(value)) {
                urls.Add(value);
            }
        }

        return urls.AsReadOnly();
    }

    /// <summary>
    /// Reads and decodes a matched URL without its quotes. An embedded resource can be megabytes long, so its
    /// text is copied at most once, and not at all when <paramref name="embeddedUrls"/> already holds it.
    /// </summary>
    private static string ReadCssUrl(string css, Match match, IReadOnlyList<string> embeddedUrls) {
        Group url = match.Groups["url"];
        int start = url.Index, end = url.Index + url.Length;
        while (start < end && char.IsWhiteSpace(css[start])) start++;
        while (end > start && char.IsWhiteSpace(css[end - 1])) end--;
        while (start < end && css[start] is ('\'' or '"')) start++;
        while (end > start && css[end - 1] is ('\'' or '"')) end--;
        int length = end - start;
        if (length >= EmbeddedPayloadMinimumLength) {
            foreach (string known in embeddedUrls) {
                if (known.Length == length && string.CompareOrdinal(css, start, known, 0, length) == 0) return known;
            }
        }
        return DecodeCssEscapes(css.Substring(start, length));
    }

    internal static string RebaseExternalStylesheetUrls(string css, Uri baseUri, HtmlUrlPolicy policy,
        HtmlResourceSession? resources = null, ExternalStylesheetCache? cache = null) {
        if (string.IsNullOrWhiteSpace(css)) return css ?? string.Empty;

        IEnumerable<(int Start, int Length, string Source)> references = cache?.GetRebaseUrls(css) ?? ReadRebaseUrls(css);
        HtmlUrlPolicy resourcePolicy = HtmlResourceUrlPolicy.Create(policy);
        StringBuilder? builder = null;
        int cursor = 0;
        foreach (var reference in references) {
            // Preserve the original identity of imports already transformed by the policy.
            string resolved = resources != null && resources.TryGetStylesheetImagePlan(reference.Source, baseUri, out HtmlResourceReference planned)
                ? HtmlResourceSession.GetMaterializedImageSource(planned)
                : HtmlUrlPolicyEvaluator.ResolveUrl(reference.Source, baseUri, resourcePolicy);
            builder ??= new StringBuilder(css.Length);
            builder.Append(css, cursor, reference.Start - cursor).Append("url(\"");
            if (resolved.Length != 0) builder.Append(EscapeCssString(resolved));
            builder.Append("\")");
            cursor = reference.Start + reference.Length;
        }

        return builder?.Append(css, cursor, css.Length - cursor).ToString() ?? css;
    }

    private static IEnumerable<(int Start, int Length, string Source)> ReadRebaseUrls(string css) {
        foreach (Match match in CssUrlExpression.Matches(css)) {
            if (!IsValidCssUrlMatch(css, match) || !IsCssFunctionNameAt(css, match.Index, "url") || IsInsideCssString(css, match.Index)) continue;
            string source = ReadCssUrl(css, match, Array.Empty<string>());
            if (!string.IsNullOrWhiteSpace(source) && !IsFragmentOnlyReference(source)) yield return (match.Index, match.Length, source);
        }
    }

    // An at-keyword spells font-face either literally or through an escape in its name.
    private static bool MayContainFontFaceRule(string css) {
        const string RuleName = "font-face";
        for (int at = css.IndexOf('@'); at >= 0; at = css.IndexOf('@', at + 1)) {
            int name = at + 1;
            if (string.Compare(css, name, RuleName, 0, RuleName.Length, StringComparison.OrdinalIgnoreCase) == 0) {
                return true;
            }

            while (name < css.Length && (char.IsLetterOrDigit(css[name]) || css[name] == '-' || css[name] == '_' || css[name] >= 0x80)) {
                name++;
            }

            if (name < css.Length && css[name] == '\\') {
                return true;
            }
        }

        return false;
    }

    private static IReadOnlyList<IReadOnlyDictionary<string, string>> ExtractRawFontFaceDescriptors(string css, IReadOnlyDictionary<int, int> closures, int[] fontFaceBlocks) {
        var rawRules = new List<IReadOnlyDictionary<string, string>>();
        foreach (int open in fontFaceBlocks) {
            string body = css.Substring(open + 1, closures[open] - open - 1);
            rawRules.Add(HtmlRenderCssValues.ParseInlineStyleDeclarations(body));
        }
        return rawRules.AsReadOnly();
    }

    private static void MapRawFontFaceDescriptors(
        ICssRule rule,
        IReadOnlyList<IReadOnlyDictionary<string, string>> rawRules,
        IDictionary<ICssFontFaceRule, IReadOnlyDictionary<string, string>> mapped,
        ref int rawRuleIndex) {
        if (rule is ICssFontFaceRule fontFace) {
            while (rawRuleIndex < rawRules.Count) {
                IReadOnlyDictionary<string, string> raw = rawRules[rawRuleIndex++];
                if (!raw.TryGetValue("font-family", out string? rawFamily)
                    || !string.Equals(CleanFontFamily(rawFamily), CleanFontFamily(fontFace.Family), StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }
                mapped[fontFace] = raw;
                break;
            }
            return;
        }
        if (rule is ICssGroupingRule groupingRule) {
            foreach (ICssRule child in groupingRule.Rules) {
                MapRawFontFaceDescriptors(child, rawRules, mapped, ref rawRuleIndex);
            }
        }
    }

    private static string CleanFontFamily(string value) {
        string family = (value ?? string.Empty).Trim();
        while (family.Length >= 2
               && ((family[0] == '"' && family[family.Length - 1] == '"')
                   || (family[0] == '\'' && family[family.Length - 1] == '\''))) {
            family = family.Substring(1, family.Length - 2).Trim();
        }
        return family;
    }

    private static string EscapeCssString(string value) {
        var builder = new StringBuilder(value.Length);
        foreach (char character in value) {
            if (character == '\\' || character == '"' || character == '\r' || character == '\n' || character == '\f') {
                builder.Append('\\').Append(character);
            } else {
                builder.Append(character);
            }
        }

        return builder.ToString();
    }
}
