namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    private enum SimpleInlineTokenKind {
        Strong,
        Emphasis,
        Code,
        Link,
        Image,
        Literal
    }

    private readonly record struct SimpleInlineToken(
        SimpleInlineTokenKind Kind,
        int Start,
        int End,
        int ContentStart,
        int ContentLength,
        int TargetStart = 0,
        int TargetLength = 0);

    // Characters the validation pass has to look at; every other character is plain text.
    private static readonly char[] SimpleInlineValidationCharacters = { '*', '_', '`', '[', '!', '\\', '&', '\n', '<', '~', '=', '+', '^' };

    // Characters the plain "**" path leaves to the full parser.
    private static readonly char[] PlainDoubleAsteriskRejectedCharacters = { '\\', '&', '\r', '\n', '<', '!', '[', ']', '`', '_', '~', '=', '+', '^' };

#if NET8_0_OR_GREATER
    private static readonly System.Buffers.SearchValues<char> SimpleInlineValidationValues = System.Buffers.SearchValues.Create(SimpleInlineValidationCharacters);
    private static readonly System.Buffers.SearchValues<char> PlainDoubleAsteriskRejectedValues = System.Buffers.SearchValues.Create(PlainDoubleAsteriskRejectedCharacters);
#endif

    private static int IndexOfSimpleInlineValidationCharacter(string text, int start, int end) {
#if NET8_0_OR_GREATER
        int index = text.AsSpan(start, end - start).IndexOfAny(SimpleInlineValidationValues);
        return index < 0 ? -1 : start + index;
#else
        return text.IndexOfAny(SimpleInlineValidationCharacters, start, end - start);
#endif
    }

    private static bool ContainsPlainDoubleAsteriskRejectedCharacter(string text) =>
#if NET8_0_OR_GREATER
        text.AsSpan().ContainsAny(PlainDoubleAsteriskRejectedValues);
#else
        text.IndexOfAny(PlainDoubleAsteriskRejectedCharacters) >= 0;
#endif

    // Tokens and literal runs the validation pass found, in text order, so building the sequence
    // does not read them again. One list is kept per thread.
    private sealed class SimpleInlineTokenBuffer {
        private const int MaximumRetainedLength = 256;
        [ThreadStatic] private static SimpleInlineTokenBuffer? t_cached;

        internal SimpleInlineToken[] Items = new SimpleInlineToken[16];
        internal int Count;

        internal static SimpleInlineTokenBuffer Rent() {
            var buffer = t_cached ?? new SimpleInlineTokenBuffer();
            t_cached = null;
            buffer.Count = 0;
            return buffer;
        }

        internal void Return() {
            if (Items.Length <= MaximumRetainedLength) {
                t_cached = this;
            }
        }

        internal void Add(in SimpleInlineToken token) {
            if (Count == Items.Length) {
                Array.Resize(ref Items, Items.Length * 2);
            }

            Items[Count++] = token;
        }

        internal void AddLiteral(int start, int length) => Add(new SimpleInlineToken(SimpleInlineTokenKind.Literal, start, start + length, start, length));
    }

    private static bool TryParseSimpleCommonMarkInlines(
        string text,
        MarkdownLoadOptions options,
        MarkdownReaderState? state,
        MarkdownInlineSourceMap? sourceMap,
        out InlineSequence sequence) {
        sequence = null!;
        if (state?.CaptureSyntaxTree != false
            || sourceMap != null
            || options.InlineParserExtensions.Count != 0
            || options.Math
            || options.InlineTransformExtensions.Count != 0
            || (options.Abbreviations && state?.Abbreviations.Count > 0)
            || string.IsNullOrEmpty(text)) {
            return false;
        }

        // Literal brackets are measured with the full parser's bracket lookups. A few lookups scan
        // the text directly; many of them stay linear only through the shared scan indexes.
        if (HasManyBracketOpeners(text)) {
            using var scanIndexScope = InlineScanIndexCache.Enter();
            return TryParseValidatedSimpleCommonMarkInlines(text, 0, text.Length, allowLiteralBrackets: true, options, state, out sequence);
        }

        return TryParseValidatedSimpleCommonMarkInlines(text, 0, text.Length, allowLiteralBrackets: true, options, state, out sequence);
    }

    /// <summary>
    /// Parses a part of a longer text that has only plain text and simple tokens. The text runs point into the
    /// longer text, so the part is not copied. False when the part needs the full parser.
    /// </summary>
    private static bool TryParseInlinesInPlace(
        string text,
        int start,
        int end,
        MarkdownLoadOptions options,
        MarkdownReaderState state,
        out InlineSequence sequence) {
        sequence = null!;
        // White space around the part reads as the start and end of a text do beside an emphasis marker.
        if (start >= end
            || (start > 0 && !char.IsWhiteSpace(text[start - 1]))
            || (end < text.Length && !char.IsWhiteSpace(text[end]))
            || state.CaptureSyntaxTree
            || options.InlineParserExtensions.Count != 0
            || options.Math
            || options.GenericAttributes
            || options.InlineTransformExtensions.Count != 0
            || (options.Abbreviations && state.Abbreviations.Count > 0)) {
            return false;
        }

        if (!ContainsPotentialInlineSyntax(text, start, end, options, allowLinks: true, allowImages: true)
            // Angle autolinks parse whether or not inline HTML is enabled.
            && text.IndexOf('<', start, end - start) < 0) {
            sequence = new InlineSequence { AutoSpacing = false };
            sequence.AddRaw(new MarkdownTextRun(text, start, end - start));
        } else if (!TryParseValidatedSimpleCommonMarkInlines(text, start, end, allowLiteralBrackets: false, options, state, out sequence)) {
            return false;
        }

        NormalizeInlineSequenceInPlace(sequence, options.InputNormalization);
        return true;
    }

    private static bool HasManyBracketOpeners(string text) {
        const int DirectScanLimit = 8;
        int count = 0;
        for (int index = text.IndexOf('['); index >= 0; index = text.IndexOf('[', index + 1)) {
            if (++count > DirectScanLimit) {
                return true;
            }
        }

        return false;
    }

    private static bool TryParseValidatedSimpleCommonMarkInlines(
        string text,
        int start,
        int end,
        bool allowLiteralBrackets,
        MarkdownLoadOptions options,
        MarkdownReaderState? state,
        out InlineSequence sequence) {
        sequence = null!;
        var tokens = SimpleInlineTokenBuffer.Rent();
        try {
            if (!ValidateSimpleCommonMarkInlineTokens(text, start, end, allowLiteralBrackets, options, state, tokens)
                || (ContainsPotentialBareAutolinkSyntax(text, start, end, options) && HasBareAutolinkOutsideCodeAndTargets(text, start, end, options, tokens))) {
                return false;
            }

            sequence = BuildSimpleCommonMarkInlines(text, start, end, options, tokens);
            return true;
        } finally {
            tokens.Return();
        }
    }

    // An address in a code span or a link destination is never a bare autolink, and technical text is full
    // of both. Anywhere else it is left to the full parser.
    private static bool HasBareAutolinkOutsideCodeAndTargets(string text, int start, int end, MarkdownLoadOptions options, SimpleInlineTokenBuffer tokens) {
        int textStart = start;
        for (int index = 0; index < tokens.Count; index++) {
            ref readonly SimpleInlineToken token = ref tokens.Items[index];
            // The rest of a literal, label or emphasized text is checked together with the text before it.
            int checkedEnd = token.Kind switch {
                SimpleInlineTokenKind.Code => token.Start,
                SimpleInlineTokenKind.Link or SimpleInlineTokenKind.Image => token.ContentStart + token.ContentLength,
                _ => token.End
            };
            if (ContainsPotentialBareAutolinkSyntax(text, textStart, checkedEnd, options)) {
                return true;
            }

            textStart = token.End;
        }

        return ContainsPotentialBareAutolinkSyntax(text, textStart, end, options);
    }

    private static InlineSequence BuildSimpleCommonMarkInlines(string text, int start, int end, MarkdownLoadOptions options, SimpleInlineTokenBuffer tokens) {
        var sequence = new InlineSequence { AutoSpacing = false };
        int textStart = start;
        for (int index = 0; index < tokens.Count; index++) {
            ref readonly SimpleInlineToken token = ref tokens.Items[index];
            AddSimpleTextRun(sequence, text, textStart, token.Start - textStart);
            switch (token.Kind) {
                // The full parser writes a literal as its own text run, so the semantic document does too.
                case SimpleInlineTokenKind.Literal:
                    AddSimpleTextRun(sequence, text, token.ContentStart, token.ContentLength);
                    break;

                case SimpleInlineTokenKind.Strong:
                    var strongContent = new InlineSequence { AutoSpacing = false };
                    AddSimpleEmphasisContent(strongContent, text, token.ContentStart, token.ContentLength, options);
                    sequence.AddRaw(new BoldSequenceInline(strongContent));
                    break;

                case SimpleInlineTokenKind.Emphasis:
                    var emphasisContent = new InlineSequence { AutoSpacing = false };
                    AddSimpleEmphasisContent(emphasisContent, text, token.ContentStart, token.ContentLength, options);
                    sequence.AddRaw(new ItalicSequenceInline(emphasisContent));
                    break;

                case SimpleInlineTokenKind.Code:
                    sequence.AddRaw(new CodeSpanInline(text.Substring(token.ContentStart, token.ContentLength)));
                    break;

                case SimpleInlineTokenKind.Link:
                    string target = text.Substring(token.TargetStart, token.TargetLength);
                    string? resolvedTarget = string.IsNullOrWhiteSpace(target)
                        ? string.Empty
                        : ResolveUrl(target, options);
                    if (resolvedTarget == null) {
                        sequence.AddRaw(new MarkdownTextRun(text, token.ContentStart, token.ContentLength));
                    } else {
                        var label = new InlineSequence { AutoSpacing = false };
                        label.AddRaw(new MarkdownTextRun(text, token.ContentStart, token.ContentLength));
                        sequence.AddRaw(new LinkInline(label, resolvedTarget, title: null));
                    }
                    break;

                case SimpleInlineTokenKind.Image:
                    string altText = text.Substring(token.ContentStart, token.ContentLength);
                    string source = text.Substring(token.TargetStart, token.TargetLength);
                    string? resolvedSource = string.IsNullOrWhiteSpace(source)
                        ? string.Empty
                        : ResolveImageUrl(source, options);
                    if (resolvedSource == null) {
                        sequence.AddRaw(new MarkdownTextRun(altText));
                    } else {
                        sequence.AddRaw(new ImageInline(altText, resolvedSource));
                    }
                    break;
            }

            textStart = token.End;
        }

        AddSimpleTextRun(sequence, text, textStart, end - textStart);
        return sequence;
    }

    private static bool ValidateSimpleCommonMarkInlineTokens(
        string text,
        int start,
        int end,
        bool allowLiteralBrackets,
        MarkdownLoadOptions options,
        MarkdownReaderState? state,
        SimpleInlineTokenBuffer tokens) {
        bool foundToken = false;
        int position = start;
        while (position < end) {
            char value = text[position];
            if (value is '*' or '_' or '`' or '[' or '!') {
                if (!TryReadSimpleCommonMarkInlineToken(text, position, end, options, out var token)) {
                    // A delimiter run that cannot open has no unresolved frame to affect on this
                    // validating path, and a bracket or '!' that forms no link or image is literal
                    // text. Anything else is left to the full parser.
                    if (value is '*' or '_') {
                        int runLength = GetDelimiterRunLength(text, position);
                        GetDelimiterFlags(
                            text,
                            position,
                            value,
                            runLength,
                            options.CjkFriendlyEmphasis,
                            out bool canOpen,
                            out _);
                        if (canOpen) {
                            return false;
                        }

                        foundToken = true;
                        tokens.AddLiteral(position, runLength);
                        position += runLength;
                        continue;
                    }

                    // A literal bracket is measured with lookups that read to the end of the text and may need its scan index.
                    int literalLength = value == '[' && !allowLiteralBrackets ? 0 : GetSimpleLiteralRunLength(text, position, options, state);
                    if (literalLength == 0) {
                        return false;
                    }

                    foundToken = true;
                    tokens.AddLiteral(position, literalLength);
                    position += literalLength;
                    continue;
                }

                foundToken = true;
                tokens.Add(token);
                position = token.End;
                continue;
            }

            if (value is '\\' or '&' or '\n' or '<' or '~'
                || (value == '=' && options.Highlight)
                || (value == '+' && options.Inserted)
                || (value == '^' && options.Superscript)) {
                return false;
            }

            if (value is '=' or '+' or '^') {
                int runLength = GetDelimiterRunLength(text, position);
                tokens.AddLiteral(position, runLength);
                position += runLength;
                continue;
            }

            int nextCandidate = IndexOfSimpleInlineValidationCharacter(text, position + 1, end);
            position = nextCandidate < 0 ? end : nextCandidate;
        }

        return foundToken;
    }

    private static bool TryParsePlainDoubleAsteriskInlines(
        string text,
        MarkdownLoadOptions options,
        MarkdownReaderState? state,
        MarkdownInlineSourceMap? sourceMap,
        out InlineSequence sequence) {
        sequence = null!;
        if (state?.CaptureSyntaxTree != false
            || sourceMap != null
            || options.InlineParserExtensions.Count != 0
            || options.Math
            || options.InlineTransformExtensions.Count != 0
            || (options.Abbreviations && state?.Abbreviations.Count > 0)
            || ContainsPotentialBareAutolinkSyntax(text, options)
            || options.CjkFriendlyEmphasis
            || string.IsNullOrEmpty(text)) {
            return false;
        }

        if (ContainsPlainDoubleAsteriskRejectedCharacter(text)) {
            return false;
        }

        int runCount = 0;
        for (int position = text.IndexOf('*'); position >= 0; position = text.IndexOf('*', position + 2)) {
            // Only runs of exactly two markers are handled here.
            if (position + 1 >= text.Length || text[position + 1] != '*'
                || (position + 2 < text.Length && text[position + 2] == '*')) {
                return false;
            }

            runCount++;
        }

        if (runCount < 2) {
            return false;
        }

        // Matched pairs fill the front of one array and unmatched openers its back. A run adds at
        // most one entry, so the two never meet.
        var positions = new int[runCount];
        int pairEnd = 0;
        int openerStart = runCount;
        for (int position = text.IndexOf('*'); position >= 0; position = text.IndexOf('*', position + 2)) {
            GetDelimiterFlags(
                text,
                position,
                '*',
                2,
                options.CjkFriendlyEmphasis,
                out bool canOpen,
                out bool canClose);

            if (canClose && openerStart < runCount) {
                int openingPosition = positions[openerStart++];
                // Nested strong pairs need the full delimiter parser. This lightweight
                // path handles sequential pairs plus unmatched literal delimiter runs.
                if (pairEnd > 0 && openingPosition < positions[pairEnd - 1]) {
                    return false;
                }

                positions[pairEnd++] = openingPosition;
                positions[pairEnd++] = position;
            } else if (canOpen) {
                positions[--openerStart] = position;
            }
        }

        if (pairEnd == 0) {
            return false;
        }

        sequence = new InlineSequence(pairEnd + 1) { AutoSpacing = false };
        int textStart = 0;
        for (int pair = 0; pair < pairEnd; pair += 2) {
            int openingPosition = positions[pair];
            int closingPosition = positions[pair + 1];
            AddTextKeepingDoubleAsteriskRuns(sequence, text, textStart, openingPosition - textStart);

            var strongContent = new InlineSequence(1) { AutoSpacing = false };
            AddTextKeepingDoubleAsteriskRuns(strongContent, text, openingPosition + 2, closingPosition - openingPosition - 2);
            sequence.AddRaw(new BoldSequenceInline(strongContent));
            textStart = closingPosition + 2;
        }

        AddTextKeepingDoubleAsteriskRuns(sequence, text, textStart, text.Length - textStart);
        return true;
    }

    // Every "**" outside a matched pair is an unmatched run here, which the full parser keeps as
    // its own text run.
    private static void AddTextKeepingDoubleAsteriskRuns(InlineSequence sequence, string text, int start, int length) {
        int end = start + length;
        int textStart = start;
        for (int position = text.IndexOf('*', start); position >= 0 && position < end; position = text.IndexOf('*', position + 2)) {
            AddSimpleTextRun(sequence, text, textStart, position - textStart);
            AddSimpleTextRun(sequence, text, position, 2);
            textStart = position + 2;
        }

        AddSimpleTextRun(sequence, text, textStart, end - textStart);
    }

    private static bool TryReadSimpleCommonMarkInlineToken(
        string text,
        int start,
        int end,
        MarkdownLoadOptions options,
        out SimpleInlineToken token) {
        token = default;
        if (start < 0 || start >= end) {
            return false;
        }

        if (text[start] is '*' or '_') {
            char marker = text[start];
            int delimiterLength = start + 1 < end && text[start + 1] == marker ? 2 : 1;
            if (start + delimiterLength + 1 >= end) {
                return false;
            }

            int closing = delimiterLength == 2
                ? text.IndexOf(marker == '*' ? "**" : "__", start + delimiterLength, end - start - delimiterLength, StringComparison.Ordinal)
                : text.IndexOf(marker, start + delimiterLength, end - start - delimiterLength);
            if (closing <= start + delimiterLength
                || (delimiterLength == 1
                    && ((closing > 0 && text[closing - 1] == marker)
                        || (closing + 1 < end && text[closing + 1] == marker)))
                // A "**" pair matches only when both runs are exactly two long; longer runs take
                // part in the full parser's delimiter matching as a whole.
                || (delimiterLength == 2
                    && ((start + 2 < end && text[start + 2] == marker)
                        || (closing + 2 < end && text[closing + 2] == marker)))
                || !IsSimpleEmphasisContent(text, start + delimiterLength, closing - start - delimiterLength, options)) {
                return false;
            }

            GetDelimiterFlags(text, start, marker, delimiterLength, options.CjkFriendlyEmphasis, out bool canOpen, out _);
            GetDelimiterFlags(text, closing, marker, delimiterLength, options.CjkFriendlyEmphasis, out _, out bool canClose);
            if (!canOpen || !canClose) {
                return false;
            }

            token = new SimpleInlineToken(
                delimiterLength == 2 ? SimpleInlineTokenKind.Strong : SimpleInlineTokenKind.Emphasis,
                start,
                closing + delimiterLength,
                start + delimiterLength,
                closing - start - delimiterLength);
            return true;
        }

        if (text[start] == '`') {
            if (start + 2 >= end || text[start + 1] == '`') {
                return false;
            }

            int closing = text.IndexOf('`', start + 1, end - start - 1);
            if (closing <= start + 1
                || char.IsWhiteSpace(text[start + 1])
                || char.IsWhiteSpace(text[closing - 1])
                || ContainsLineBreak(text, start + 1, closing - start - 1)) {
                return false;
            }

            token = new SimpleInlineToken(
                SimpleInlineTokenKind.Code,
                start,
                closing + 1,
                start + 1,
                closing - start - 1);
            return true;
        }

        bool isImage = text[start] == '!';
        int labelStart = isImage ? start + 1 : start;
        if (labelStart >= end || text[labelStart] != '[') {
            return false;
        }

        int contentStart = labelStart + 1;
        int labelEnd = text.IndexOf(']', contentStart, end - contentStart);
        if (labelEnd <= contentStart
            || labelEnd + 2 >= end
            || text[labelEnd + 1] != '('
            || !IsSimpleInlineLiteral(text, contentStart, labelEnd - contentStart)) {
            return false;
        }

        int targetStart = labelEnd + 2;
        int targetEnd = text.IndexOf(')', targetStart, end - targetStart);
        if (targetEnd < targetStart || !IsSimpleInlineLinkTarget(text, targetStart, targetEnd - targetStart)) {
            return false;
        }

        token = new SimpleInlineToken(
            isImage ? SimpleInlineTokenKind.Image : SimpleInlineTokenKind.Link,
            start,
            targetEnd + 1,
            contentStart,
            labelEnd - contentStart,
            targetStart,
            targetEnd - targetStart);
        return true;
    }

    private static bool ContainsLineBreak(string text, int start, int length) {
        int end = Math.Min(text.Length, start + length);
        for (int i = Math.Max(0, start); i < end; i++) {
            if (text[i] is '\r' or '\n') {
                return true;
            }
        }

        return false;
    }

    private static bool IsSimpleInlineLiteral(string text, int start, int length) {
        if (length <= 0 || start < 0 || start + length > text.Length) {
            return false;
        }

        int end = start + length;
        for (int i = start; i < end; i++) {
            char value = text[i];
            if (value is '\\' or '&' or '\r' or '\n' or '<' or '!' or '[' or '`' or '*' or '_' or '~' or '=' or '+' or '^') {
                return false;
            }
        }

        return true;
    }

    private static bool IsSimpleEmphasisContent(string text, int start, int length, MarkdownLoadOptions options) {
        if (length <= 0 || start < 0 || start + length > text.Length) {
            return false;
        }

        int end = start + length;
        for (int position = start; position < end; position++) {
            char value = text[position];
            if (value == '`') {
                if (!TryReadSimpleCommonMarkInlineToken(text, position, end, options, out var token)
                    || token.Kind != SimpleInlineTokenKind.Code
                    || token.End > end) {
                    return false;
                }

                position = token.End - 1;
                continue;
            }

            if (value is '\\' or '&' or '\r' or '\n' or '<' or '!' or '[' or '*' or '_' or '~' or '=' or '+' or '^') {
                return false;
            }
        }

        return true;
    }

    private static void AddSimpleEmphasisContent(
        InlineSequence sequence,
        string text,
        int start,
        int length,
        MarkdownLoadOptions options) {
        int end = start + length;
        int textStart = start;
        for (int position = start; position < end; position++) {
            if (text[position] != '`'
                || !TryReadSimpleCommonMarkInlineToken(text, position, end, options, out var token)
                || token.Kind != SimpleInlineTokenKind.Code
                || token.End > end) {
                continue;
            }

            AddSimpleTextRun(sequence, text, textStart, position - textStart);
            sequence.AddRaw(new CodeSpanInline(text.Substring(token.ContentStart, token.ContentLength)));
            position = token.End - 1;
            textStart = token.End;
        }

        AddSimpleTextRun(sequence, text, textStart, end - textStart);
    }

    private static bool IsSimpleInlineLinkTarget(string text, int start, int length) {
        if (length < 0 || start < 0 || start + length > text.Length) {
            return false;
        }

        int end = start + length;
        for (int i = start; i < end; i++) {
            char value = text[i];
            if (char.IsWhiteSpace(value)
                || value is '(' or ')' or '\\' or '<' or '>' or '"' or '\'' or '&') {
                return false;
            }
        }

        return true;
    }

    // Length of the literal text run the full inline parser writes at this position, or 0 when it
    // would do something this path does not reproduce. Only called where no simple token starts.
    private static int GetSimpleLiteralRunLength(string text, int position, MarkdownLoadOptions options, MarkdownReaderState? state) {
        char value = text[position];
        switch (value) {
            case '*':
            case '_':
                return GetDelimiterRunLength(text, position);
            case '=' when !options.Highlight:
            case '+' when !options.Inserted:
            case '^' when !options.Superscript:
                return GetDelimiterRunLength(text, position);
            case '!':
                // "![" starts the image forms; a lone '!' is its own run.
                return position + 1 < text.Length && text[position + 1] == '[' ? 0 : 1;
            case '[':
                int bracketLength = GetSimpleLiteralBracketLength(text, position, options, state);
                // The literal is skipped whole, so it must not hide text that validation rejects.
                return bracketLength > 0 && ContainsSimpleRejectedCharacter(text, position, bracketLength, options) ? 0 : bracketLength;
            default:
                return 0;
        }
    }

    private static bool ContainsSimpleRejectedCharacter(string text, int start, int length, MarkdownLoadOptions options) {
        for (int i = start; i < start + length; i++) {
            char value = text[i];
            if (value is '\\' or '&' or '\n' or '<' or '~'
                || (value == '=' && options.Highlight)
                || (value == '+' && options.Inserted)
                || (value == '^' && options.Superscript)) {
                return true;
            }
        }

        return false;
    }

    // A label with none of these before its "]" closes at that bracket.
    private static readonly char[] BracketLabelCharacters = { ']', '[', '\\', '`', '<' };

    private static int GetSimpleLiteralBracketLength(string text, int position, MarkdownLoadOptions options, MarkdownReaderState? state) {
        if (position + 1 < text.Length
            && ((text[position + 1] == '^' && options.Footnotes)
                || (text[position + 1] == '!' && position + 2 < text.Length && text[position + 2] == '['))) {
            // Footnote references and linked images. Without footnotes "[^" is an ordinary bracket, and
            // only "[![" can start a linked image.
            return 0;
        }

        // "[ ]", "[!NOTE]" and other plain labels of a document without definitions cannot form a link,
        // so they need none of the lookups below.
        if (state != null && state.LinkRefs.Count == 0 && !(options.Abbreviations && state.Abbreviations.Count > 0)) {
            int labelEnd = text.IndexOfAny(BracketLabelCharacters, position + 1);
            if (labelEnd > 0 && text[labelEnd] == ']' && labelEnd - position - 1 <= MaxReferenceLabelLength
                && (labelEnd + 1 >= text.Length || text[labelEnd + 1] is not ('(' or '['))) {
                if (LabelMayContainInlines(text.Substring(position + 1, labelEnd - position - 1), options)) {
                    return 0;
                }
                return labelEnd + 1 - position;
            }
        }

        var wrappers = InlineHtmlWrapperMatchIndex.Empty;
        if (TryParseLink(text, position, options, null, state, out _, out _, out _, out _, out _, out _, out _, out _, wrappers)) {
            return 0;
        }

        if (state == null) {
            return GetSimplePlainRunLength(text, position, options);
        }

        if (TryParseCollapsedRef(text, position, options, out _, out _, wrappers)
            || TryParseRefLink(text, position, options, out _, out _, out _, wrappers)) {
            return 0;
        }

        if (!TryParseShortcutRef(text, position, options, out int consumed, out var label, wrappers)) {
            return GetSimplePlainRunLength(text, position, options);
        }

        if (HasLinkReference(state, label, 0, label.Length)
            || ContainsResolvedLinkInLabel(text, position + 1, position + 1 + label.Length, options, state, wrappers)
            || (options.Abbreviations && ContainsAbbreviationCandidate(label, state))
            || LabelMayContainInlines(label, options)) {
            return 0;
        }

        // A bracketed label without a definition stays literal as one run.
        return consumed;
    }

    // A character no handler takes starts a text run that ends at the next possible inline start.
    private static int GetSimplePlainRunLength(string text, int position, MarkdownLoadOptions options) {
        int end = position + 1;
        while (end < text.Length && !IsPotentialInlineStart(text[end], options.InlineHtml, allowLinks: true, allowImages: true)) {
            end++;
        }

        return end - position;
    }

    private static int GetDelimiterRunLength(string text, int position) {
        char value = text[position];

        int runLength = 1;
        while (position + runLength < text.Length && text[position + runLength] == value) {
            runLength++;
        }

        return runLength;
    }

    private static void AddSimpleTextRun(InlineSequence sequence, string text, int start, int length) {
        if (length > 0) {
            sequence.AddRaw(new MarkdownTextRun(text, start, length));
        }
    }
}
