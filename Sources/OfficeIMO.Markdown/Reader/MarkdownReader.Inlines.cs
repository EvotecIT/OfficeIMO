namespace OfficeIMO.Markdown;

// Inline parsing helpers for MarkdownReader.
internal static partial class MarkdownReader {
    // Single-character strings for ASCII, shared by the escapes, delimiter literals and marker text
    // the inline parser creates one character at a time.
    private static readonly string[] AsciiCharacterStrings = CreateAsciiCharacterStrings();

    private static string[] CreateAsciiCharacterStrings() {
        var strings = new string[128];
        for (int i = 0; i < strings.Length; i++) {
            strings[i] = ((char)i).ToString();
        }

        return strings;
    }

    private static string CharacterString(char value) => value < 128 ? AsciiCharacterStrings[value] : value.ToString();

    private static string RepeatCharacter(char value, int count) => count == 1 ? CharacterString(value) : new string(value, count);

    private static void AddNodes(InlineSequence target, InlineSequence source) {
        for (int i = 0; i < source.NodeCount; i++) {
            target.AddRaw(source.NodeAt(i));
        }
    }

    private static InlineSequence ParseInlines(string text, MarkdownLoadOptions options, MarkdownReaderState? state = null, MarkdownInlineSourceMap? sourceMap = null, TableCellHtmlMode tableCellHtmlMode = TableCellHtmlMode.Unrestricted) {
        InlineSequence sequence;
        bool hasRegisteredAbbreviations = options.Abbreviations && state?.Abbreviations.Count > 0;
        if (state?.CaptureSyntaxTree == false
            && sourceMap == null
            && options.InlineParserExtensions.Count == 0
            && !options.Math
            && !hasRegisteredAbbreviations
            && !ContainsPotentialInlineSyntax(text, options, allowLinks: true, allowImages: true)
            // Angle autolinks parse whether or not inline HTML is enabled.
            && text.IndexOf('<') < 0) {
            sequence = new InlineSequence { AutoSpacing = false };
            if (!string.IsNullOrEmpty(text)) {
                sequence.AddRaw(new MarkdownTextRun(text));
            }
        } else if (TryParseSimpleCommonMarkInlines(text, options, state, sourceMap, out var simpleSequence)) {
            sequence = simpleSequence;
        } else if (TryParsePlainDoubleAsteriskInlines(text, options, state, sourceMap, out var plainStrongSequence)) {
            sequence = plainStrongSequence;
        } else {
            sequence = ParseInlinesInternal(text, options, state, allowLinks: true, allowImages: true, sourceMap, tableCellHtmlMode: tableCellHtmlMode);
        }

        ApplyGenericAttributesToInlineElements(sequence, options);
        NormalizeInlineSequenceInPlace(sequence, options.InputNormalization);
        ApplyInlineTransformExtensions(sequence, text, options, state);
        return sequence;
    }

    // Built only when an inline extension runs: a local function converted to a delegate would make
    // every ParseInlinesInternal call allocate its locals on the heap.
    private static Func<int, int, bool, bool, InlineSequence> CreateNestedInlineSegmentParser(
        string text,
        MarkdownLoadOptions options,
        MarkdownReaderState? state,
        MarkdownInlineSourceMap? sourceMap,
        InlineHtmlWrapperMatchIndex inlineHtmlWrapperMatches,
        int inlineHtmlWrapperDepth,
        int imageAltDepth,
        TableCellHtmlMode tableCellHtmlMode) {
        return (relativeStart, length, nestedAllowLinks, nestedAllowImages) => {
            if (relativeStart < 0 || length <= 0 || relativeStart >= text.Length) {
                return new InlineSequence();
            }

            var safeLength = Math.Min(length, text.Length - relativeStart);
            if (safeLength <= 0) {
                return new InlineSequence();
            }

            return ParseInlinesInternal(
                text.Substring(relativeStart, safeLength),
                options,
                state,
                nestedAllowLinks,
                nestedAllowImages,
                sourceMap?.Slice(relativeStart, safeLength),
                inlineHtmlWrapperMatches.Slice(relativeStart),
                inlineHtmlWrapperDepth,
                imageAltDepth,
                tableCellHtmlMode);
        };
    }

    private static InlineSequence ParseInlinesInternal(
        string text,
        MarkdownLoadOptions options,
        MarkdownReaderState? state,
        bool allowLinks,
        bool allowImages,
        MarkdownInlineSourceMap? sourceMap = null,
        InlineHtmlWrapperMatchIndex? inlineHtmlWrapperMatches = null,
        int inlineHtmlWrapperDepth = 0,
        int imageAltDepth = 0,
        TableCellHtmlMode tableCellHtmlMode = TableCellHtmlMode.Unrestricted) {
        bool containsPotentialInlineSyntax = ContainsPotentialInlineSyntax(text, options, allowLinks, allowImages);
        var root = new InlineSequence(containsPotentialInlineSyntax ? 8 : 1) {
            AutoSpacing = false
        };
        if (string.IsNullOrEmpty(text)) return root;
        bool captureSyntaxMetadata = state?.CaptureSyntaxTree != false;
        var inlineParserExtensions = BuildEffectiveInlineParserExtensions(options);
        if (sourceMap == null
            && inlineParserExtensions.Count == 0
            && !(options.Abbreviations && state?.Abbreviations.Count > 0)
            && !containsPotentialInlineSyntax
            // A syntax-capturing parse reaches the scanner below with a source map, where an angle
            // autolink parses even with inline HTML off; a semantic parse has to reach it too.
            && (state?.CaptureSyntaxTree != false || text.IndexOf('<') < 0)) {
            root.AddRaw(new MarkdownTextRun(text));
            return root;
        }

        // Without autolinks, abbreviations or parser extensions a text run ends only at characters that
        // FindPlainTextRunEnd searches for.
        bool plainTextScan = inlineParserExtensions.Count == 0
            && !options.Abbreviations
            && (!allowLinks || !(options.AutolinkUrls || options.AutolinkWwwUrls || options.AutolinkBareSchemeUrls || options.AutolinkEmails));
        using var scanIndexScope = InlineScanIndexCache.Enter();
        inlineHtmlWrapperMatches ??= options.InlineHtml
            ? BuildInlineHtmlWrapperMatchIndex(text)
            : InlineHtmlWrapperMatchIndex.Empty;
        using EmphasisClosingRunIndex? emphasisClosingRuns = text.IndexOf('*') >= 0 || text.IndexOf('_') >= 0
            ? EmphasisClosingRunIndex.Build(text, options.CjkFriendlyEmphasis)
            : null;
        using EmphasisClosingRunIndex? standardEmphasisClosingRuns = options.CjkFriendlyEmphasis && text.IndexOf('_') >= 0
            ? EmphasisClosingRunIndex.Build(text, cjkFriendlyEmphasis: false)
            : emphasisClosingRuns;

        // We parse emphasis/strong/strikethrough using a simple stack of open frames so that nesting like
        // "*a **b** c*" behaves intuitively. This is not a full spec implementation, but it's materially
        // more robust than naive IndexOf-based matching.
        // Every parse owns the root frame. Frame stacks are reused per thread; nested label parses
        // take their own while their parent's is in use.
        var stack = RentInlineFrameStack();
        // Created on the first extension probe and shared by the rest of this parse.
        Func<int, int, bool, bool, InlineSequence>? nestedInlineSegmentParser = null;
        stack.Push(new InlineFrame(FrameKind.Root, '\0', 0, root, -1));
        InlineSequence Current() => stack.Peek().Seq;
        MarkdownInlineSourceMap? SliceMap(int start, int length) => sourceMap?.Slice(start, length);
        void AddRawNode(IMarkdownInline node, int start, int length) {
            MarkdownInlineSourceSpans.Set(node, sourceMap?.GetSpan(start, length));
            Current().AddRaw(node);
        }
        void AddCodeSpanNode(string literal, int start, int closingStart, int fenceLength) {
            var node = new CodeSpanInline(literal);
            var contentStart = start + fenceLength;
            var contentLength = closingStart - contentStart;
            if (contentLength > 0) {
                MarkdownInlineMetadataSourceSpans.SetCodeSpanContent(
                    node,
                    sourceMap?.GetSpan(contentStart, contentLength));
            }

            if (captureSyntaxMetadata) {
                var marker = RepeatCharacter('`', fenceLength);
                MarkdownInlineMetadataSourceSpans.SetFormattingMarkers(
                    node,
                    marker,
                    sourceMap?.GetSpan(start, fenceLength),
                    marker,
                    sourceMap?.GetSpan(closingStart, fenceLength));
            }
            AddRawNode(node, start, closingStart + fenceLength - start);
        }
        void AddTextNode(string literal, int start, int length) => AddRawNode(new MarkdownTextRun(literal), start, length);
        // A run of the parsed text itself, which the run reads in place until its Text is needed.
        void AddTextSlice(int start, int length) => AddRawNode(new MarkdownTextRun(text, start, length), start, length);
        void AddEscapedTextNode(char escapedCharacter, int start) {
            string escapedText = CharacterString(escapedCharacter);
            var node = new MarkdownTextRun(escapedText);
            MarkdownInlineMetadataSourceSpans.SetEscapedText(
                node,
                "\\",
                sourceMap?.GetSpan(start, 1),
                escapedText,
                sourceMap?.GetSpan(start + 1, 1));
            AddRawNode(node, start, 2);
        }
        void AddDecodedHtmlEntityNode(string literal, int start, int length) {
            var node = new DecodedHtmlEntityTextRun(literal);
            MarkdownInlineMetadataSourceSpans.SetDecodedEntity(
                node,
                text.Substring(start, length),
                sourceMap?.GetSpan(start, length));
            AddRawNode(node, start, length);
        }
        void AddHardBreakNode(int start, int length) {
            var tokenLiteral = sourceMap?.GetTokenLiteral(start, length);
            if (tokenLiteral == "\n") {
                AddRawNode(new SoftBreakInline(), start, length);
                return;
            }

            var node = new HardBreakInline();
            var isSyntheticSoftBreak = length == 1 && start >= 0 && start < text.Length && text[start] == '\n' && tokenLiteral == null;
            if (!isSyntheticSoftBreak) {
                MarkdownInlineMetadataSourceSpans.SetHardBreakMarker(
                    node,
                    tokenLiteral ?? text.Substring(start, length),
                    sourceMap?.GetSpan(start, length));
                AddRawNode(node, start, length);
                return;
            }

            Current().AddRaw(node);
        }
        void AddFootnoteRefNode(string label, int start, int length) {
            var node = new FootnoteRefInline(label);
            MarkdownInlineMetadataSourceSpans.SetFormattingMarkers(
                node,
                "[^",
                sourceMap?.GetSpan(start, 2),
                "]",
                sourceMap?.GetSpan(start + length - 1, 1));
            AddRawNode(node, start, length);
        }
        void AddAbbreviationNode(MarkdownAbbreviationDefinition definition, int start) {
            var node = new AbbreviationInline(definition.Label, definition.Title);
            MarkdownInlineMetadataSourceSpans.SetAbbreviationParts(
                node,
                sourceMap?.GetSpan(start, definition.Label.Length),
                definition.TitleSourceSpan);
            AddRawNode(node, start, definition.Label.Length);
        }
        void AddAutolinkNode(
            string label,
            string resolvedHref,
            int start,
            int length,
            int targetStart,
            int targetLength,
            bool angleWrapped) {
            var link = new LinkInline(label, resolvedHref, null) {
                // Without spans the writer still needs to know this link was written as an autolink.
                ParsedAsAutolinkWithoutSyntaxTree = !captureSyntaxMetadata
            };
            AddRawNode(link, start, length);
            MarkdownInlineMetadataSourceSpans.SetLinkParts(
                link,
                sourceMap?.GetSpan(targetStart, targetLength),
                null,
                autolinkLiteral: angleWrapped ? null : text.Substring(start, length));

            if (angleWrapped) {
                MarkdownInlineMetadataSourceSpans.SetFormattingMarkers(
                    link,
                    "<",
                    sourceMap?.GetSpan(start, 1),
                    ">",
                    sourceMap?.GetSpan(start + length - 1, 1));
            }
        }
        bool TryConsumeBareAutolinkNode(int start, out int nextPosition) {
            nextPosition = start;
            if (!allowLinks) return false;

            if (options.AutolinkUrls && StartsWithHttp(text, start, options, out int urlEnd)) {
                var url = text.Substring(start, urlEnd - start);
                var resolved = ResolveUrl(url, options);
                if (resolved is null) {
                    AddTextNode(url, start, urlEnd - start);
                } else {
                    AddAutolinkNode(url, resolved!, start, urlEnd - start, start, urlEnd - start, angleWrapped: false);
                }

                nextPosition = urlEnd;
                return true;
            }

            if (options.AutolinkWwwUrls && StartsWithWww(text, start, options, out int wwwEnd)) {
                var label = text.Substring(start, wwwEnd - start);
                var scheme = string.IsNullOrWhiteSpace(options.AutolinkWwwScheme) ? "https://" : options.AutolinkWwwScheme.Trim();
                if (!scheme.EndsWith("://", StringComparison.Ordinal)) scheme = scheme.TrimEnd('/') + "://";
                var href = scheme + label;
                var resolved = ResolveUrl(href, options);
                if (resolved is null) {
                    AddTextNode(label, start, wwwEnd - start);
                } else {
                    AddAutolinkNode(label, resolved!, start, wwwEnd - start, start, wwwEnd - start, angleWrapped: false);
                }

                nextPosition = wwwEnd;
                return true;
            }

            if (options.AutolinkBareSchemeUrls && TryConsumeBareSchemeAutolink(text, start, options, out int schemeEnd, out string schemeLabel, out string schemeHref)) {
                var resolved = ResolveUrl(schemeHref, options);
                if (resolved is null) {
                    AddTextSlice(start, schemeEnd - start);
                } else {
                    AddAutolinkNode(schemeLabel, resolved!, start, schemeEnd - start, start, schemeEnd - start, angleWrapped: false);
                }

                nextPosition = schemeEnd;
                return true;
            }

            if (options.AutolinkEmails && TryConsumePlainEmail(text, start, options, out int emailEnd, out string email)) {
                var href = "mailto:" + email;
                var resolved = ResolveUrl(href, options);
                if (resolved is null) {
                    AddTextNode(email, start, emailEnd - start);
                } else {
                    AddAutolinkNode(email, resolved!, start, emailEnd - start, start, emailEnd - start, angleWrapped: false);
                }

                nextPosition = emailEnd;
                return true;
            }

            return false;
        }
        void AddInlineLinkNode(
            InlineSequence label,
            string resolvedHref,
            string? title,
            int start,
            int length,
            int labelLength,
            int targetStart,
            int targetLength,
            int? titleStart,
            int? titleLength) {
            var link = new LinkInline(label, resolvedHref, title);
            AddRawNode(link, start, length);
            MarkdownInlineMetadataSourceSpans.SetLinkParts(
                link,
                targetLength > 0 ? sourceMap?.GetSpan(targetStart, targetLength) : null,
                titleStart.HasValue && titleLength.HasValue ? sourceMap?.GetSpan(titleStart.Value, titleLength.Value) : null);
            if (captureSyntaxMetadata) {
                MarkdownInlineMetadataSourceSpans.SetFormattingMarkers(
                    link,
                    "[",
                    sourceMap?.GetSpan(start, 1),
                    ")",
                    sourceMap?.GetSpan(start + length - 1, 1),
                    "](",
                    sourceMap?.GetSpan(start + labelLength + 1, 2));
            }
        }
        void AddInlineImageNode(
            string alt,
            string resolvedSource,
            string? title,
            string plainAlt,
            int start,
            int length,
            int altStart,
            int altLength,
            int sourceStart,
            int sourceLength,
            int? titleStart,
            int? titleLength) {
            var image = new ImageInline(alt, resolvedSource, title, plainAlt);
            AddRawNode(image, start, length);
            MarkdownInlineMetadataSourceSpans.SetImageParts(
                image,
                sourceMap?.GetSpan(altStart, altLength),
                sourceMap?.GetSpan(sourceStart, sourceLength),
                titleStart.HasValue && titleLength.HasValue
                    ? sourceMap?.GetSpan(titleStart.Value, titleLength.Value)
                    : null);
            MarkdownInlineMetadataSourceSpans.SetFormattingMarkers(
                image,
                "![",
                sourceMap?.GetSpan(start, 2),
                ")",
                sourceMap?.GetSpan(start + length - 1, 1),
                "](",
                sourceMap?.GetSpan(altStart + altLength, 2));
        }
        void AddReferenceImageNode(
            string alt,
            string resolvedSource,
            string? title,
            string plainAlt,
            int start,
            int length,
            int altStart,
            int altLength,
            MarkdownSourceSpan? sourceSpan,
            MarkdownSourceSpan? titleSpan) {
            var image = new ImageInline(alt, resolvedSource, title, plainAlt);
            AddRawNode(image, start, length);
            MarkdownInlineMetadataSourceSpans.SetImageParts(
                image,
                sourceMap?.GetSpan(altStart, altLength),
                sourceSpan,
                titleSpan);
            int separatorStart = altStart + altLength;
            bool hasSeparator = HasReferenceSeparatorMarker(separatorStart, start, length);
            MarkdownInlineMetadataSourceSpans.SetFormattingMarkers(
                image,
                "![",
                sourceMap?.GetSpan(start, 2),
                "]",
                sourceMap?.GetSpan(start + length - 1, 1),
                hasSeparator ? "][" : null,
                hasSeparator ? sourceMap?.GetSpan(separatorStart, 2) : null);
        }
        void AddReferenceLinkNode(
            InlineSequence label,
            string resolvedHref,
            string? title,
            int start,
            int length,
            int labelLength,
            MarkdownSourceSpan? targetSpan,
            MarkdownSourceSpan? titleSpan) {
            var link = new LinkInline(label, resolvedHref, title);
            AddRawNode(link, start, length);
            MarkdownInlineMetadataSourceSpans.SetLinkParts(link, targetSpan, titleSpan);
            int separatorStart = start + labelLength + 1;
            bool hasSeparator = HasReferenceSeparatorMarker(separatorStart, start, length);
            MarkdownInlineMetadataSourceSpans.SetFormattingMarkers(
                link,
                "[",
                sourceMap?.GetSpan(start, 1),
                "]",
                sourceMap?.GetSpan(start + length - 1, 1),
                hasSeparator ? "][" : null,
                hasSeparator ? sourceMap?.GetSpan(separatorStart, 2) : null);
        }
        bool HasReferenceSeparatorMarker(int separatorStart, int start, int length) =>
            separatorStart + 1 < start + length
            && separatorStart + 1 < text.Length
            && text[separatorStart] == ']'
            && text[separatorStart + 1] == '[';
        int FindLinkedImageOuterSeparatorStart(int start, int length, int targetStart) {
            for (int i = Math.Min(targetStart - 1, start + length - 1); i > start; i--) {
                if (char.IsWhiteSpace(text[i])) {
                    continue;
                }

                return text[i] == '(' && i > start && text[i - 1] == ']' ? i - 1 : -1;
            }

            return -1;
        }
        int pos = 0;
        while (pos < text.Length) {
            root.ReserveForText(pos, text.Length);
            // Hard break signal encoded by paragraph joiner as a bare '\n'
            if (text[pos] == '\n') { AddHardBreakNode(pos, 1); pos++; continue; }
            // HTML-style line breaks in source (commonly used inside table cells): <br>, <br/>, <br />
            if (options.InlineHtml && text[pos] == '<') {
                const string br = "<br>";
                const string brSelf = "<br/>";
                const string brSelfSpaced = "<br />";
                if (text.Length - pos >= br.Length && string.Compare(text, pos, br, 0, br.Length, StringComparison.OrdinalIgnoreCase) == 0) {
                    AddHardBreakNode(pos, br.Length); pos += br.Length; continue;
                }
                if (text.Length - pos >= brSelf.Length && string.Compare(text, pos, brSelf, 0, brSelf.Length, StringComparison.OrdinalIgnoreCase) == 0) {
                    AddHardBreakNode(pos, brSelf.Length); pos += brSelf.Length; continue;
                }
                if (text.Length - pos >= brSelfSpaced.Length && string.Compare(text, pos, brSelfSpaced, 0, brSelfSpaced.Length, StringComparison.OrdinalIgnoreCase) == 0) {
                    AddHardBreakNode(pos, brSelfSpaced.Length); pos += brSelfSpaced.Length; continue;
                }
            }

            if (inlineParserExtensions.Count > 0
                && TryParseInlineExtension(
                    text,
                    pos,
                    options,
                    state,
                    allowLinks,
                    allowImages,
                    sourceMap,
                    inlineParserExtensions,
                    nestedInlineSegmentParser ??= CreateNestedInlineSegmentParser(text, options, state, sourceMap, inlineHtmlWrapperMatches, inlineHtmlWrapperDepth, imageAltDepth, tableCellHtmlMode),
                    out var extensionResult)) {
                AddRawNode(extensionResult.Inline, pos, extensionResult.ConsumedLength);
                pos += extensionResult.ConsumedLength;
                continue;
            }

            if (TryConsumeBareAutolinkNode(pos, out int autolinkEnd)) {
                pos = autolinkEnd;
                continue;
            }

            if (options.Abbreviations
                && TryConsumeAbbreviation(text, pos, state, out var abbreviation)) {
                AddAbbreviationNode(abbreviation, pos);
                pos += abbreviation.Label.Length;
                continue;
            }

            // Backslash escape (CommonMark-ish): only escape punctuation we care about so that Windows paths like
            // "C:\Support\GitHub" keep their backslashes.
            if (text[pos] == '\\') {
                if (pos + 1 < text.Length) {
                    char next = text[pos + 1];
                    if (IsBackslashEscapable(next)) {
                        AddEscapedTextNode(next, pos);
                        pos += 2;
                        continue;
                    }
                }
                AddTextNode("\\", pos, 1);
                pos++;
                continue;
            }

            if (options.InlineHtml && TryConsumeHtmlEntityText(text, pos, out int consumedEntity, out string decodedEntity)) {
                AddDecodedHtmlEntityNode(decodedEntity, pos, consumedEntity);
                pos += consumedEntity;
                continue;
            }

            if (text[pos] == '`') {
                // Support multi-backtick code spans: count fence length and find a matching run
                int fenceLen = 0; int k = pos; while (k < text.Length && text[k] == '`') { fenceLen++; k++; }
                int matchStart = FindClosingBacktickRun(text, k, fenceLen);
                if (matchStart >= 0) {
                    int contentStart = pos + fenceLen;
                    int contentLen = matchStart - contentStart;
                    if (contentLen < 0) contentLen = 0;
                    var inner = text.Substring(contentStart, contentLen);
                    inner = NormalizeCodeSpanContent(inner);
                    AddCodeSpanNode(inner, pos, matchStart, fenceLen);
                    pos = matchStart + fenceLen; continue;
                }

                if (fenceLen > 1) {
                    AddTextNode(RepeatCharacter('`', fenceLen), pos, fenceLen);
                    pos += fenceLen;
                    continue;
                }
            }

            // Footnote ref [^id] should be recognized before generic link parsing
            if (options.Footnotes && text[pos] == '[' && pos + 2 < text.Length && text[pos + 1] == '^') {
                int rb = text.IndexOf(']', pos + 2);
                if (rb > pos + 2) { var lab = text.Substring(pos + 2, rb - (pos + 2)); AddFootnoteRefNode(lab, pos, rb + 1 - pos); pos = rb + 1; continue; }
            }

            if (allowImages && TryParseImageLink(
                text,
                pos,
                sourceMap,
                out int consumed,
                out var alt2,
                out var img2,
                out var imgTitle2,
                out var href2,
                out var hrefTitle2,
                out int altStart2,
                out int altLength2,
                out int imgStart2,
                out int imgLength2,
                out int? imgTitleStart2,
                out int? imgTitleLength2,
                out int imageLinkHrefStart,
                out int imageLinkHrefLength,
                out int? imageLinkHrefTitleStart,
                out int? imageLinkHrefTitleLength,
                inlineHtmlWrapperMatches)) {
                if (allowLinks && allowImages) {
                    var imgResolved = ResolveImageUrl(img2, options);
                    var hrefResolved = ResolveUrl(href2, options);
                    if (imgResolved is null || hrefResolved is null) {
                        // Unsafe URLs: keep content as plain text instead of a clickable linked image.
                        AddTextNode(string.IsNullOrEmpty(alt2) ? "image" : ExtractImageAltPlainText(alt2, options, state, imageAltDepth), pos, consumed);
                    } else {
                        var plainAlt2 = ExtractImageAltPlainText(alt2, options, state, imageAltDepth);
                        var imageLink = new ImageLinkInline(alt2, imgResolved!, hrefResolved!, imgTitle2, hrefTitle2, plainAlt2);
                        AddRawNode(imageLink, pos, consumed);
                        int outerSeparatorStart = FindLinkedImageOuterSeparatorStart(pos, consumed, imageLinkHrefStart);
                        MarkdownInlineMetadataSourceSpans.SetImageLinkParts(
                            imageLink,
                            sourceMap?.GetSpan(altStart2, altLength2),
                            sourceMap?.GetSpan(imgStart2, imgLength2),
                            imgTitleStart2.HasValue && imgTitleLength2.HasValue
                                ? sourceMap?.GetSpan(imgTitleStart2.Value, imgTitleLength2.Value)
                                : null,
                            sourceMap?.GetSpan(imageLinkHrefStart, imageLinkHrefLength),
                            imageLinkHrefTitleStart.HasValue && imageLinkHrefTitleLength.HasValue
                                ? sourceMap?.GetSpan(imageLinkHrefTitleStart.Value, imageLinkHrefTitleLength.Value)
                                : null);
                        MarkdownInlineMetadataSourceSpans.SetFormattingMarkers(
                            imageLink,
                            "[",
                            sourceMap?.GetSpan(pos, 1),
                            ")",
                            sourceMap?.GetSpan(pos + consumed - 1, 1),
                            outerSeparatorStart >= 0 ? "](" : null,
                            outerSeparatorStart >= 0 ? sourceMap?.GetSpan(outerSeparatorStart, 2) : null);
                    }
                    pos += consumed; continue;
                }
            }

            if (text[pos] == '!') {
                if (allowImages) {
                    if (options.Footnotes
                        && pos + 3 < text.Length
                        && text[pos + 1] == '['
                        && text[pos + 2] == '^') {
                        AddTextNode("!", pos, 1);
                        pos++;
                        continue;
                    }

                    // Reference-style image: ![alt][label], ![alt][], or shortcut ![label]
                    if (state != null && TryParseReferenceImage(
                        text,
                        pos,
                        out int consumedRefImg,
                        out var altRef,
                        out var refLabel,
                        out int altRefStart,
                        out int altRefLength,
                        inlineHtmlWrapperMatches)) {
                        var key = NormalizeReferenceLabel(refLabel);
                        if (state.LinkRefs.TryGetValue(key, out var defImg)) {
                            var resolved = ResolveImageUrl(defImg.Url, options);
                            if (resolved is null) {
                                AddTextNode(string.IsNullOrEmpty(altRef) ? "image" : ExtractImageAltPlainText(altRef, options, state, imageAltDepth), pos, consumedRefImg);
                            } else {
                                var plainAltRef = ExtractImageAltPlainText(altRef, options, state, imageAltDepth);
                                AddReferenceImageNode(
                                    altRef,
                                    resolved!,
                                    defImg.Title,
                                    plainAltRef,
                                    pos,
                                    consumedRefImg,
                                    altRefStart,
                                    altRefLength,
                                    defImg.UrlSourceSpan,
                                    defImg.TitleSourceSpan);
                            }
                        } else {
                            // Preserve literal syntax when the definition is missing.
                            AddTextSlice(pos, consumedRefImg);
                        }
                        pos += consumedRefImg; continue;
                    }

                    // Inline image: ![alt](src "title")
                    if (TryParseInlineImage(
                        text,
                        pos,
                        sourceMap,
                        out int consumedImg,
                        out var altImg,
                        out var srcImg,
                        out var titleImg,
                        out int altStartImg,
                        out int altLengthImg,
                        out int srcStartImg,
                        out int srcLengthImg,
                        out int? titleStartImg,
                        out int? titleLengthImg,
                        inlineHtmlWrapperMatches)) {
                        var srcResolved = ResolveImageUrl(srcImg, options);
                        if (srcResolved is null) {
                            AddTextNode(string.IsNullOrEmpty(altImg) ? "image" : ExtractImageAltPlainText(altImg, options, state, imageAltDepth), pos, consumedImg);
                        } else {
                            var plainAltImg = ExtractImageAltPlainText(altImg, options, state, imageAltDepth);
                            AddInlineImageNode(
                                altImg,
                                srcResolved!,
                                titleImg,
                                plainAltImg,
                                pos,
                                consumedImg,
                                altStartImg,
                                altLengthImg,
                                srcStartImg,
                                srcLengthImg,
                                titleStartImg,
                                titleLengthImg);
                        }
                        pos += consumedImg; continue;
                    }

                    if (TryConsumeLiteralInlineImage(text, pos, out int literalImageLength, inlineHtmlWrapperMatches)) {
                        AddTextSlice(pos, literalImageLength);
                        pos += literalImageLength; continue;
                    }
                }

                // If image parsing does not match, keep the punctuation literal and let the next
                // iteration re-evaluate the following '[' token as a link or footnote reference.
                AddTextNode("!", pos, 1);
                pos++;
                continue;
            }

            // Angle-bracket autolinks: <https://example.com>, <mailto:user@example.com>, <tel:+123>, <user@example.com>
            if (text[pos] == '<' && TryParseAngleAutolink(text, pos, out int consumedAngle, out var labelAngle, out var hrefAngle)) {
                var resolved = ResolveUrl(hrefAngle, options);
                if (!allowLinks || resolved is null) {
                    AddTextSlice(pos, consumedAngle);
                } else {
                    AddAutolinkNode(
                        labelAngle,
                        resolved!,
                        pos,
                        consumedAngle,
                        pos + 1,
                        Math.Max(0, consumedAngle - 2),
                        angleWrapped: true);
                }
                pos += consumedAngle;
                continue;
            }
            if (text[pos] == '[') {
                if (allowLinks) {
                    if (TryParseLink(text, pos, options, sourceMap, state, out int consumed2, out var label2, out var href3, out var title2, out int hrefStart2, out int hrefLength2, out int? titleStart2, out int? titleLength2, inlineHtmlWrapperMatches)) {
                        var labelSeq = ParseInlinesInternal(label2, options, state, allowLinks: false, allowImages, SliceMap(pos + 1, label2.Length), inlineHtmlWrapperMatches.Slice(pos + 1), inlineHtmlWrapperDepth, imageAltDepth, tableCellHtmlMode);

                        // Allow empty href: commonly used as placeholder or to be filled by the host.
                        if (string.IsNullOrWhiteSpace(href3)) {
                            AddInlineLinkNode(labelSeq, string.Empty, title2, pos, consumed2, label2.Length, hrefStart2, hrefLength2, titleStart2, titleLength2);
                        } else {
                            var hrefResolved = ResolveUrl(href3, options);
                            if (hrefResolved is null) {
                                // Unsafe URLs: keep the label as plain inline content instead of producing an <a href="...">.
                                AddNodes(Current(), labelSeq);
                            } else {
                                AddInlineLinkNode(labelSeq, hrefResolved!, title2, pos, consumed2, label2.Length, hrefStart2, hrefLength2, titleStart2, titleLength2);
                            }
                        }
                        pos += consumed2; continue;
                    }

                    if (state != null && TryParseCollapsedRef(text, pos, options, out int consumedC, out var lbl2, inlineHtmlWrapperMatches)) {
                        var key = NormalizeReferenceLabel(lbl2);
                        if (ContainsResolvedLinkInLabel(text, pos + 1, pos + 1 + lbl2.Length, options, state, inlineHtmlWrapperMatches)) {
                            AddTextNode("[", pos, 1);
                            pos++;
                            continue;
                        }

                        var labelSeq = ParseInlinesInternal(lbl2, options, state, allowLinks: false, allowImages, SliceMap(pos + 1, lbl2.Length), inlineHtmlWrapperMatches.Slice(pos + 1), inlineHtmlWrapperDepth, imageAltDepth, tableCellHtmlMode);
                        if (state.LinkRefs.TryGetValue(key, out var def2)) {
                            var resolved = ResolveUrl(def2.Url, options);
                            if (resolved is null) {
                                AddNodes(Current(), labelSeq);
                            } else {
                                AddReferenceLinkNode(labelSeq, resolved!, def2.Title, pos, consumedC, lbl2.Length, def2.UrlSourceSpan, def2.TitleSourceSpan);
                            }
                            pos += consumedC; continue;
                        }

                        AddTextSlice(pos, consumedC);
                        pos += consumedC; continue;
                    }
                    if (state != null && TryParseRefLink(text, pos, options, out int consumedR, out int lblLength, out var refLabel, inlineHtmlWrapperMatches)) {
                        var key = NormalizeReferenceLabel(refLabel);
                        if (ContainsResolvedLinkInLabel(text, pos + 1, pos + 1 + lblLength, options, state, inlineHtmlWrapperMatches)) {
                            AddTextNode("[", pos, 1);
                            pos++;
                            continue;
                        }

                        var lbl = text.Substring(pos + 1, lblLength);

                        var labelSeq = ParseInlinesInternal(lbl, options, state, allowLinks: false, allowImages, SliceMap(pos + 1, lbl.Length), inlineHtmlWrapperMatches.Slice(pos + 1), inlineHtmlWrapperDepth, imageAltDepth, tableCellHtmlMode);
                        if (state.LinkRefs.TryGetValue(key, out var def)) {
                            var resolved = ResolveUrl(def.Url, options);
                            if (resolved is null) {
                                AddNodes(Current(), labelSeq);
                            } else {
                                AddReferenceLinkNode(labelSeq, resolved!, def.Title, pos, consumedR, lbl.Length, def.UrlSourceSpan, def.TitleSourceSpan);
                            }
                            pos += consumedR; continue;
                        }
                    }
                    if (state != null && TryParseShortcutRef(text, pos, options, out int consumedS, out var lbl3, inlineHtmlWrapperMatches)) {
                        var key = NormalizeReferenceLabel(lbl3);
                        if (ContainsResolvedLinkInLabel(text, pos + 1, pos + 1 + lbl3.Length, options, state, inlineHtmlWrapperMatches)) {
                            AddTextNode("[", pos, 1);
                            pos++;
                            continue;
                        }

                        var labelSeq = ParseInlinesInternal(lbl3, options, state, allowLinks: false, allowImages, SliceMap(pos + 1, lbl3.Length), inlineHtmlWrapperMatches.Slice(pos + 1), inlineHtmlWrapperDepth, imageAltDepth, tableCellHtmlMode);
                        if (state.LinkRefs.TryGetValue(key, out var def3)) {
                            var resolved = ResolveUrl(def3.Url, options);
                            if (resolved is null) {
                                AddNodes(Current(), labelSeq);
                            } else {
                                AddReferenceLinkNode(labelSeq, resolved!, def3.Title, pos, consumedS, lbl3.Length, def3.UrlSourceSpan, def3.TitleSourceSpan);
                            }
                            pos += consumedS; continue;
                        }

                        if (options.Abbreviations && ContainsAbbreviationCandidate(lbl3, state)) {
                            AddTextNode("[", pos, 1);
                            pos++;
                            continue;
                        }

                        if (stack.Count > 1 || ContainsBackslashEscapableCharacter(lbl3)) {
                            AddTextNode("[", pos, 1);
                            pos++;
                            continue;
                        }

                        AddTextSlice(pos, consumedS);
                        pos += consumedS;
                        continue;
                    }
                }
            }

            // Emphasis / strong / strike / highlight / inserted / superscript / subscript using delimiter-run rules + an open-frame stack.
            if (text[pos] == '*' || text[pos] == '_' || text[pos] == '~' || text[pos] == '=' || text[pos] == '+' || text[pos] == '^') {
                char marker = text[pos];
                int runLen = 1;
                while (pos + runLen < text.Length && text[pos + runLen] == marker) runLen++;

                if ((marker == '=' && !options.Highlight)
                    || (marker == '+' && !options.Inserted)
                    || (marker == '^' && !options.Superscript)) {
                    AddTextNode(RepeatCharacter(marker, runLen), pos, runLen);
                    pos += runLen;
                    continue;
                }

                bool splitDoubleRunIntoDualItalic = ShouldSplitDoubleRunIntoDualItalic(text, pos, marker, runLen, stack, options.CjkFriendlyEmphasis, emphasisClosingRuns);

                if (ShouldTreatDelimiterRunAsLiteral(text, pos, marker, runLen, stack, splitDoubleRunIntoDualItalic, options.CjkFriendlyEmphasis, emphasisClosingRuns, out int literalRunLength)) {
                    AddTextNode(RepeatCharacter(marker, literalRunLength), pos, literalRunLength);
                    pos += literalRunLength;
                    continue;
                }

                if (ShouldTreatSingleMarkerAsLiteralInsideBold(text, pos, marker, runLen, stack, options.CjkFriendlyEmphasis, emphasisClosingRuns)) {
                    AddTextNode(CharacterString(marker), pos, 1);
                    pos++;
                    continue;
                }

                // "==" and "++" always require a double delimiter. "~" can mean Markdig subscript or cmark-gfm single-tilde strike.
                if ((marker == '=' || marker == '+') && runLen < 2) {
                    AddTextNode(CharacterString(marker), pos, 1);
                    pos++;
                    continue;
                }

                if (marker == '+' && runLen > 2) {
                    AddTextNode(RepeatCharacter(marker, runLen), pos, runLen);
                    pos += runLen;
                    continue;
                }

                if (marker == '~' && runLen < (options.SingleTildeStrikethrough || options.Subscript ? 1 : 2)) {
                    AddTextNode(CharacterString(marker), pos, 1);
                    pos++;
                    continue;
                }

                // cmark-gfm strikethrough recognizes one- and two-tilde delimiter runs.
                // Longer runs such as "~~~three~~~" and "~~~~~one~~~~~" remain literal.
                if (marker == '~' && runLen > 2) {
                    AddTextNode(RepeatCharacter(marker, runLen), pos, runLen);
                    pos += runLen;
                    continue;
                }

                GetDelimiterFlags(text, pos, marker, runLen, options.CjkFriendlyEmphasis, out bool canOpen, out bool canClose);

                // An opener with no compatible future closing run can never produce
                // semantic emphasis. Preserve it as literal text without allocating a
                // frame that would only be unwound at the end of the inline sequence.
                if (canOpen
                    && !canClose
                    && marker is '*' or '_'
                    && emphasisClosingRuns?.FindFirstRun(pos + runLen, marker) < 0) {
                    AddTextNode(RepeatCharacter(marker, runLen), pos, runLen);
                    pos += runLen;
                    continue;
                }

                if (ShouldTreatMixedSingleMarkerAsLiteral(text, pos, marker, runLen, canOpen, canClose, stack, emphasisClosingRuns)) {
                    AddTextNode(CharacterString(marker), pos, 1);
                    pos++;
                    continue;
                }

                if (ShouldTreatOppositeMarkerBeforeOuterCloseAsLiteral(text, pos, marker, runLen, stack, options.CjkFriendlyEmphasis)) {
                    AddTextNode(RepeatCharacter(marker, runLen), pos, runLen);
                    pos += runLen;
                    continue;
                }

                int remaining = runLen;
                if (canClose) {
                    while (remaining > 0) {
                        if (TryRebalanceParentBoldWithInnerItalicIntoDualItalic(text, pos, stack, marker, remaining, options.CjkFriendlyEmphasis, emphasisClosingRuns, out int dualItalicRebalanced)) {
                            remaining -= dualItalicRebalanced;
                            continue;
                        }

                        if (!TryRebalanceLeadingBoldInsideItalic(stack, marker, remaining, out int rebalanced)) break;
                        remaining -= rebalanced;
                    }
                }

                bool preferInnerBold = ShouldPreferInnerBold(stack, marker, remaining, canOpen, canClose);
                bool splitDoubleUnderscoreOpener = ShouldSplitDoubleUnderscoreToLiteralAndItalic(text, pos, remaining, canOpen, canClose, standardEmphasisClosingRuns);
                bool splitDoubleRunIntoRootDualItalic = ShouldSplitDoubleRunIntoRootDualItalic(text, pos, marker, remaining, canOpen, canClose, stack, emphasisClosingRuns);
                int literalPrefixForOddCloser = GetLiteralPrefixLengthForOddCloser(text, pos, marker, remaining, canOpen, canClose, emphasisClosingRuns);

                if (canClose && !preferInnerBold) {
                    while (remaining > 0) {
                        var closingIndex = pos + (runLen - remaining);
                        if (!TryCloseFrame(stack, marker, remaining, sourceMap, closingIndex, out int consumedClose)) break;
                        remaining -= consumedClose;
                    }
                }

                if (canOpen) {
                    if (splitDoubleRunIntoDualItalic || splitDoubleRunIntoRootDualItalic) {
                        stack.Push(new InlineFrame(FrameKind.Italic, marker, 1, new InlineSequence(4) { AutoSpacing = false }, pos));
                        stack.Push(new InlineFrame(FrameKind.Italic, marker, 1, new InlineSequence(4) { AutoSpacing = false }, pos + 1));
                        remaining -= 2;
                    }
                    else if (preferInnerBold) {
                        stack.Push(new InlineFrame(FrameKind.Bold, marker, 2, new InlineSequence(4) { AutoSpacing = false }, pos));
                        remaining -= 2;
                    }

                    if (splitDoubleUnderscoreOpener && !splitDoubleRunIntoDualItalic && !splitDoubleRunIntoRootDualItalic) {
                        AddTextNode("_", pos, 1);
                        stack.Push(new InlineFrame(FrameKind.Italic, marker, 1, new InlineSequence(4) { AutoSpacing = false }, pos + 1));
                        remaining -= 2;
                    }
                    else if (literalPrefixForOddCloser > 0 && !splitDoubleRunIntoDualItalic && !splitDoubleRunIntoRootDualItalic) {
                        AddTextNode(RepeatCharacter(marker, literalPrefixForOddCloser), pos, literalPrefixForOddCloser);
                        remaining -= literalPrefixForOddCloser;
                    }

                    while (remaining > 0) {
                        if (marker == '~') {
                            if (options.Subscript && !options.SingleTildeStrikethrough && remaining == 1) {
                                stack.Push(new InlineFrame(FrameKind.Subscript, marker, 1, new InlineSequence(4) { AutoSpacing = false }, pos + (runLen - remaining)));
                                remaining -= 1;
                                continue;
                            }

                            int strikeDelimiterLength = remaining >= 2 ? 2 : (options.SingleTildeStrikethrough ? 1 : 2);
                            if (remaining >= strikeDelimiterLength) {
                                stack.Push(new InlineFrame(FrameKind.Strike, marker, strikeDelimiterLength, new InlineSequence(4) { AutoSpacing = false }, pos + (runLen - remaining)));
                                remaining -= strikeDelimiterLength;
                                continue;
                            }
                            break;
                        }

                        if (marker == '=') {
                            if (remaining >= 2) {
                                stack.Push(new InlineFrame(FrameKind.Highlight, marker, 2, new InlineSequence(4) { AutoSpacing = false }, pos + (runLen - remaining)));
                                remaining -= 2;
                                continue;
                            }
                            break;
                        }

                        if (marker == '+') {
                            if (remaining >= 2) {
                                stack.Push(new InlineFrame(FrameKind.Inserted, marker, 2, new InlineSequence(4) { AutoSpacing = false }, pos + (runLen - remaining)));
                                remaining -= 2;
                                continue;
                            }
                            break;
                        }

                        if (marker == '^') {
                            stack.Push(new InlineFrame(FrameKind.Superscript, marker, 1, new InlineSequence(4) { AutoSpacing = false }, pos + (runLen - remaining)));
                            remaining -= 1;
                            continue;
                        }

                        if (remaining >= 2) {
                            stack.Push(new InlineFrame(FrameKind.Bold, marker, 2, new InlineSequence(4) { AutoSpacing = false }, pos + (runLen - remaining)));
                            remaining -= 2;
                            continue;
                        }

                        stack.Push(new InlineFrame(FrameKind.Italic, marker, 1, new InlineSequence(4) { AutoSpacing = false }, pos + (runLen - remaining)));
                        remaining -= 1;
                    }
                }

                if (remaining > 0) {
                    AddTextNode(RepeatCharacter(marker, remaining), pos + (runLen - remaining), remaining);
                }

                pos += runLen;
                continue;
            }

            if (options.InlineHtml && text[pos] == '<') {
                if ((tableCellHtmlMode != TableCellHtmlMode.Builder || TableBlock.TryConsumeSupportedInlineFormattingTag(text, pos, out _))
                    && TryParseSupportedInlineHtmlTag(text, pos, options, state, sourceMap, allowLinks, allowImages, inlineHtmlWrapperMatches, inlineHtmlWrapperDepth, tableCellHtmlMode, out int consumedHtmlTag, out var htmlNode)) {
                    AddRawNode(htmlNode, pos, consumedHtmlTag);
                    pos += consumedHtmlTag;
                    continue;
                }

                if (TryConsumeRawInlineHtmlTag(text, pos, sourceMap, out int consumedRawHtmlTag, out string rawInlineHtml)
                    && IsTableCellInlineHtmlAllowed(rawInlineHtml, tableCellHtmlMode)) {
                    AddRawNode(new HtmlRawInline(rawInlineHtml) { AppliesGitHubHtmlTagFilter = options.GitHubHtmlTagFilter }, pos, consumedRawHtmlTag);
                    pos += consumedRawHtmlTag;
                    continue;
                }
            }

            // Footnote ref [^id]
            if (options.Footnotes && text[pos] == '[' && pos + 2 < text.Length && text[pos + 1] == '^') {
                int rb = text.IndexOf(']', pos + 2);
                if (rb > pos + 2) { var lab = text.Substring(pos + 2, rb - (pos + 2)); AddFootnoteRefNode(lab, pos, rb + 1 - pos); pos = rb + 1; continue; }
            }

            int start = pos; pos++;
            if (plainTextScan) {
                pos = FindPlainTextRunEnd(text, pos, options.InlineHtml, allowLinks, allowImages);
                AddTextSlice(start, pos - start);
                continue;
            }

            while (pos < text.Length && !IsPotentialInlineStart(text[pos], options.InlineHtml, allowLinks, allowImages)) {
                // Ensure our explicit inline handlers see these characters.
                if (text[pos] == '\n') break;
                if (text[pos] == '\\' && pos + 1 < text.Length && IsBackslashEscapable(text[pos + 1])) break;
                if (text[pos] == '&' && TryConsumeHtmlEntityText(text, pos, out _, out _)) break;
                if (text[pos] == '<' && IsAngleAutolinkStart(text, pos)) break;
                if (allowLinks && options.AutolinkUrls && (text[pos] == 'h' || text[pos] == 'H') && StartsWithHttp(text, pos, options, out _)) break;
                if (allowLinks && options.AutolinkWwwUrls && (text[pos] == 'w' || text[pos] == 'W') && StartsWithWww(text, pos, options, out _)) break;
                if (allowLinks && options.AutolinkBareSchemeUrls && IsBareSchemeAutolinkStartCandidate(text[pos]) && TryConsumeBareSchemeAutolink(text, pos, options, out _, out _, out _)) break;
                if (allowLinks && options.AutolinkEmails && IsEmailStartChar(text[pos]) && TryConsumePlainEmail(text, pos, options, out _, out _)) break;
                if (options.Abbreviations && TryConsumeAbbreviation(text, pos, state, out _)) break;
                if (inlineParserExtensions.Count > 0
                    && TryParseInlineExtension(
                        text,
                        pos,
                        options,
                        state,
                        allowLinks,
                        allowImages,
                        sourceMap,
                        inlineParserExtensions,
                        nestedInlineSegmentParser ??= CreateNestedInlineSegmentParser(text, options, state, sourceMap, inlineHtmlWrapperMatches, inlineHtmlWrapperDepth, imageAltDepth, tableCellHtmlMode),
                        out _)) break;
                pos++;
            }
            AddTextSlice(start, pos - start);
        }

        // Unwind any unclosed emphasis frames: treat their markers as literal text.
        while (stack.Count > 1) {
            var f = stack.Pop();
            var parent = stack.Peek().Seq;
            var markerNode = new MarkdownTextRun(RepeatCharacter(f.Marker, f.OpenLen));
            MarkdownInlineSourceSpans.Set(markerNode, sourceMap?.GetSpan(f.OpenIndex, f.OpenLen));
            parent.AddRaw(markerNode);
            AddNodes(parent, f.Seq);
        }

        // Link labels and inline HTML wrappers are parsed here too, so their depth is checked
        // before a parent derives text from them.
        EnsureInlineNestingDepthAvailable(root, options);
        ReturnInlineFrameStack(stack);
        return root;
    }

    // The open emphasis frames of one inline parse.
    private sealed class InlineFrameStack {
        private InlineFrame[] _items = new InlineFrame[4];
        private int _count;

        public int Count => _count;

        internal int Capacity => _items.Length;

        public void Push(InlineFrame frame) {
            if (_count == _items.Length) {
                Array.Resize(ref _items, _items.Length * 2);
            }

            _items[_count++] = frame;
        }

        public InlineFrame Peek() {
            if (_count == 0) {
                throw new InvalidOperationException("Stack empty.");
            }

            return _items[_count - 1];
        }

        public InlineFrame Pop() {
            if (_count == 0) {
                throw new InvalidOperationException("Stack empty.");
            }

            InlineFrame frame = _items[--_count];
            _items[_count] = default;
            return frame;
        }

        public void Clear() {
            Array.Clear(_items, 0, _count);
            _count = 0;
        }
    }

    private const int InlineFrameStackPoolSize = 4;
    private const int MaximumRetainedInlineFrames = 64;
    [ThreadStatic] private static InlineFrameStack?[]? t_inlineFrameStacks;

    private static InlineFrameStack RentInlineFrameStack() {
        var pool = t_inlineFrameStacks;
        if (pool != null) {
            for (int i = 0; i < pool.Length; i++) {
                var pooled = pool[i];
                if (pooled != null) {
                    pool[i] = null;
                    return pooled;
                }
            }
        }

        return new InlineFrameStack();
    }

    private static void ReturnInlineFrameStack(InlineFrameStack stack) {
        // A stack that grew for deeply nested input is left to the collector.
        if (stack.Capacity > MaximumRetainedInlineFrames) {
            return;
        }

        stack.Clear();
        var pool = t_inlineFrameStacks ??= new InlineFrameStack?[InlineFrameStackPoolSize];
        for (int i = 0; i < pool.Length; i++) {
            if (pool[i] == null) {
                pool[i] = stack;
                return;
            }
        }
    }

    private static void ApplyGenericAttributesToInlineElements(InlineSequence? sequence, MarkdownLoadOptions options) {
        if (sequence == null || options?.GenericAttributes != true || sequence.NodeCount == 0) {
            return;
        }

        var rewritten = new List<IMarkdownInline>(sequence.NodeCount);
        for (int i = 0; i < sequence.NodeCount; i++) {
            var current = sequence.NodeAt(i);
            ApplyGenericAttributesToNestedInlines(current, options);

            if (IsGenericAttributeInlineTarget(current)
                && TryConsumeGenericAttributesFromFollowingTextRuns(
                    sequence.Nodes,
                    i + 1,
                    out var remainingText,
                    out var remainingTextSpan,
                    out var attributes,
                    out var attributeSourceText,
                    out var attributeSpan,
                    out var consumedTextRuns)) {
                if (current is MarkdownObject markdownObject) {
                    markdownObject.SetAttributes(attributes);
                    MarkdownGenericAttributeSourceSpans.Set(markdownObject, attributeSourceText, attributeSpan);
                }

                rewritten.Add(current);
                if (!string.IsNullOrEmpty(remainingText)) {
                    var remainingRun = new MarkdownTextRun(remainingText);
                    MarkdownInlineSourceSpans.Set(remainingRun, remainingTextSpan);
                    rewritten.Add(remainingRun);
                }

                i += consumedTextRuns;
                continue;
            }

            if (IsGenericAttributeInlineDiscardTarget(current)
                && TryConsumeGenericAttributesFromFollowingTextRuns(
                    sequence.Nodes,
                    i + 1,
                    out var discardRemainingText,
                    out var discardRemainingTextSpan,
                    out _,
                    out _,
                    out _,
                    out var discardConsumedTextRuns)) {
                rewritten.Add(current);
                if (!string.IsNullOrEmpty(discardRemainingText)) {
                    var remainingRun = new MarkdownTextRun(discardRemainingText);
                    MarkdownInlineSourceSpans.Set(remainingRun, discardRemainingTextSpan);
                    rewritten.Add(remainingRun);
                }

                i += discardConsumedTextRuns;
                continue;
            }

            rewritten.Add(current);
        }

        sequence.ReplaceItems(rewritten);
    }

    private static bool TryConsumeGenericAttributesFromFollowingTextRuns(
        IReadOnlyList<IMarkdownInline> nodes,
        int startIndex,
        out string remainingText,
        out MarkdownSourceSpan? remainingTextSpan,
        out MarkdownAttributeSet attributes,
        out string attributeSourceText,
        out MarkdownSourceSpan? attributeSpan,
        out int consumedTextRuns) {
        remainingText = string.Empty;
        remainingTextSpan = null;
        attributes = MarkdownAttributeSet.Empty;
        attributeSourceText = string.Empty;
        attributeSpan = null;
        consumedTextRuns = 0;

        if (nodes == null || startIndex < 0 || startIndex >= nodes.Count || nodes[startIndex] is not MarkdownTextRun first || string.IsNullOrEmpty(first.Text) || first.Text[0] != '{') {
            return false;
        }

        var combined = new StringBuilder(GetTextRunSourceText(first));
        consumedTextRuns = 1;
        for (int i = startIndex + 1; i < nodes.Count; i++) {
            if (nodes[i] is not MarkdownTextRun textRun) {
                break;
            }

            combined.Append(GetTextRunSourceText(textRun));
            consumedTextRuns++;
        }

        if (MarkdownGenericAttributeParser.TryConsumeLeadingAttributeBlock(
            combined.ToString(),
            out remainingText,
            out attributes,
            out var consumedLength)) {
            attributeSourceText = combined.ToString().Substring(0, consumedLength);
            attributeSpan = ResolveGenericAttributeSpan(nodes, startIndex, consumedTextRuns, consumedLength);
            remainingTextSpan = ResolveGenericAttributeRemainingTextSpan(nodes, startIndex, consumedTextRuns, consumedLength);
            return true;
        }

        remainingText = string.Empty;
        remainingTextSpan = null;
        attributes = MarkdownAttributeSet.Empty;
        attributeSourceText = string.Empty;
        attributeSpan = null;
        consumedTextRuns = 0;
        return false;
    }

    private static string GetTextRunSourceText(MarkdownTextRun textRun) {
        if (textRun == null) {
            return string.Empty;
        }

        var escapeMarker = MarkdownInlineMetadataSourceSpans.GetEscapeMarker(textRun);
        var escapedCharacter = MarkdownInlineMetadataSourceSpans.GetEscapedCharacter(textRun);
        if (!string.IsNullOrEmpty(escapeMarker) && !string.IsNullOrEmpty(escapedCharacter)) {
            return escapeMarker + escapedCharacter;
        }

        return textRun.Text ?? string.Empty;
    }

    private static MarkdownSourceSpan? ResolveGenericAttributeRemainingTextSpan(
        IReadOnlyList<IMarkdownInline> nodes,
        int startIndex,
        int consumedTextRuns,
        int consumedLength) {
        if (nodes == null || consumedTextRuns <= 0 || consumedLength < 0) {
            return null;
        }

        var combinedLength = 0;
        for (int i = 0; i < consumedTextRuns && startIndex + i < nodes.Count; i++) {
            if (nodes[startIndex + i] is not MarkdownTextRun textRun || string.IsNullOrEmpty(textRun.Text)) {
                break;
            }

            combinedLength += GetTextRunSourceText(textRun).Length;
        }

        if (consumedLength >= combinedLength) {
            return null;
        }

        MarkdownSourceSpan? firstSpan = null;
        MarkdownSourceSpan? lastSpan = null;
        var runStart = 0;
        for (int i = 0; i < consumedTextRuns && startIndex + i < nodes.Count; i++) {
            if (nodes[startIndex + i] is not MarkdownTextRun textRun || string.IsNullOrEmpty(textRun.Text)) {
                break;
            }

            var runSourceText = GetTextRunSourceText(textRun);
            var runEnd = runStart + runSourceText.Length;
            if (runEnd <= consumedLength) {
                runStart = runEnd;
                continue;
            }

            var textRunSpan = MarkdownInlineSourceSpans.Get(textRun);
            if (!textRunSpan.HasValue) {
                return null;
            }

            var startInRun = Math.Max(0, consumedLength - runStart);
            var segmentLength = runSourceText.Length - startInRun;
            var segmentSpan = startInRun == 0 && segmentLength == runSourceText.Length
                ? textRunSpan
                : SliceSourceSpan(textRunSpan, runSourceText, startInRun, segmentLength);
            if (!segmentSpan.HasValue) {
                return null;
            }

            firstSpan ??= segmentSpan;
            lastSpan = segmentSpan;
            runStart = runEnd;
        }

        if (!firstSpan.HasValue || !lastSpan.HasValue) {
            return null;
        }

        return new MarkdownSourceSpan(
            firstSpan.Value.StartLine,
            firstSpan.Value.StartColumn ?? 1,
            lastSpan.Value.EndLine,
            lastSpan.Value.EndColumn ?? (lastSpan.Value.StartColumn ?? 1),
            firstSpan.Value.StartOffset,
            lastSpan.Value.EndOffset);
    }

    private static MarkdownSourceSpan? ResolveGenericAttributeSpan(
        IReadOnlyList<IMarkdownInline> nodes,
        int startIndex,
        int consumedTextRuns,
        int consumedLength) {
        if (nodes == null || consumedTextRuns <= 0 || consumedLength <= 0) {
            return null;
        }

        MarkdownSourceSpan? firstSpan = null;
        MarkdownSourceSpan? lastSpan = null;
        var remaining = consumedLength;
        for (int i = 0; i < consumedTextRuns && startIndex + i < nodes.Count && remaining > 0; i++) {
            if (nodes[startIndex + i] is not MarkdownTextRun textRun || string.IsNullOrEmpty(textRun.Text)) {
                break;
            }

            var textRunSpan = MarkdownInlineSourceSpans.Get(textRun);
            if (!textRunSpan.HasValue) {
                return null;
            }

            var runSourceText = GetTextRunSourceText(textRun);
            firstSpan ??= textRunSpan;
            var consumedFromRun = Math.Min(remaining, runSourceText.Length);
            lastSpan = TrimSourceSpanToConsumedPrefix(textRunSpan.Value, runSourceText, consumedFromRun);
            remaining -= consumedFromRun;
        }

        if (!firstSpan.HasValue || !lastSpan.HasValue || remaining > 0) {
            return null;
        }

        return new MarkdownSourceSpan(
            firstSpan.Value.StartLine,
            firstSpan.Value.StartColumn ?? 1,
            lastSpan.Value.EndLine,
            lastSpan.Value.EndColumn ?? (lastSpan.Value.StartColumn ?? 1),
            firstSpan.Value.StartOffset,
            lastSpan.Value.EndOffset);
    }

    private static MarkdownSourceSpan TrimSourceSpanToConsumedPrefix(MarkdownSourceSpan span, string? text, int consumedLength) {
        if (consumedLength <= 0) {
            return span;
        }

        if (span.StartLine == span.EndLine && span.StartColumn.HasValue) {
            var endColumn = AdvanceSourceColumn(span.StartColumn.Value, text, consumedLength) - 1;
            if (span.EndColumn.HasValue) {
                endColumn = Math.Min(endColumn, span.EndColumn.Value);
            }

            var endOffset = span.StartOffset.HasValue ? span.StartOffset.Value + consumedLength - 1 : span.EndOffset;
            return new MarkdownSourceSpan(
                span.StartLine,
                span.StartColumn.Value,
                span.EndLine,
                endColumn,
                span.StartOffset,
                endOffset);
        }

        return span;
    }

    private static int AdvanceSourceColumn(int startColumn, string? text, int endExclusive) {
        var column = Math.Max(1, startColumn);
        var boundedEnd = Math.Max(0, Math.Min(endExclusive, text?.Length ?? 0));
        for (var i = 0; i < boundedEnd; i++) {
            column = MarkdownSourceColumns.AdvanceColumn(column, text![i]);
        }

        return column;
    }

    private static void ApplyGenericAttributesToNestedInlines(IMarkdownInline? inline, MarkdownLoadOptions options) {
        if (inline is IInlineContainerMarkdownInline container && container.NestedInlines != null) {
            ApplyGenericAttributesToInlineElements(container.NestedInlines, options);
        }
    }

    private static bool IsGenericAttributeInlineTarget(IMarkdownInline? inline) =>
        inline is LinkInline
            or ImageInline
            or ImageLinkInline
            or CodeSpanInline
            or BoldInline
            or BoldSequenceInline
            or ItalicInline
            or ItalicSequenceInline
            or BoldItalicInline
            or BoldItalicSequenceInline
            or HighlightInline
            or HighlightSequenceInline
            or StrikethroughInline
            or StrikethroughSequenceInline
            or InsertedInline
            or InsertedSequenceInline
            or SuperscriptInline
            or SuperscriptSequenceInline
            or SubscriptInline
            or SubscriptSequenceInline;

    private static bool IsGenericAttributeInlineDiscardTarget(IMarkdownInline? inline) =>
        inline is HtmlRawInline
            or HtmlTagSequenceInline
            or HardBreakInline
            or SoftBreakInline
            or FootnoteRefInline;

}
