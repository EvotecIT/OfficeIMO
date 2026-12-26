namespace OfficeIMO.Markdown;

/// <summary>
/// Sequence of inline nodes used in paragraphs and list items.
/// </summary>
public sealed class InlineSequence : MarkdownInline, IRenderableMarkdownInline, IPlainTextMarkdownInline, IHtmlAppendableMarkdownInline, IMarkdownAppendableMarkdownInline {
    // Most sequences hold a single text run, so the first node is kept in a field. Later nodes go to
    // _rest: an array of them, or the list Nodes handed out, which then carries that array. Parsed
    // documents create that list only for sequences whose Nodes are read.
    private IMarkdownInline? _first;
    private object? _rest;
    // Node count in the low bits, then the expected number of later nodes, then the spacing flag.
    private uint _state;
    private const uint CountMask = 0x0FFFFFFF;
    private const int RestHintShift = 28;
    private const uint NoAutoSpacing = 0x80000000;

    /// <summary>Creates an empty inline sequence.</summary>
    public InlineSequence() {
    }

    internal InlineSequence(int capacity) {
        _state = (uint)Math.Min(Math.Max(capacity - 1, 0), 7) << RestHintShift;
    }

    // When composing via the fluent/builder APIs, auto-spacing between adjacent inline nodes is convenient.
    // When parsing Markdown source, spacing is already present in MarkdownTextRun nodes, so auto-spacing would double spaces.
    internal bool AutoSpacing {
        get => (_state & NoAutoSpacing) == 0;
        set => _state = value ? _state & ~NoAutoSpacing : _state | NoAutoSpacing;
    }

    internal int NodeCount => (int)(_state & CountMask);

    internal IMarkdownInline NodeAt(int index) {
        if ((uint)index >= (_state & CountMask)) {
            throw new ArgumentOutOfRangeException(nameof(index));
        }

        return index == 0 ? _first! : RestNodes![index - 1];
    }

    private IMarkdownInline[]? RestNodes {
        get {
            object? rest = _rest;
            return rest is InlineNodeList list ? list.Rest : (IMarkdownInline[]?)rest;
        }
        set {
            if (_rest is InlineNodeList list) {
                list.Rest = value;
            } else {
                _rest = value;
            }
        }
    }

    private InlineNodeList CreateNodeList() {
        var list = new InlineNodeList(this) { Rest = RestNodes };
        _rest = list;
        return list;
    }

    private void StoreNode(IMarkdownInline node) {
        int count = NodeCount;
        if (count == 0) {
            _first = node;
        } else {
            IMarkdownInline[]? rest = RestNodes;
            if (rest == null) {
                RestNodes = rest = new IMarkdownInline[Math.Max((int)((_state & ~NoAutoSpacing) >> RestHintShift), 2)];
            } else if (count - 1 == rest.Length) {
                Array.Resize(ref rest, rest.Length * 2);
                RestNodes = rest;
            }

            rest[count - 1] = node;
        }

        _state++;
    }

    // Called by the parser after reading part of a text: when the next node needs a larger array, makes
    // it large enough for the rest of the text at the density seen so far, instead of only twice as large.
    internal void ReserveForText(int position, int textLength) {
        int count = NodeCount;
        if (count > 1 && RestNodes is { } rest && count - 1 == rest.Length) {
            long expected = (long)count * textLength / Math.Max(position, 1) + 2;
            if (expected > rest.Length * 2L) {
                Array.Resize(ref rest, (int)Math.Min(expected, rest.Length * 4L));
                RestNodes = rest;
            }
        }
    }

    private void ClearNodes() {
        int count = NodeCount;
        _first = null;
        if (count > 1) {
            Array.Clear(RestNodes!, 0, count - 1);
        }

        _state &= ~CountMask;
    }


    /// <summary>Exposes the inline nodes for safe iteration.</summary>
    public IReadOnlyList<IMarkdownInline> Nodes => _rest as InlineNodeList ?? CreateNodeList();
    /// <summary>Adds plain text.</summary>
    public InlineSequence Text(string text) { AppendNode(new MarkdownTextRun(text)); return this; }
    /// <summary>Adds a hyperlink.</summary>
    public InlineSequence Link(string text, string url, string? title = null, string? linkTarget = null, string? linkRel = null) { AppendNode(new LinkInline(text, url, title, linkTarget, linkRel)); return this; }
    /// <summary>Adds bold text.</summary>
    public InlineSequence Bold(string text) { AppendNode(new BoldInline(text)); return this; }
    /// <summary>Adds bold+italic text.</summary>
    public InlineSequence BoldItalic(string text) { AppendNode(new BoldItalicInline(text)); return this; }
    /// <summary>Adds italic text.</summary>
    public InlineSequence Italic(string text) { AppendNode(new ItalicInline(text)); return this; }
    /// <summary>Adds inline code.</summary>
    public InlineSequence Code(string text) { AppendNode(new CodeSpanInline(text)); return this; }
    /// <summary>Adds a footnote reference (e.g., [^id]).</summary>
    public InlineSequence FootnoteRef(string label) { AppendNode(new FootnoteRefInline(label)); return this; }
    /// <summary>Adds strikethrough text.</summary>
    public InlineSequence Strikethrough(string text) { AppendNode(new StrikethroughInline(text)); return this; }
    /// <summary>Adds highlighted text rendered as <c>==text==</c>.</summary>
    public InlineSequence Highlight(string text) { AppendNode(new HighlightInline(text)); return this; }
    /// <summary>Adds underlined text (HTML-only in Markdown).</summary>
    public InlineSequence Underline(string text) { AppendNode(new UnderlineInline(text)); return this; }
    /// <summary>Adds superscript text rendered as <c>^text^</c> in Markdown and <c>&lt;sup&gt;</c> in HTML.</summary>
    public InlineSequence Superscript(string text) { AppendNode(new SuperscriptInline(text)); return this; }
    /// <summary>Adds subscript text rendered as <c>~text~</c> in Markdown and <c>&lt;sub&gt;</c> in HTML.</summary>
    public InlineSequence Subscript(string text) { AppendNode(new SubscriptInline(text)); return this; }
    /// <summary>Adds inserted text rendered as <c>++text++</c> in Markdown and <c>&lt;ins&gt;</c> in HTML.</summary>
    public InlineSequence Inserted(string text) { AppendNode(new InsertedInline(text)); return this; }
    /// <summary>Adds quoted text rendered via inline HTML.</summary>
    public InlineSequence Quote(string text) { AppendNode(new HtmlTagSequenceInline("q", new InlineSequence().Text(text))); return this; }
    /// <summary>Adds a linked image (useful for badges).</summary>
    public InlineSequence ImageLink(string alt, string imageUrl, string linkUrl, string? title = null, string? linkTitle = null) { AppendNode(new ImageLinkInline(alt, imageUrl, linkUrl, title, linkTitle)); return this; }
    /// <summary>Adds a standalone inline image.</summary>
    public InlineSequence Image(string alt, string src, string? title = null) { AppendNode(new ImageInline(alt, src, title)); return this; }
    /// <summary>Adds a hard line break.</summary>
    public InlineSequence HardBreak() { AppendNode(new HardBreakInline()); return this; }
    /// <summary>Adds a soft line break.</summary>
    public InlineSequence SoftBreak() { AppendNode(new SoftBreakInline()); return this; }

    // Internal escape hatch for the reader to attach richer inline nodes without expanding the public fluent API.
    internal InlineSequence AddRaw(IMarkdownInline node) { if (node != null) AppendNode(node); return this; }

    /// <summary>
    /// Replaces the inline nodes in this sequence.
    /// Extension authors can use this from reader transform hooks to normalize a parsed inline AST
    /// while preserving source spans on any existing node instances they keep.
    /// </summary>
    public void ReplaceItems(IEnumerable<IMarkdownInline> nodes) {
        if (nodes == null) {
            ClearNodes();
            return;
        }

        var replacement = nodes.Where(node => node != null).ToArray();
        ClearNodes();
        for (int i = 0; i < replacement.Length; i++) {
            StoreNode(replacement[i]);
        }

        if (Parent != null) {
            MarkdownObjectTreeBinder.RebindSubtree(this);
        }
    }

    // A sequence that is already part of a bound tree places each new node as it is added, so editing a
    // block after it was added to a document does not depend on a later full re-bind.
    private void AppendNode(IMarkdownInline node) {
        StoreNode(node);
        if (Parent != null) {
            MarkdownObjectTreeBinder.BindAppendedInline(this, node);
        }
    }

    internal string RenderMarkdown() {
        StringBuilder sb = MarkdownStringBuilderCache.Acquire();
        AppendMarkdown(sb);
        // Plain text that needed no escaping is the text the sequence already holds.
        if (NodeCount == 1 && NodeAt(0) is MarkdownTextRun { Text: { } text } && MarkdownStringBuilderCache.HoldsText(sb, text)) {
            MarkdownStringBuilderCache.Release(sb);
            return text;
        }

        return MarkdownStringBuilderCache.GetStringAndRelease(sb);
    }

    internal void AppendMarkdown(StringBuilder sb) {
        MarkdownRenderContext.ThrowIfCancellationRequested();
        // Rendering descends nested sequences recursively; a hand-built tree deeper than the stack
        // fails with a catchable exception instead of ending the process.
        System.Runtime.CompilerServices.RuntimeHelpers.EnsureSufficientExecutionStack();
        MarkdownInlineMarkdownRenderContext? context = CreateMarkdownRenderContext();
        int sequenceStart = sb.Length;
        LinkInline? bareAddress = null;
        int bareAddressStart = 0;
        int bareAddressLength = 0;
        bool isDelimited = false;
        var backticks = new OpenBacktickRuns(sequenceStart);
        for (int i = 0; i < NodeCount; i++) {
            MarkdownRenderContext.ThrowIfCancellationRequested();
            if (AutoSpacing && i > 0) {
                var prev = NodeAt(i - 1);
                var cur = NodeAt(i);
                if (prev is not HardBreakInline && cur is not HardBreakInline &&
                    prev is not SoftBreakInline && cur is not SoftBreakInline) sb.Append(' ');
            }
            int start = sb.Length;
            IMarkdownInline node = NodeAt(i);
            bool overridden = AppendMarkdown(sb, node, context);
            if (!overridden) {
                if (node is HardBreakInline hardBreak) {
                    bool isFirst = i == 0 || !CanEndBreakLineWithSpaces(sb, sequenceStart, start);
                    if (isFirst || i == NodeCount - 1) {
                        sb.Length = start;
                        sb.Append(hardBreak.RenderMarkdownAtEdge(isFirst, i == NodeCount - 1));
                    }
                } else if (node is SoftBreakInline && start > sequenceStart && sb[start - 1] == '\n') {
                    // The line already ended; an empty line would end the paragraph.
                    sb.Length = start;
                } else if (node is HtmlRawInline or HtmlTagSequenceInline && i > 0 && start > 0 && sb[start - 1] == '\n'
                    && MarkdownReader.HtmlBlockParser.IsParagraphInterruptingHtmlBlockStart(sb.ToString(start, sb.Length - start))) {
                    // Four spaces keep a tag after a line break in the paragraph.
                    sb.Insert(start, "    ");
                    start += 4;
                }

                if (node is MarkdownTextRun or LineStartEscapedTextRun) {
                    if (node is MarkdownTextRun { IsEscapedCharacter: false } && i > 0 && start > 0 && sb[start - 1] == '\n') EscapeBlockMarkerAt(sb, start);
                    if (node is not MarkdownTextRun { IsEscapedCharacter: true }) DropUnneededLeadingParenthesisEscape(sb, start, i > 0 ? NodeAt(i - 1) : null);
                } else {
                    start = SeparateFromPrecedingText(sb, sequenceStart, start, node, ref backticks);
                    isDelimited = false;
                    if (node is LinkInline { IsWrittenAsBareAddress: true } link && i > 0 && NodeAt(i - 1) is DecodedHtmlEntityTextRun) {
                        sb.Remove(start, link.BareAddressLength).Insert(start, link.RenderDelimitedAddress());
                        isDelimited = true;
                    }
                    if (node is ItalicSequenceInline or ItalicInline) ChooseItalicDelimiter(sb, start, i + 1 < NodeCount ? NodeAt(i + 1) : null, AutoSpacing);
                    if (node is BoldSequenceInline or BoldInline or ItalicSequenceInline or ItalicInline or StrikethroughSequenceInline or StrikethroughInline) {
                        UseTagsWhereDelimitersDoNotWork(sb, start, node, i + 1 < NodeCount ? NodeAt(i + 1) : null, AutoSpacing);
                    }
                }

                if (bareAddress != null && start < sb.Length && (node is DecodedHtmlEntityTextRun || StartsWithEscapeInWord(sb, start))) {
                    string delimited = bareAddress.RenderDelimitedAddress();
                    sb.Remove(bareAddressStart, bareAddressLength).Insert(bareAddressStart, delimited);
                    backticks.MoveBy(bareAddressStart, delimited.Length - bareAddressLength);
                    bareAddress = null;
                }

                if (!isDelimited && node is LinkInline { IsWrittenAsBareAddress: true } address) {
                    bareAddress = address;
                    bareAddressStart = start;
                    bareAddressLength = address.BareAddressLength;
                } else if (bareAddress != null && EndsAddress(sb, start)) {
                    bareAddress = null;
                }
            }

            MarkdownRenderContext.ThrowIfCancellationRequested();
        }
    }

    // White space and a line end need text before them, and more than a list marker or a tag alone on its line.
    private static bool CanEndBreakLineWithSpaces(StringBuilder sb, int sequenceStart, int position) {
        if (position == sequenceStart || sb[position - 1] is '\n' or '>') return false;
        if (sb[position - 1] is not ('.' or ')' or '-' or '+' or '*' or '#')) return true;
        int lineStart = position - 1;
        while (lineStart > sequenceStart && sb[lineStart - 1] is '#' or (>= '0' and <= '9')) lineStart--;
        return lineStart > sequenceStart && sb[lineStart - 1] != '\n';
    }

    private static bool EndsAddress(StringBuilder sb, int start) {
        for (int i = start; i < sb.Length; i++) {
            if (char.IsWhiteSpace(sb[i]) || sb[i] == '<') return true;
        }

        return false;
    }

    private static bool StartsWithEscapeInWord(StringBuilder sb, int start) {
        for (int i = start; i < sb.Length && !char.IsWhiteSpace(sb[i]) && sb[i] != '<'; i++) {
            if (sb[i] == '\\') return true;
        }

        return false;
    }

    // Text escaping keeps a parenthesis at the start of a run escaped, because the run cannot see what precedes
    // it: a footnote reference's ']' or a bare URL would take the parenthesis. Here the preceding output is known.
    // At the start of the sequence or after whitespace nothing can take it, so "(4) Four" stays as written.
    // A bare address takes the backslash too; one that was read ends before the parenthesis without it.
    private static void DropUnneededLeadingParenthesisEscape(StringBuilder sb, int start, IMarkdownInline? previous) {
        if (sb.Length < start + 2 || sb[start] != '\\' || sb[start + 1] is not ('(' or ')')) return;
        if (start > 0 && !char.IsWhiteSpace(sb[start - 1])
            && !(sb[start + 1] == ')' && previous is LinkInline link && link.IsWrittenAsBareAddress)) return;
        sb.Remove(start, 1);
    }

    // Text after a line break continues the paragraph, also when it looks like the start of a block.
    private static void EscapeBlockMarkerAt(StringBuilder sb, int start) {
        while (start < sb.Length && sb[start] == ' ') start++;
        if (start >= sb.Length || sb[start] is not ('#' or '>' or '-' or '+' or '=' or '`' or '~' or (>= '0' and <= '9'))) return;
        int position = MarkdownEscaper.FindBlockMarkerToEscape(sb.ToString(start, sb.Length - start));
        if (position >= 0) sb.Insert(start + position, '\\');
    }

    // Text before an inline can turn it into something else: "!" makes a link an image, and a lone backtick run
    // opens a code span at the delimiter of the next one. Returns where the inline starts afterwards.
    private static int SeparateFromPrecedingText(StringBuilder sb, int sequenceStart, int start, IMarkdownInline node, ref OpenBacktickRuns backticks) {
        if (start >= sb.Length || start == sequenceStart) return start;
        if (sb[start] == '[' && sb[start - 1] == '!' && !IsEscaped(sb, start - 1, sequenceStart)) {
            sb.Insert(start - 1, '\\');
            return start + 1;
        }

        if (sb[start] != '`') return start;
        int length = 1;
        while (start + length < sb.Length && sb[start + length] == '`') length++;
        backticks.ReadTo(sb, start);
        if (!backticks.Contains(length)) return start;

        // Content between longer delimiters is unchanged; the length must not be open in the text or occur in the code.
        // Attributes follow the closing delimiter.
        int end = sb.Length;
        if (node is MarkdownObject { Attributes.IsEmpty: false } attributed) {
            end -= MarkdownAttributeBlockRenderer.RenderInlineTrailing(attributed.Attributes).Length;
        }

        int added = 1;
        while (backticks.Contains(length + added) || HasBacktickRun(sb, start + length, end - length, length + added)) added++;
        sb.Insert(end, "`", added).Insert(start, "`", added);
        return start;
    }

    private static bool HasBacktickRun(StringBuilder sb, int from, int to, int length) {
        for (int i = from, run = 0; i <= to; i++) {
            if (i < to && sb[i] == '`') { run++; continue; }
            if (run == length) return true;
            run = 0;
        }

        return false;
    }

    // The backtick runs in the text written so far that have no closing run yet. The text is read once, however
    // many code spans follow it.
    private struct OpenBacktickRuns {
        private int _position;
        private List<int>? _lengths;

        internal OpenBacktickRuns(int position) {
            _position = position;
            _lengths = null;
        }

        internal readonly bool Contains(int length) => _lengths?.Contains(length) == true;

        internal void MoveBy(int from, int distance) {
            if (_position > from) _position += distance;
        }

        internal void ReadTo(StringBuilder sb, int end) {
            int i = _position;
            while (i < end) {
                // A backslash escapes the next character, but not a run that closes an open one.
                bool isEscaped = sb[i] == '\\';
                if (isEscaped) i++;
                int run = i;
                while (i < end && sb[i] == '`') i++;
                int length = i - run;
                if (length == 0) {
                    i++;
                    continue;
                }

                int open = _lengths?.IndexOf(length) ?? -1;
                if (open >= 0) _lengths!.RemoveRange(open, _lengths.Count - open);
                else if (!isEscaped || --length > 0) (_lengths ??= new List<int>()).Add(length);
            }

            _position = Math.Max(_position, i);
        }
    }

    private static bool IsEscaped(StringBuilder sb, int position, int from) {
        int backslashes = 0;
        for (int i = position - 1; i >= from && sb[i] == '\\'; i--) backslashes++;
        return backslashes % 2 == 1;
    }

    // "*" right after another "*" would join it into a strong delimiter, and "_" does not work inside a word.
    private static void ChooseItalicDelimiter(StringBuilder sb, int start, IMarkdownInline? next, bool autoSpacing) {
        int end = sb.Length - 1;
        if (end - start < 2 || sb[start] is not ('*' or '_') || sb[end] != sb[start]) return;
        bool startsInsideWord = start > 0 && char.IsLetterOrDigit(sb[start - 1]);
        bool endsInsideWord = !autoSpacing && next is MarkdownTextRun { Text.Length: > 0 } text && char.IsLetterOrDigit(text.Text[0]);
        char delimiter = sb[start];
        if (delimiter == '_' && (startsInsideWord || endsInsideWord)) delimiter = '*';
        else if (delimiter == '*' && start > 0 && sb[start - 1] == '*' && !IsEscaped(sb, start - 1, 0) && !endsInsideWord) delimiter = '_';
        sb[start] = delimiter;
        sb[end] = delimiter;
    }

    // "a**(b)**" is not bold: delimiters between a letter and punctuation, or beside white space inside, stay text.
    private static void UseTagsWhereDelimitersDoNotWork(StringBuilder sb, int start, IMarkdownInline node, IMarkdownInline? next, bool autoSpacing) {
        (int length, string tag) = node switch {
            BoldSequenceInline or BoldInline => (2, "strong"),
            StrikethroughSequenceInline or StrikethroughInline => (2, "del"),
            _ => (1, "em")
        };
        int contentEnd = sb.Length - length;
        if (contentEnd <= start + length || sb[start] is not ('*' or '_' or '~') || sb[sb.Length - 1] != sb[start]) return;
        char first = sb[start + length], last = sb[contentEnd - 1];
        char before = start > 0 ? sb[start - 1] : ' ';
        char after = next is MarkdownTextRun { Text.Length: > 0, IsEscapedCharacter: false } text && !autoSpacing ? text.Text[0] : ' ';
        bool opens = !char.IsWhiteSpace(first) && (!IsPunctuation(first) || !IsWordCharacter(before));
        bool closes = !char.IsWhiteSpace(last) && (!IsPunctuation(last) || !IsWordCharacter(after));
        if (opens && closes || MarkdownRenderContext.WriteContext?.Document is { } document && (document.ReadWithCjkFriendlyEmphasis || document.ReadWithoutTags)) return;
        sb.Length = contentEnd;
        sb.Append("</").Append(tag).Append('>');
        sb.Remove(start, length).Insert(start, "<" + tag + ">");
    }

    private static bool IsWordCharacter(char c) => !char.IsWhiteSpace(c) && !IsPunctuation(c);

    private static bool IsPunctuation(char c) => char.IsPunctuation(c) || char.IsSymbol(c);

    // Only render extensions read the inline context, so it is created when one is registered.
    private static MarkdownInlineMarkdownRenderContext? CreateMarkdownRenderContext() {
        var options = MarkdownRenderContext.Options;
        return options == null
            || (options.InlineRenderExtensionsIfAny == null && options.SyntaxInlineRenderExtensionsIfAny == null)
            ? null
            : new MarkdownInlineMarkdownRenderContext(options, MarkdownRenderContext.WriteContext);
    }

    // Returns true when a render extension wrote the inline; its output is kept exactly as returned.
    private static bool AppendMarkdown(StringBuilder sb, IMarkdownInline node, MarkdownInlineMarkdownRenderContext? context) {
        var overridden = TryRenderInlineSyntaxMarkdownOverride(node, context)
            ?? TryRenderInlineMarkdownOverride(node, context);
        if (overridden != null) {
            sb.Append(overridden);
            return true;
        }

        if (node is IMarkdownAppendableMarkdownInline appendable) {
            appendable.AppendMarkdown(sb);
            // Generic attributes follow the inline, as MarkdownInlineAttributeRenderer writes them.
            if (node is MarkdownObject markdownObject && !markdownObject.Attributes.IsEmpty) {
                sb.Append(MarkdownAttributeBlockRenderer.RenderInlineTrailing(markdownObject.Attributes));
            }

            return false;
        }

        sb.Append(MarkdownInlineAttributeRenderer.RenderMarkdown(node, GetRenderable(node).RenderMarkdown()));
        return false;
    }

    internal string RenderMarkdownWithTextEscaper(Func<string?, string> textEscaper) {
        MarkdownRenderContext.ThrowIfCancellationRequested();
        if (textEscaper == null) {
            return RenderMarkdown();
        }

        System.Runtime.CompilerServices.RuntimeHelpers.EnsureSufficientExecutionStack();
        StringBuilder sb = new StringBuilder();
        MarkdownInlineMarkdownRenderContext? context = CreateMarkdownRenderContext();
        for (int i = 0; i < NodeCount; i++) {
            MarkdownRenderContext.ThrowIfCancellationRequested();
            if (AutoSpacing && i > 0) {
                var prev = NodeAt(i - 1);
                var cur = NodeAt(i);
                if (prev is not HardBreakInline && cur is not HardBreakInline &&
                    prev is not SoftBreakInline && cur is not SoftBreakInline) sb.Append(' ');
            }

            sb.Append(RenderMarkdown(NodeAt(i), context, textEscaper));
            MarkdownRenderContext.ThrowIfCancellationRequested();
        }

        return sb.ToString();
    }

    internal string RenderHtml() {
        if (NodeCount == 0) {
            return string.Empty;
        }

        var sb = new StringBuilder();
        AppendHtml(sb);
        return sb.ToString();
    }

    internal void AppendHtml(StringBuilder sb) {
        System.Runtime.CompilerServices.RuntimeHelpers.EnsureSufficientExecutionStack();
        var options = HtmlRenderContext.Options;
        // Only render extensions read the inline context, so it is created when one is registered.
        MarkdownInlineHtmlRenderContext? context = options == null
            || (options.InlineRenderExtensionsIfAny == null && options.SyntaxInlineRenderExtensionsIfAny == null)
            ? null
            : new MarkdownInlineHtmlRenderContext(options, HtmlRenderContext.BodyContext);
        for (int i = 0; i < NodeCount; i++) {
            if (AutoSpacing && i > 0) {
                var prev = NodeAt(i - 1);
                var cur = NodeAt(i);
                if (prev is not HardBreakInline && cur is not HardBreakInline &&
                    prev is not SoftBreakInline && cur is not SoftBreakInline) sb.Append(' ');
            }
            AppendHtml(sb, NodeAt(i), options, context);
        }
    }

    string IRenderableMarkdownInline.RenderMarkdown() => RenderMarkdown();
    string IRenderableMarkdownInline.RenderHtml() => RenderHtml();
    void IHtmlAppendableMarkdownInline.AppendHtml(StringBuilder builder) => AppendHtml(builder);
    void IMarkdownAppendableMarkdownInline.AppendMarkdown(StringBuilder builder) => AppendMarkdown(builder);
    void IPlainTextMarkdownInline.AppendPlainText(System.Text.StringBuilder sb) => InlinePlainText.AppendPlainText(sb, this);

    private static IRenderableMarkdownInline GetRenderable(IMarkdownInline node) {
        return node as IRenderableMarkdownInline
            ?? throw new InvalidOperationException($"Inline node of type '{node.GetType().FullName}' does not implement {nameof(IRenderableMarkdownInline)}.");
    }

    private static string RenderMarkdown(IMarkdownInline node, MarkdownInlineMarkdownRenderContext? context, Func<string?, string>? textEscaper = null) {
        var overridden = TryRenderInlineSyntaxMarkdownOverride(node, context);
        if (overridden != null) {
            return overridden;
        }

        overridden = TryRenderInlineMarkdownOverride(node, context);
        if (overridden != null) {
            return overridden;
        }

        if (textEscaper != null) {
            var rendered = RenderMarkdownWithEscapedTextRuns(node, textEscaper);
            if (rendered != null) {
                return MarkdownInlineAttributeRenderer.RenderMarkdown(node, rendered);
            }
        }

        return MarkdownInlineAttributeRenderer.RenderMarkdown(node, GetRenderable(node).RenderMarkdown());
    }

    private static string? RenderMarkdownWithEscapedTextRuns(IMarkdownInline node, Func<string?, string> textEscaper) {
        return node switch {
            MarkdownTextRun text => text.IsEscapedCharacter ? text.RenderMarkdown() : textEscaper(text.Text),
            BoldSequenceInline bold => "**" + bold.Inlines.RenderMarkdownWithTextEscaper(textEscaper) + "**",
            ItalicSequenceInline italic => "_" + italic.Inlines.RenderMarkdownWithTextEscaper(textEscaper) + "_",
            BoldItalicSequenceInline boldItalic => "***" + boldItalic.Inlines.RenderMarkdownWithTextEscaper(textEscaper) + "***",
            StrikethroughSequenceInline strike => "~~" + strike.Inlines.RenderMarkdownWithTextEscaper(textEscaper) + "~~",
            HighlightSequenceInline highlight => "==" + highlight.Inlines.RenderMarkdownWithTextEscaper(textEscaper) + "==",
            InsertedSequenceInline inserted => "++" + inserted.Inlines.RenderMarkdownWithTextEscaper(textEscaper) + "++",
            SuperscriptSequenceInline superscript => "^" + superscript.Inlines.RenderMarkdownWithTextEscaper(textEscaper) + "^",
            SubscriptSequenceInline subscript => "~" + subscript.Inlines.RenderMarkdownWithTextEscaper(textEscaper) + "~",
            HtmlTagSequenceInline htmlTag => "<" + htmlTag.TagName + ">" + htmlTag.Inlines.RenderMarkdownWithTextEscaper(textEscaper) + "</" + htmlTag.TagName + ">",
            LinkInline link => RenderLinkMarkdownWithEscapedText(link, textEscaper),
            ImageInline image => RenderImageMarkdownWithEscapedText(image, textEscaper),
            ImageLinkInline imageLink => RenderImageLinkMarkdownWithEscapedText(imageLink, textEscaper),
            _ => null
        };
    }

    private static string RenderLinkMarkdownWithEscapedText(LinkInline link, Func<string?, string> textEscaper) {
        var title = MarkdownEscaper.FormatOptionalTitle(link.Title);
        var label = link.LabelInlines != null
            ? link.LabelInlines.RenderMarkdownWithTextEscaper(textEscaper)
            : textEscaper(link.Text);
        return $"[{label}]({MarkdownEscaper.EscapeLinkUrl(link.Url)}{title})";
    }

    private static string RenderImageMarkdownWithEscapedText(ImageInline image, Func<string?, string> textEscaper) {
        if ((MarkdownRenderContext.Options?.ImageRenderingMode ?? MarkdownImageRenderingMode.RichMarkdown) == MarkdownImageRenderingMode.Html) {
            return image.RenderHtml();
        }

        var title = MarkdownEscaper.FormatOptionalTitle(image.Title);
        return $"![{textEscaper(image.PlainAltText)}]({MarkdownEscaper.EscapeLinkUrl(image.Src)}{title})";
    }

    private static string RenderImageLinkMarkdownWithEscapedText(ImageLinkInline imageLink, Func<string?, string> textEscaper) {
        if ((MarkdownRenderContext.Options?.ImageRenderingMode ?? MarkdownImageRenderingMode.RichMarkdown) == MarkdownImageRenderingMode.Html) {
            return imageLink.RenderHtml();
        }

        var title = MarkdownEscaper.FormatOptionalTitle(imageLink.Title);
        var linkTitle = MarkdownEscaper.FormatOptionalTitle(imageLink.LinkTitle);
        return $"[![{textEscaper(imageLink.PlainAltText)}]({MarkdownEscaper.EscapeLinkUrl(imageLink.ImageUrl)}{title})]({MarkdownEscaper.EscapeLinkUrl(imageLink.Hyperlink)}{linkTitle})";
    }

    private static string? TryRenderInlineSyntaxMarkdownOverride(IMarkdownInline node, MarkdownInlineMarkdownRenderContext? context) {
        if (context == null) {
            return null;
        }

        var extensions = context.Options.SyntaxInlineRenderExtensionsIfAny;
        if (extensions == null || extensions.Count == 0) {
            return null;
        }

        var syntaxNode = context.FindSyntaxNode(node);
        if (syntaxNode == null) {
            return null;
        }

        for (int i = extensions.Count - 1; i >= 0; i--) {
            context.CancellationToken.ThrowIfCancellationRequested();
            var extension = extensions[i];
            if (extension == null || !extension.Matches(syntaxNode)) {
                continue;
            }

            var rendered = extension.RenderMarkdown(node, syntaxNode, context);
            context.CancellationToken.ThrowIfCancellationRequested();
            if (rendered != null) {
                return rendered;
            }
        }

        return null;
    }

    private static string? TryRenderInlineMarkdownOverride(IMarkdownInline node, MarkdownInlineMarkdownRenderContext? context) {
        if (context == null) {
            return null;
        }

        var extensions = context.Options.InlineRenderExtensionsIfAny;
        if (extensions == null || extensions.Count == 0) {
            return null;
        }

        for (int i = extensions.Count - 1; i >= 0; i--) {
            context.CancellationToken.ThrowIfCancellationRequested();
            var extension = extensions[i];
            if (extension == null || !extension.Matches(node)) {
                continue;
            }

            var rendered = extension.RenderMarkdownWithContext(node, context);
            context.CancellationToken.ThrowIfCancellationRequested();
            if (rendered != null) {
                return rendered;
            }
        }

        return null;
    }

    private static void AppendHtml(StringBuilder sb, IMarkdownInline node, MarkdownHtmlExportOptions? options, MarkdownInlineHtmlRenderContext? context) {
        var overridden = TryRenderInlineSyntaxOverride(node, context);
        if (overridden != null) {
            sb.Append(overridden);
            return;
        }

        overridden = TryRenderInlineOverride(node, context);
        if (overridden != null) {
            sb.Append(overridden);
            return;
        }

        if (options != null && node is IContextualHtmlMarkdownInline contextualInline) {
            sb.Append(MarkdownInlineAttributeRenderer.RenderHtml(node, contextualInline.RenderHtml(options), options));
            return;
        }

        // Generic attributes are spliced into the rendered opening tag, so only attribute-free
        // nodes can write straight into the shared buffer.
        if (node is IHtmlAppendableMarkdownInline appendable
            && (node is not MarkdownObject markdownObject || markdownObject.Attributes.IsEmpty)) {
            appendable.AppendHtml(sb);
            return;
        }

        sb.Append(MarkdownInlineAttributeRenderer.RenderHtml(node, GetRenderable(node).RenderHtml(), options));
    }

    private static string? TryRenderInlineSyntaxOverride(IMarkdownInline node, MarkdownInlineHtmlRenderContext? context) {
        if (context == null) {
            return null;
        }

        var extensions = context.Options.SyntaxInlineRenderExtensionsIfAny;
        if (extensions == null || extensions.Count == 0) {
            return null;
        }

        var syntaxNode = context.FindSyntaxNode(node);
        if (syntaxNode == null) {
            return null;
        }

        for (int i = extensions.Count - 1; i >= 0; i--) {
            var extension = extensions[i];
            if (extension == null || !extension.Matches(syntaxNode)) {
                continue;
            }

            var rendered = extension.RenderHtml(node, syntaxNode, context);
            if (rendered != null) {
                return rendered;
            }
        }

        return null;
    }

    private static string? TryRenderInlineOverride(IMarkdownInline node, MarkdownInlineHtmlRenderContext? context) {
        if (context == null) {
            return null;
        }

        var extensions = context.Options.InlineRenderExtensionsIfAny;
        if (extensions == null || extensions.Count == 0) {
            return null;
        }

        for (int i = extensions.Count - 1; i >= 0; i--) {
            var extension = extensions[i];
            if (extension == null || !extension.Matches(node)) {
                continue;
            }

            var rendered = extension.RenderHtmlWithContext(node, context);
            if (rendered != null) {
                return rendered;
            }
        }

        return null;
    }
}
