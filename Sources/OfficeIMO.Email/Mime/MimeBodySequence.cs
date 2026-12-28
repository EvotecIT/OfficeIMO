using System.Net;

namespace OfficeIMO.Email;

/// <summary>
/// The separate body parts of a message whose text is split by pictures or files, or followed by the footer of a mailing
/// list. The message model shows them as one body. EML output keeps the parts as long as that body is not changed.
/// </summary>
internal sealed class MimeBodySequence {
    private readonly string? _text;
    private readonly string? _html;
    private readonly string? _rtf;
    private readonly string? _contentId;
    private readonly string? _contentLocation;
    private readonly bool _isRelatedRoot;

    internal MimeBodySequence(EmailBody joined, IReadOnlyList<MimeBodyBlock> blocks) {
        Blocks = blocks;
        _text = joined.Text;
        _html = joined.Html;
        _rtf = joined.Rtf;
        _contentId = joined.HtmlContentId;
        _contentLocation = joined.HtmlContentLocation;
        _isRelatedRoot = joined.IsHtmlRelatedRoot;
    }

    private MimeBodySequence(MimeBodySequence source, IReadOnlyList<MimeBodyBlock> blocks) {
        Blocks = blocks;
        _text = source._text;
        _html = source._html;
        _rtf = source._rtf;
        _contentId = source._contentId;
        _contentLocation = source._contentLocation;
        _isRelatedRoot = source._isRelatedRoot;
    }

    internal IReadOnlyList<MimeBodyBlock> Blocks { get; }

    /// <summary>The same bodies at their places among the attachments that are left. Copies of a message share a sequence.</summary>
    internal MimeBodySequence WithoutAttachment(int index) => new MimeBodySequence(this, Blocks.Select(block =>
        block.With(block.Body, block.AttachmentsBefore > index ? block.AttachmentsBefore - 1 : block.AttachmentsBefore)).ToArray());

    internal MimeBodySequence? IfUnchanged(EmailBody body) =>
        string.Equals(body.Text, _text, StringComparison.Ordinal) && string.Equals(body.Html, _html, StringComparison.Ordinal) &&
        string.Equals(body.Rtf, _rtf, StringComparison.Ordinal) && body.HtmlContentId == _contentId &&
        body.HtmlContentLocation == _contentLocation && body.IsHtmlRelatedRoot == _isRelatedRoot ? this : null;

    internal static string TextToHtml(string text) =>
        string.Concat("<div style=\"white-space:pre-wrap\">", WebUtility.HtmlEncode(text), "</div>");

    internal static string JoinText(IEnumerable<string> parts) {
        var result = new StringBuilder();
        foreach (string part in parts) {
            if (part.Length == 0) continue;
            if (result.Length > 0 && result[result.Length - 1] != '\n') result.Append("\r\n");
            result.Append(part);
        }
        return result.ToString();
    }

    /// <summary>Puts the other parts inside the body of one HTML document, in front of and behind its own content.</summary>
    internal static string JoinHtml(string document, IReadOnlyList<string> before, IReadOnlyList<string> after) {
        int start = before.Count == 0 ? 0 : FindBodyStart(document);
        int end = after.Count == 0 ? document.Length : FindBodyEnd(document, start);
        return string.Concat(document.Substring(0, start), string.Concat(before), document.Substring(start, end - start),
            string.Concat(after), document.Substring(end));
    }

    /// <summary>Keeps a complete document apart from the text next to it. An HTML parser ignores its outer elements.</summary>
    internal static string WrapHtml(string html) => string.Concat("<div>", html, "</div>");

    private static int FindBodyStart(string html) {
        int start = 0;
        foreach (HtmlTag tag in ReadTags(html)) {
            if (tag.Name == "body") return tag.End;
            if (tag.Name is "!doctype" or "html" or "/head") start = tag.End;
        }
        return start;
    }

    private static int FindBodyEnd(string html, int start) {
        int body = -1, document = -1;
        foreach (HtmlTag tag in ReadTags(html)) {
            if (tag.Start < start) continue;
            if (tag.Name == "/body") body = tag.Start;
            if (tag.Name == "/html") document = tag.Start;
        }
        return body >= 0 ? body : document >= 0 ? document : html.Length;
    }

    /// <summary>Finds the tags of a document. Text that looks like one in a comment, a script or an attribute is none.</summary>
    private static IEnumerable<HtmlTag> ReadTags(string html) {
        for (int start = html.IndexOf('<'); start >= 0; ) {
            int next = start + 1;
            if (string.CompareOrdinal(html, start, "<!--", 0, 4) == 0) {
                // "<!-->" and "<!--->" are complete comments.
                int close = html.IndexOf("-->", start + 2, StringComparison.Ordinal);
                if (close < 0) yield break;
                next = close + 3;
            } else {
                if (next < html.Length && html[next] is ('/' or '!')) next++;
                bool isTag = next < html.Length && char.IsLetter(html[next]);
                while (isTag && next < html.Length && !EndsName(html[next])) next++;
                if (!isTag) {
                    next = start + 1;
                } else {
                    string name = html.Substring(start + 1, next - start - 1).ToLowerInvariant();
                    int close = FindTagEnd(html, next);
                    if (close < 0) yield break;
                    next = close + 1;
                    yield return new HtmlTag(name, start, next);
                    if (name is "script" or "style" or "title" or "textarea" or "xmp" or "iframe" or "noembed" or "noframes") {
                        next = FindEndTag(html, name, next);
                        if (next < 0) yield break;
                    }
                }
            }
            start = html.IndexOf('<', next);
        }
    }

    private static bool EndsName(char character) => character is '/' or '>' || char.IsWhiteSpace(character);

    private static int FindTagEnd(string html, int index) {
        bool startsValue = false;
        for (; index < html.Length; index++) {
            char character = html[index];
            if (character == '>') return index;
            if (startsValue && character is ('"' or '\'')) {
                index = html.IndexOf(character, index + 1);
                if (index < 0) return -1;
            }
            // A quotation mark anywhere else is part of a name or a value.
            startsValue = character == '=' || startsValue && char.IsWhiteSpace(character);
        }
        return -1;
    }

    private static int FindEndTag(string html, string name, int index) {
        string tag = "</" + name;
        while ((index = html.IndexOf(tag, index, StringComparison.OrdinalIgnoreCase)) >= 0) {
            int end = index + tag.Length;
            if (end == html.Length || EndsName(html[end])) return index;
            index = end;
        }
        return -1;
    }

    private readonly struct HtmlTag {
        internal HtmlTag(string name, int start, int end) {
            Name = name;
            Start = start;
            End = end;
        }

        /// <summary>Lowercase name, after a slash for an end tag.</summary>
        internal string Name { get; }
        internal int Start { get; }
        internal int End { get; }
    }
}

/// <summary>One of several bodies that a message shows one after the other, with its own alternative forms.</summary>
internal sealed class MimeBodyBlock {
    private List<string>? _moreText;
    private List<string>? _moreHtml;
    private bool _moreTextIsUndecoded;
    private bool _moreHtmlIsUndecoded;
    private readonly HashSet<string> _forms = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    internal MimeBodyBlock(EmailBody body, int attachmentsBefore) {
        Body = body;
        AttachmentsBefore = attachmentsBefore;
    }

    internal EmailBody Body { get; }

    /// <summary>Number of attachments that come before this body in the message.</summary>
    internal int AttachmentsBefore { get; }

    /// <summary>True when the body is the root of a multipart/related entity, or is inside it.</summary>
    internal bool IsRelatedRoot { get; set; }

    internal MimeBodyBlock With(EmailBody body, int attachmentsBefore) => new MimeBodyBlock(body, attachmentsBefore) { IsRelatedRoot = IsRelatedRoot };

    internal bool Supplies(string contentType) => _forms.Contains(contentType);

    /// <summary>Returns true for the first part of a form. Later ones continue it.</summary>
    internal bool Start(string contentType) => _forms.Add(contentType);

    internal void AddText(string text, bool isUndecoded) {
        (_moreText ??= new List<string>()).Add(text);
        _moreTextIsUndecoded |= isUndecoded;
    }

    internal void AddHtml(string html, bool isUndecoded) {
        (_moreHtml ??= new List<string>()).Add(html);
        _moreHtmlIsUndecoded |= isUndecoded;
    }

    /// <summary>Joins the parts of each form. Returns false when every form was a single part.</summary>
    internal bool Complete() {
        if (_moreText == null && _moreHtml == null) return false;
        if (_moreText != null) {
            bool undecoded = _moreTextIsUndecoded || Body.UndecodedText != null;
            Body.Text = MimeBodySequence.JoinText(new[] { Body.Text! }.Concat(_moreText));
            if (undecoded) Body.JoinedUndecodedText = Body.Text;
        }
        if (_moreHtml != null) {
            bool undecoded = _moreHtmlIsUndecoded || Body.UndecodedHtml != null;
            Body.Html = MimeBodySequence.JoinHtml(Body.Html!, Array.Empty<string>(), _moreHtml);
            if (undecoded) Body.JoinedUndecodedHtml = Body.Html;
            Body.HtmlDecodedBytes = null;
        }
        _moreText = _moreHtml = null;
        return true;
    }
}

/// <summary>
/// Collects the displayable parts of one message. Forms of the same content, as in multipart/alternative, belong to one
/// body. Parts of a mixed message follow each other.
/// </summary>
internal sealed class MimeBodyAssembler {
    internal const string PlainText = "text/plain";
    internal const string Html = "text/html";
    private const string RichText = "text/rtf";

    private readonly List<MimeBodyBlock> _blocks = new List<MimeBodyBlock>();
    private readonly Stack<Alternative> _alternatives = new Stack<Alternative>();
    private readonly Stack<RelatedScope> _related = new Stack<RelatedScope>();
    private readonly List<RelatedScope> _scopes = new List<RelatedScope>();
    private MimeBodyBlock? _alternativeBlock;
    private bool _firstIsAlternative;

    internal static bool IsBodyType(string contentType) => contentType.ToLowerInvariant() is PlainText or Html or RichText;

    internal bool HasHtml => _blocks.Any(block => block.Supplies(Html));

    internal bool HasRelatedScope => _scopes.Count > 0;

    /// <summary>The body whose forms the current multipart/alternative entity holds, or null when none was read yet.</summary>
    internal EmailBody? AlternativeBody => _alternativeBlock?.Body;

    internal void EnterAlternative() => _alternatives.Push(new Alternative());

    /// <summary>Ends one child of the current multipart/alternative entity. The next one is another form of the same content.</summary>
    internal void EndForm() {
        Alternative current = _alternatives.Peek();
        current.Earlier.UnionWith(current.Form);
        current.Form.Clear();
    }

    internal void LeaveAlternative() {
        _alternatives.Pop();
        if (_alternatives.Count == 0) _alternativeBlock = null;
    }

    internal void EnterRelated(string location, int attachments) {
        _related.Push(new RelatedScope { Location = location, FirstAttachment = attachments });
        _scopes.Add(_related.Peek());
    }

    /// <summary>Ends a root of the current multipart/related entity. Once a root was shown, the other parts are its resources.</summary>
    internal void EndRelatedRoot() {
        RelatedScope scope = _related.Peek();
        scope.HasRoot = scope.Block != null;
        if (scope.Block != null) scope.Block.IsRelatedRoot = true;
    }

    internal void LeaveRelated(int attachments) => _related.Pop().EndAttachment = attachments;

    /// <summary>
    /// Finds the related sets that a writer would mix up. It writes one for every body, so each needs an HTML body of its own,
    /// and no two may use one identifier: the message shows all bodies as one.
    /// </summary>
    internal IEnumerable<string> FindMixedScopes(EmailDocument document) {
        if (_scopes.Count < 2) yield break;
        var roots = new HashSet<MimeBodyBlock>();
        var identifiers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        bool haveRoots = true;
        foreach (RelatedScope scope in _scopes) {
            haveRoots &= scope.Block?.Supplies(Html) == true && roots.Add(scope.Block);
            string[] own = document.Attachments.Skip(scope.FirstAttachment).Take(scope.EndAttachment - scope.FirstAttachment)
                .SelectMany(attachment => new[] { attachment.ContentId, attachment.ContentLocation })
                .Where(identifier => !string.IsNullOrWhiteSpace(identifier)).Select(identifier => identifier!.Trim()).ToArray();
            bool repeats = own.Any(identifiers.Contains);
            identifiers.UnionWith(own);
            if (!ReferenceEquals(scope, _scopes[0]) && (!haveRoots || repeats)) yield return scope.Location;
        }
    }

    /// <summary>
    /// Finds the body that a displayable part belongs to, or null when the message already has another form of its content or
    /// the part is a resource of a related set, even one that repeats the identifier of the root.
    /// </summary>
    /// <param name="contentType">Type of the part.</param>
    /// <param name="document">Message that is being read. Its own body object is the first body.</param>
    /// <param name="joinsHtml">True for plain text that continues the HTML form, which has no text part of its own.</param>
    internal MimeBodyBlock? Claim(string contentType, EmailDocument document, out bool joinsHtml) {
        joinsHtml = false;
        if (_related.Any(scope => scope.HasRoot)) return null;
        MimeBodyBlock? block = Find(contentType.ToLowerInvariant(), document, ref joinsHtml);
        if (block != null) {
            foreach (RelatedScope scope in _related) scope.Block ??= block;
        }
        return block;
    }

    private MimeBodyBlock? Find(string contentType, EmailDocument document, ref bool joinsHtml) {
        if (_alternatives.Count > 0) {
            if (_alternatives.Any(level => level.Earlier.Contains(contentType))) {
                joinsHtml = contentType == PlainText && _alternatives.Peek().Form.Contains(Html);
                return joinsHtml ? _alternativeBlock : null;
            }
            if (contentType == RichText && _alternativeBlock?.Supplies(RichText) == true) return null;
            if (_alternativeBlock == null) {
                _firstIsAlternative |= _blocks.Count == 0;
                _alternativeBlock = AddBlock(document);
            }
            foreach (Alternative level in _alternatives) level.Form.Add(contentType);
            return _alternativeBlock;
        }
        if (_blocks.Count == 1 && !_firstIsAlternative && !_blocks[0].Supplies(contentType)) {
            // Older mailers send the forms of one body in a mixed container, with the plain text first.
            if (contentType == RichText || contentType == Html && !_blocks[0].Supplies(RichText) && document.Attachments.Count == 0) return _blocks[0];
        }
        return contentType == RichText && _blocks.Count > 0 ? null : AddBlock(document);
    }

    private MimeBodyBlock AddBlock(EmailDocument document) {
        var block = new MimeBodyBlock(_blocks.Count == 0 ? document.Body : new EmailBody(), document.Attachments.Count);
        _blocks.Add(block);
        return block;
    }

    /// <summary>Shows all bodies as the one body of the message. Returns false when a form consists of joined parts.</summary>
    internal bool Complete(EmailDocument document, EmailProcessingBudget budget, CancellationToken cancellationToken) {
        bool keepsParts = true;
        foreach (MimeBodyBlock block in _blocks) {
            if (!block.Complete()) continue;
            keepsParts = false;
            Count(block.Body);
        }
        if (_blocks.Count < 2) return keepsParts;

        var first = new EmailBody();
        document.Body.CopyTo(first);
        _blocks[0] = _blocks[0].With(first, _blocks[0].AttachmentsBefore);
        int root = _blocks.FindIndex(block => block.Body.Html != null);
        if (root > 0) UseHtmlOf(_blocks[root].Body, document.Body);
        // The rich text of one body lacks the others, and a program that prefers it would not show them.
        document.Body.Rtf = null;
        if (root < 0 || _blocks.Any(block => block.Body.Text != null)) {
            document.Body.Text = MimeBodySequence.JoinText(_blocks.Select(GetText));
            if (_blocks.Any(TextIsUndecoded)) document.Body.JoinedUndecodedText = document.Body.Text;
        }
        if (root >= 0) {
            document.Body.Html = MimeBodySequence.JoinHtml(_blocks[root].Body.Html!,
                _blocks.Take(root).Select(GetHtml).ToArray(), _blocks.Skip(root + 1).Select(GetHtml).ToArray());
            document.Body.HtmlDecodedBytes = null;
            if (_blocks.Any(block => block.Body.Html != null ? block.Body.HasUndecodedHtml : TextIsUndecoded(block))) document.Body.JoinedUndecodedHtml = document.Body.Html;
        }
        Count(document.Body);
        document.Body.SequenceSource = new MimeBodySequence(document.Body, _blocks.ToArray());
        return keepsParts;

        string GetText(MimeBodyBlock block) =>
            block.Body.Text ?? Store.PstHtmlBodyText.FromRichBody(block.Body, int.MaxValue, cancellationToken);

        // The same choice as in GetText: a part without text gives the text of its HTML or rich text.
        static bool TextIsUndecoded(MimeBodyBlock block) => block.Body.Text != null ? block.Body.HasUndecodedText
            : block.Body.HasUndecodedHtml || block.Body.UndecodedRtf != null;

        string GetHtml(MimeBodyBlock block) => block.Body.Html != null
            ? MimeBodySequence.WrapHtml(block.Body.Html) : MimeBodySequence.TextToHtml(GetText(block));

        void Count(EmailBody body) => budget.CountDecodedPropertyBytes(
            ((long)(body.Text?.Length ?? 0) + (body.Html?.Length ?? 0)) * sizeof(char));
    }

    private static void UseHtmlOf(EmailBody source, EmailBody target) {
        target.HtmlCharset = source.HtmlCharset;
        target.HtmlContentId = source.HtmlContentId;
        target.HtmlContentLocation = source.HtmlContentLocation;
        target.IsHtmlRelatedRoot = source.IsHtmlRelatedRoot;
        target.HtmlTransferEncoding = source.HtmlTransferEncoding;
        target.HtmlMimeDecodingWasAmbiguous = source.HtmlMimeDecodingWasAmbiguous;
        target.HtmlMimeTransferDecodingWasAmbiguous = source.HtmlMimeTransferDecodingWasAmbiguous;
        foreach (EmailHeader header in source.HtmlMimeHeaders) target.HtmlMimeHeaders.Add(header);
    }

    private sealed class RelatedScope {
        internal string Location { get; set; } = string.Empty;
        internal int FirstAttachment { get; set; }
        internal int EndAttachment { get; set; }
        internal MimeBodyBlock? Block { get; set; }
        internal bool HasRoot { get; set; }
    }

    private sealed class Alternative {
        internal HashSet<string> Earlier { get; } = new HashSet<string>(StringComparer.Ordinal);
        internal HashSet<string> Form { get; } = new HashSet<string>(StringComparer.Ordinal);
    }
}
