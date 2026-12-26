using System.Text.RegularExpressions;

namespace OfficeIMO.Html;

internal static partial class HtmlNormalizer {
    // Each level of stylesheets inside stylesheets makes the text longer, so real ones do not nest further.
    private const int MaxEmbeddedImportDepth = 4;

    private static string NormalizeCssUrls(string css, Uri? baseUri, HtmlNormalizationOptions options, CancellationToken cancellationToken,
        bool trimOuterWhitespace = false, bool keepFragments = false, int importDepth = 0) {
        cancellationToken.ThrowIfCancellationRequested();
        if (string.IsNullOrWhiteSpace(css)) {
            return string.Empty;
        }

        options.CssBudget!.ReserveOrThrow(css);
        using var builder = new HtmlConversionSourceWriter.BoundedWriter(options.Limits, cancellationToken, trimOuterWhitespace);
        new CssUrlRewriter(css, baseUri, options, builder, cancellationToken, keepFragments, importDepth).Rewrite();
        return builder.ToString();
    }

    /// <summary>
    /// Resolves the addresses in a stylesheet, a style attribute or an SVG presentation attribute.
    /// The text is read once from start to end with the rules a browser uses for comments, strings, escapes and
    /// functions that are still open where the text ends, so no address a browser would load is passed over.
    /// </summary>
    private sealed class CssUrlRewriter {
        private enum Function : byte { Other, Type, ImageSet }

        private readonly string _css;
        private readonly Uri? _baseUri;
        private readonly HtmlUrlPolicy _policy;
        private readonly HtmlNormalizationOptions _options;
        private readonly HtmlConversionSourceWriter.BoundedWriter _output;
        private readonly CancellationToken _cancellationToken;
        private readonly bool _keepFragments;
        private readonly int _importDepth;
        private readonly Stack<Function> _functions = new Stack<Function>();
        private int _imageSets;
        private bool _passesValueOn;
        private int _written;

        internal CssUrlRewriter(string css, Uri? baseUri, HtmlNormalizationOptions options,
            HtmlConversionSourceWriter.BoundedWriter output, CancellationToken cancellationToken, bool keepFragments, int importDepth) {
            _css = css;
            _baseUri = baseUri;
            _policy = GetResourceUrlPolicy(options);
            _options = options;
            _output = output;
            _cancellationToken = cancellationToken;
            _keepFragments = keepFragments;
            _importDepth = importDepth;
        }

        internal void Rewrite() {
            int index = 0;
            while (index < _css.Length) {
                _cancellationToken.ThrowIfCancellationRequested();
                index = ReadNext(index);
            }

            Copy(_css.Length);
        }

        private int ReadNext(int index) {
            char current = _css[index];
            if (IsCommentStart(index)) return SkipComment(index);
            if (current == '"' || current == '\'') return ReadString(index);
            if (current == '@') return ReadAtRule(index);
            if (IsNameStart(index)) return ReadNameOrFunction(index);
            if (current == '(') {
                Open(Function.Other);
            } else if (current == ')') {
                if (_functions.Count > 0 && _functions.Pop() == Function.ImageSet) _imageSets--;
            } else if (current == ';' || current == '}') {
                _passesValueOn = false;
            }

            return index + 1;
        }

        private void Open(Function function) {
            _functions.Push(function);
            if (function == Function.ImageSet) _imageSets++;
        }

        private int ReadString(int index) {
            CssString text = FindStringEnd(index);
            if (!text.IsBroken) {
                if (_imageSets > 0 && _functions.Peek() != Function.Type) {
                    ReplaceString(text, Resolve(text.Source));
                } else if (_passesValueOn && IsRemoteAddress(text.Source)) {
                    // image-set(var(--name)) loads a string kept in a custom property. Ordinary text in such a
                    // property stays as it is, and an allowed address keeps the way it was written. A blocked one goes
                    // even if the page would only show it: any other rule or style attribute can load it.
                    string resolved = Resolve(text.Source);
                    if (resolved.Length == 0 || _policy.ResolvedUrlTransform != null) ReplaceString(text, resolved);
                }
            }

            return text.End;
        }

        private int ReadAtRule(int index) {
            int nameEnd = FindNameEnd(index + 1);
            if (!NameEquals(index + 1, nameEnd, "import")) return Math.Max(nameEnd, index + 1);

            int cursor = SkipWhitespaceAndComments(nameEnd);
            if (cursor >= _css.Length) return cursor;
            if (_css[cursor] == '"' || _css[cursor] == '\'') {
                CssString text = FindStringEnd(cursor);
                if (text.IsBroken) return DropImportAddress(cursor);
                ReplaceString(text, ResolveImport(text.Source));
                return text.End;
            }

            int wordEnd = FindNameEnd(cursor);
            if (wordEnd < _css.Length && _css[wordEnd] == '(' && NameEquals(cursor, wordEnd, "url")) {
                return ReadUrl(cursor, wordEnd, isImport: true);
            }

            // An address without quotes is not valid here, but some consumers accept it.
            int end = cursor;
            while (end < _css.Length && !char.IsWhiteSpace(_css[end]) && _css[end] != ';') {
                if ("\"'()\\@{}".IndexOf(_css[end]) >= 0) return DropImportAddress(cursor);
                end++;
            }

            if (end > cursor) Replace(cursor, end, EscapeCssString(ResolveImport(_css.Substring(cursor, end - cursor))));
            return end;
        }

        /// <summary>
        /// Leaves out what an invalid import names. The rule does nothing, but browsers that look ahead for
        /// stylesheets request an address from it before they parse the rule.
        /// </summary>
        private int DropImportAddress(int start) {
            int end = _css.IndexOf(';', start);
            if (end < 0) end = _css.Length;
            Replace(start, end, "''");
            return end;
        }

        private int ReadNameOrFunction(int index) {
            int end = FindNameEnd(index);
            if (end < _css.Length && _css[end] == '(') {
                if (NameEquals(index, end, "url")) return ReadUrl(index, end, isImport: false);
                Open(NameEquals(index, end, "image-set") || NameEquals(index, end, "-webkit-image-set")
                    || NameEquals(index, end, "image") || NameEquals(index, end, "src") ? Function.ImageSet
                    : NameEquals(index, end, "type") ? Function.Type
                    : Function.Other);
                return end + 1;
            }

            if (!_passesValueOn) {
                int next = SkipWhitespaceAndComments(end);
                if (next < _css.Length && _css[next] == ':') {
                    string name = DecodeCssEscapes(_css.Substring(index, end - index));
                    _passesValueOn = name.StartsWith("--", StringComparison.Ordinal)
                        || string.Equals(name, "initial-value", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(name, "result", StringComparison.OrdinalIgnoreCase);
                }

                return next;
            }

            return end;
        }

        private int ReadUrl(int nameStart, int open, bool isImport) {
            int cursor = open + 1;
            while (cursor < _css.Length && IsCssSpace(_css[cursor])) cursor++;
            if (cursor < _css.Length && (_css[cursor] == '"' || _css[cursor] == '\'')) {
                CssString text = FindStringEnd(cursor);
                if (text.IsBroken) {
                    if (isImport) return DropImportAddress(nameStart);
                    Open(Function.Other);
                    return text.End;
                }

                int close = SkipWhitespaceAndComments(text.End);
                bool hasMore = close < _css.Length && _css[close] != ')';
                if (hasMore && isImport) return DropImportAddress(nameStart);
                string quoted = isImport ? ResolveImport(text.Source) : Resolve(text.Source);
                if (hasMore || (isImport && close < _css.Length)) {
                    ReplaceString(text, quoted);
                    Open(Function.Other);
                    return text.End;
                }

                ReplaceUrl(nameStart, Math.Min(close + 1, _css.Length), text.Source, quoted);
                return Math.Min(close + 1, _css.Length);
            }

            int end = cursor;
            bool isAddress = true;
            while (end < _css.Length && _css[end] != ')') {
                char current = _css[end];
                if (current == '\\') {
                    HtmlCssEscapeDecoder.TryDecodeEscape(_css, end, out _, out int consumed);
                    end += Math.Max(1, consumed);
                    continue;
                }

                // CSS drops the whole value when one of these is not escaped.
                if (current == '"' || current == '\'' || current == '(') isAddress = false;
                end++;
            }

            end = Math.Min(end, _css.Length);
            int after = Math.Min(end + 1, _css.Length);
            int sourceEnd = end;
            while (sourceEnd > cursor && IsCssSpace(_css[sourceEnd - 1])) sourceEnd--;
            string source = _css.Substring(cursor, sourceEnd - cursor);
            if (!isAddress && isImport) return DropImportAddress(nameStart);
            if (!isAddress || source.Length == 0) return after;
            string resolved = isImport ? ResolveImport(source) : Resolve(source);
            if (isImport && end < _css.Length && resolved.IndexOfAny(CssUrlQuotedCharacters) < 0) {
                Replace(cursor, cursor + source.Length, resolved);
            } else {
                ReplaceUrl(nameStart, after, source, resolved);
            }

            return after;
        }

        private void ReplaceUrl(int start, int end, string source, string resolved) {
            if (_keepFragments && IsLocalFragment(DecodeCssEscapes(source))) return;
            Replace(start, end, "url(\"" + EscapeCssString(resolved) + "\")");
        }

        // Browsers skip these before an address. Other spaces, such as a no-break space, start a relative address.
        private static bool IsLocalFragment(string address) {
            int index = 0;
            while (index < address.Length && address[index] <= ' ') index++;
            return index < address.Length && address[index] == '#';
        }

        private static bool IsCssSpace(char value) => value is ' ' or '\t' or '\r' or '\n' or '\f';

        private void ReplaceString(CssString text, string resolved) =>
            // A string that runs to the end of the text gets the quote that a browser would assume.
            Replace(text.Start + 1, text.IsClosed ? text.End - 1 : text.End,
                (_css[text.Start] == '"' ? EscapeCssString(resolved) : EscapeCssString(resolved).Replace("'", "\\'"))
                    + (text.IsClosed ? string.Empty : _css[text.Start].ToString()));

        private void Replace(int start, int end, string value) {
            Copy(start);
            _output.Append(value);
            _written = end;
        }

        private void Copy(int end) {
            if (end > _written) _output.Append(_written == 0 && end == _css.Length ? _css : _css.Substring(_written, end - _written));
            _written = Math.Max(_written, end);
        }

        private string Resolve(string source) {
            string resolved = HtmlUrlPolicyEvaluator.ResolveUrl(DecodeCssEscapes(source), _baseUri, _policy);
            _cancellationToken.ThrowIfCancellationRequested();
            return resolved;
        }

        /// <summary>
        /// Resolves the address of an imported stylesheet. One that is written into a data address has addresses of its
        /// own, so its text goes through the same policy and is written again in the form that was checked.
        /// </summary>
        private string ResolveImport(string source) {
            string resolved = Resolve(source);
            if (!resolved.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) return resolved;
            int fragment = resolved.IndexOf('#');
            if (_importDepth >= MaxEmbeddedImportDepth
                || !HtmlDataUri.TryParse(fragment < 0 ? resolved : resolved.Substring(0, fragment), out HtmlDataUri data)
                || !string.Equals(data.MediaType, "text/css", StringComparison.OrdinalIgnoreCase)
                || !data.TryDecodeBytes(out byte[] bytes)
                || !HtmlTextEncodingResolver.Default.TryDecodeCss(bytes, data.Metadata, out string css)) return string.Empty;
            string safe = NormalizeCssUrls(css, null, _options, _cancellationToken, importDepth: _importDepth + 1);
            return safe.Length == 0 ? string.Empty
                : "data:text/css;charset=utf-8;base64," + Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(safe));
        }

        private static bool IsRemoteAddress(string source) {
            // Browsers ignore control characters in an address and read a backslash as a slash.
            string address = new string(DecodeCssEscapes(source).Where(value => value > ' ').ToArray()).Replace('\\', '/');
            return address.StartsWith("//", StringComparison.Ordinal)
                || address.StartsWith("http:", StringComparison.OrdinalIgnoreCase)
                || address.StartsWith("https:", StringComparison.OrdinalIgnoreCase)
                || address.StartsWith("ftp:", StringComparison.OrdinalIgnoreCase)
                || address.StartsWith("file:", StringComparison.OrdinalIgnoreCase);
        }

        private CssString FindStringEnd(int start) {
            char quote = _css[start];
            int cursor = start + 1;
            while (cursor < _css.Length) {
                char current = _css[cursor];
                if (current == quote) return new CssString(_css, start, cursor + 1, isClosed: true, isBroken: false);
                if (current == '\n' || current == '\r' || current == '\f') return new CssString(_css, start, cursor, isClosed: false, isBroken: true);
                if (current == '\\') {
                    HtmlCssEscapeDecoder.TryDecodeEscape(_css, cursor, out _, out int consumed);
                    cursor += Math.Max(1, consumed);
                } else {
                    cursor++;
                }
            }

            return new CssString(_css, start, _css.Length, isClosed: false, isBroken: false);
        }

        private bool IsNameStart(int index) => IsCssIdentifierCharacter(_css[index]) || IsEscape(index);

        private bool IsEscape(int index) =>
            _css[index] == '\\' && index + 1 < _css.Length && _css[index + 1] != '\n' && _css[index + 1] != '\r' && _css[index + 1] != '\f';

        private int FindNameEnd(int index) {
            while (index < _css.Length) {
                if (IsCssIdentifierCharacter(_css[index])) {
                    index++;
                } else if (IsEscape(index)) {
                    HtmlCssEscapeDecoder.TryDecodeEscape(_css, index, out _, out int consumed);
                    index += Math.Max(1, consumed);
                } else {
                    break;
                }
            }

            return index;
        }

        private bool NameEquals(int start, int end, string expected) {
            // An escape takes at most eight characters, so a longer name cannot be the expected one.
            int length = end - start;
            if (length < expected.Length || length > expected.Length * 8) return false;
            if (length == expected.Length) return string.Compare(_css, start, expected, 0, length, StringComparison.OrdinalIgnoreCase) == 0;
            return string.Equals(DecodeCssEscapes(_css.Substring(start, length)), expected, StringComparison.OrdinalIgnoreCase);
        }

        private bool IsCommentStart(int index) => _css[index] == '/' && index + 1 < _css.Length && _css[index + 1] == '*';

        private int SkipComment(int index) {
            int end = _css.IndexOf("*/", index + 2, StringComparison.Ordinal);
            return end < 0 ? _css.Length : end + 2;
        }

        private int SkipWhitespaceAndComments(int index) {
            while (index < _css.Length) {
                if (char.IsWhiteSpace(_css[index])) index++;
                else if (IsCommentStart(index)) index = SkipComment(index);
                else break;
            }

            return index;
        }

        private readonly struct CssString {
            private readonly string _css;

            internal CssString(string css, int start, int end, bool isClosed, bool isBroken) {
                _css = css;
                Start = start;
                End = end;
                IsClosed = isClosed;
                IsBroken = isBroken;
            }

            internal int Start { get; }
            internal int End { get; }
            /// <summary>The closing quote is there. A string without one ends with the text.</summary>
            internal bool IsClosed { get; }
            /// <summary>A line break ended the string, so CSS drops the value it is in.</summary>
            internal bool IsBroken { get; }
            internal string Source => _css.Substring(Start + 1, (IsClosed ? End - 1 : End) - Start - 1);
        }
    }

    private static readonly char[] CssUrlQuotedCharacters = { '"', '\'', '(', ')', '\\', ' ', '\t', '\r', '\n', '\f' };

    private static string EscapeCssString(string value) {
        return value.Replace("\\", "\\\\").Replace("\"", "\\\"");
    }

    private static bool IsCssIdentifierCharacter(char value) {
        return char.IsLetterOrDigit(value)
            || value == '_'
            || value == '-'
            || value >= 0x80;
    }

    private static string DecodeCssEscapes(string source) {
        return HtmlCssEscapeDecoder.Decode(source);
    }

    private static bool IsEscaped(string text, int index) {
        int slashCount = 0;
        for (int i = index - 1; i >= 0 && text[i] == '\\'; i--) {
            slashCount++;
        }

        return slashCount % 2 == 1;
    }

    /// <summary>
    /// Writes a less-than sign that could start a tag as a CSS escape. Browsers look ahead for images to load
    /// without knowing that a style element inside SVG or MathML holds raw text.
    /// </summary>
    private static string EscapeCssTagStarts(string css) => Regex.Replace(css, "<(?=[a-zA-Z/?])", "\\3c ", RegexOptions.CultureInvariant);

    private static string EscapeRawTextElementContent(string value, string elementName) {
        return Regex.Replace(
            value,
            "</\\s*" + Regex.Escape(elementName),
            match => "<\\/" + match.Value.Substring(2),
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }
}
