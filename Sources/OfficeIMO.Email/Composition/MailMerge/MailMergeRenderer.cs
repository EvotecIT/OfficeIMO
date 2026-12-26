using System.Collections;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Email;

/// <summary>Writes the parts of one message from one record. It reads values and never evaluates expressions.</summary>
internal sealed class MailMergeRenderer : IDisposable {
    private readonly EmailMailMergeOptions _options;
    private readonly List<EmailMailMergeFieldResult> _fields;
    private readonly List<EmailDiagnostic> _diagnostics;
    // A row source that can be read only once must still fill both the text and the HTML body.
    private readonly Dictionary<object, RowSource> _rows = new Dictionary<object, RowSource>(OfficeReferenceEqualityComparer<object>.Instance);
    private readonly CancellationToken _cancellationToken;
    private OfficeTemplateScope _scope;
    // Where the text written so far leaves a link: whether a header is inside <...>, and whether the address has begun.
    private bool _insideAngle;
    private bool _addressBegun;
    private EmailMailMergePart _part;

    internal MailMergeRenderer(EmailMailMergeOptions options, EmailMailMergeRecord record,
        List<EmailMailMergeFieldResult> fields, List<EmailDiagnostic> diagnostics, CancellationToken cancellationToken) {
        _options = options;
        _cancellationToken = cancellationToken;
        _fields = fields;
        _diagnostics = diagnostics;
        _scope = new OfficeTemplateScope(record.Values, parent: null, allowReflection: false);
    }

    internal string Render(IReadOnlyList<MailMergeNode> nodes, MailMergeContext context, EmailMailMergePart part) {
        _part = part;
        _insideAngle = _addressBegun = false;
        var output = new StringBuilder();
        Write(nodes, context, output);
        string text = output.ToString();
        if (context == MailMergeContext.HeaderValue) {
            // Links in a header, such as List-Unsubscribe, are inside <...>.
            foreach (string link in text.Split('<').Skip(1)) MailMergeUrl.RequireSafeScheme(link);
        }
        return context is MailMergeContext.SingleLine or MailMergeContext.HeaderValue ? KeepAsText(text) : text;
    }

    /// <summary>Stops a header value from being an encoded word, which a mail client would decode into something else.</summary>
    internal string KeepAsText(string value) {
        if (!MimeTextCodec.ContainsEncodedWord(value)) return value;
        AddDiagnostic("EMAIL_MAIL_MERGE_ENCODED_WORD", "A value that looks like an encoded header word was written as plain text.");
        return value.Replace("=?", "=\u200B?");
    }

    private void Write(IReadOnlyList<MailMergeNode> nodes, MailMergeContext context, StringBuilder output) {
        foreach (MailMergeNode node in nodes) {
            switch (node) {
                case MailMergeLiteral literal:
                    output.Append(literal.Text);
                    TrackLiteral(literal.Text, context);
                    break;
                case MailMergeField field:
                    WriteField(field.Marker, context, output);
                    break;
                case MailMergeSection section:
                    WriteSection(section, context, output);
                    break;
                case MailMergeEmbedded embedded:
                    _addressBegun = false;
                    var builder = new StringBuilder();
                    Write(embedded.Children, embedded.Context, builder);
                    string text = builder.ToString();
                    // Several values can make up a scheme that none of them has alone.
                    if (embedded.Context == MailMergeContext.Url) MailMergeUrl.RequireSafeScheme(text);
                    if (embedded.Context == MailMergeContext.UrlList) {
                        foreach (string link in text.Split(',')) MailMergeUrl.RequireSafeScheme(link);
                    }
                    if (embedded.Quoted) output.Append('"').Append(EncodeHtml(text, lineBreaks: false)).Append('"');
                    else output.Append(embedded.Context == MailMergeContext.Css ? text : EncodeHtml(text, lineBreaks: false));
                    break;
                case MailMergeMalformed malformed:
                    AddResult(malformed.Text, EmailMailMergeFieldStatus.MalformedField, null, MailMergeTemplateFindings.MalformedMessage(malformed.Text));
                    break;
            }
            if (output.Length > _options.MaxBodyCharacters)
                throw EmailLimit.Exceeded(nameof(EmailMailMergeOptions.MaxBodyCharacters), output.Length, _options.MaxBodyCharacters);
        }
    }

    private void TrackLiteral(string text, MailMergeContext context) {
        if (context == MailMergeContext.HeaderValue) {
            int angle = text.LastIndexOfAny(new[] { '<', '>' });
            if (angle >= 0) {
                _insideAngle = text[angle] == '<';
                _addressBegun = false;
                text = text.Substring(angle + 1);
            }
        } else if (context == MailMergeContext.UrlList && text.Length > 0) {
            char last = text[text.Length - 1];
            _addressBegun = last != ',' && !char.IsWhiteSpace(last);
            return;
        }
        _addressBegun |= !string.IsNullOrWhiteSpace(text);
    }

    // ----- Sections -----

    private void WriteSection(MailMergeSection section, MailMergeContext context, StringBuilder output) {
        MailMergeMarker marker = section.Marker;
        bool supplied = TryResolve(marker.Name, out object? value);
        if (!supplied) AddResult(marker.Name, EmailMailMergeFieldStatus.MissingValue, null, "Section '" + marker.Name + "' has no supplied value.");
        if (!marker.IsEach) {
            if (IsTrue(marker.Name, value) != (marker.Kind == MailMergeMarkerKind.InvertedSectionStart)) Write(section.Children, context, output);
            return;
        }
        if (value == null) return;
        OfficeTemplateScope outer = _scope;
        try {
            foreach (object? row in ReadRows(marker.Name, value)) {
                _scope = new OfficeTemplateScope(row is EmailMailMergeRecord record ? record.Values : row, outer, allowReflection: false);
                Write(section.Children, context, output);
            }
        } finally {
            _scope = outer;
        }
    }

    /// <summary>Reads the rows of a list value one by one. A list that several parts of the message use is read once.</summary>
    internal IEnumerable<object?> ReadRows(string name, object value) {
        RowSource rows = GetRows(name, value);
        for (int index = 0; rows.TryGet(index, out object? row); index++) {
            _cancellationToken.ThrowIfCancellationRequested();
            yield return row;
        }
    }

    private RowSource GetRows(string name, object value) {
        if (_rows.TryGetValue(value, out RowSource? rows)) return rows;
        if (value is EmailMailMergeRecord || value is IDictionary || value is IEnumerable<KeyValuePair<string, object?>>) {
            rows = new RowSource(new[] { value }, _options.MaxBodyCharacters);
        } else {
            if (!OfficeTemplateScope.TryGetEnumerable(value, out IEnumerable? items))
                throw new InvalidDataException("Repeated section '" + name + "' requires a list value.");
            rows = new RowSource(items!, _options.MaxBodyCharacters);
        }
        _rows.Add(value, rows);
        return rows;
    }

    private bool IsTrue(string name, object? value) {
        switch (value) {
            case null: return false;
            case bool flag: return flag;
            case string text:
                text = text.Trim();
                return text.Length > 0 && text != "0" && !text.Equals("false", StringComparison.OrdinalIgnoreCase) && !text.Equals("no", StringComparison.OrdinalIgnoreCase);
            case EmailMailMergeHtml html: return html.Html.Length > 0;
            case ICollection collection: return collection.Count > 0;
            case IEnumerable: return GetRows(name, value).TryGet(0, out _);
            case IConvertible number when value.GetType().IsPrimitive && value is not char || value is decimal:
                return number.ToDouble(CultureInfo.InvariantCulture) != 0;
            default: return true;
        }
    }

    // ----- Fields -----

    internal bool TryResolve(string name, out object? value) {
        if (_scope.Value != null || _scope.Parent == null) return _scope.TryResolve(name, out value);
        // An empty row is still the current one, so "this" must not show the row or record around it.
        value = null;
        if (name.Equals("this", StringComparison.OrdinalIgnoreCase)) return true;
        return !name.StartsWith("this.", StringComparison.OrdinalIgnoreCase) && _scope.TryResolve(name, out value);
    }

    public void Dispose() {
        foreach (RowSource rows in _rows.Values) rows.Dispose();
    }

    internal void AddMerged(string name, string? value) {
        _part = EmailMailMergePart.Address;
        AddResult(name, EmailMailMergeFieldStatus.Merged, value, "Merge field '" + name + "' was updated.");
    }

    private void WriteField(MailMergeMarker marker, MailMergeContext context, StringBuilder output) {
        bool supplied = TryResolve(marker.Name, out object? value);
        if (marker.Fallback != null && (!supplied || IsEmpty(value))) {
            AddResult(marker.Name, EmailMailMergeFieldStatus.Fallback, marker.Fallback, "Merge field '" + marker.Name + "' used its fallback.");
            WriteValue(marker.Name, marker.Fallback, context, output);
            return;
        }
        if (!supplied) {
            WriteUnmerged(marker, EmailMailMergeFieldStatus.MissingValue, "Merge field '" + marker.Name + "' has no supplied value.", context, output);
            return;
        }
        if (!TryFormat(marker, value, out string text, out string message)) {
            WriteUnmerged(marker, EmailMailMergeFieldStatus.UnsupportedFormatting, message, context, output);
            return;
        }
        AddResult(marker.Name, EmailMailMergeFieldStatus.Merged, text, "Merge field '" + marker.Name + "' was updated.");
        if (context == MailMergeContext.Html && value is EmailMailMergeHtml html) output.Append(html.Html);
        else WriteValue(marker.Name, text, context, output);
    }

    private void WriteUnmerged(MailMergeMarker marker, EmailMailMergeFieldStatus status, string message, MailMergeContext context, StringBuilder output) {
        AddResult(marker.Name, status, null, message);
        if (context == MailMergeContext.Address) throw new InvalidDataException(message);
        if (_options.RemoveMissingFields) return;
        output.Append(context == MailMergeContext.Html ? EncodeHtml(marker.Source, lineBreaks: false) : marker.Source);
        _addressBegun = true;
    }

    private static bool IsEmpty(object? value) => value == null || value is string text && string.IsNullOrWhiteSpace(text) ||
        value is EmailMailMergeHtml html && string.IsNullOrWhiteSpace(html.Html);

    private bool TryFormat(MailMergeMarker marker, object? value, out string text, out string message) {
        message = string.Empty;
        text = string.Empty;
        if (value == null) return true;
        if (value is EmailMailMergeHtml html) {
            text = html.Text;
            return true;
        }
        if (marker.Format == null) {
            if (OfficeTemplateScope.IsScalar(value)) text = OfficeIMO.OfficeRoundTripNumberText.FormatObject(value, _options.Culture) ?? string.Empty;
            else if (value is IFormattable formattable) text = formattable.ToString(null, _options.Culture) ?? string.Empty;
            else throw new InvalidDataException("Merge field '" + marker.Name + "' requires a single value, not " + value.GetType().Name + ".");
            return true;
        }
        try {
            object? typed = value is string source ? ParseText(source, marker.Format) : value;
            if (typed is IFormattable formattable) {
                text = formattable.ToString(marker.Format, _options.Culture) ?? string.Empty;
                return true;
            }
        } catch (FormatException) { }
        message = "The value of merge field '" + marker.Name + "' cannot be formatted as '" + marker.Format + "'.";
        return false;
    }

    /// <summary>Reads text values, such as those from a CSV file, as the invariant number or date that the format is for.</summary>
    private static object? ParseText(string value, string format) {
        bool standard = format.Length <= 3 && format[0] is >= 'A' and <= 'Z' or >= 'a' and <= 'z' && format.Skip(1).All(character => character is >= '0' and <= '9');
        bool numeric = format.IndexOfAny(new[] { '0', '#' }) >= 0 || standard && format.Length > 1;
        // Thousands separators are not accepted, because "1,5" would then silently become 15.
        const NumberStyles styles = NumberStyles.Float & ~NumberStyles.AllowExponent;
        // These formats exist only for whole numbers.
        if (standard && format[0] is 'D' or 'd' or 'X' or 'x' && long.TryParse(value, styles, CultureInfo.InvariantCulture, out long whole)) return whole;
        if ((numeric || standard) && decimal.TryParse(value, styles, CultureInfo.InvariantCulture, out decimal number)) return number;
        if (numeric) return null;
        return DateTimeOffset.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeUniversal, out DateTimeOffset date)
            ? date : null;
    }

    private void WriteValue(string name, string value, MailMergeContext context, StringBuilder output) {
        switch (context) {
            case MailMergeContext.Html:
                output.Append(EncodeHtml(value, lineBreaks: true));
                break;
            case MailMergeContext.SingleLine:
                output.Append(ToSingleLine(value));
                break;
            case MailMergeContext.HeaderValue:
                output.Append(_insideAngle ? EncodeAddress(name, value, "<> ") : ToSingleLine(value));
                break;
            case MailMergeContext.FileName:
                string fileName = new string(value.Select(character => IsUnsafeInFileName(character) ? '_' : character).ToArray());
                if (fileName != value) AddDiagnostic("EMAIL_MAIL_MERGE_FILE_NAME_CHANGED", "Characters that are not safe in an attachment name were replaced.");
                output.Append(fileName);
                break;
            case MailMergeContext.Url:
                output.Append(EncodeAddress(name, value, string.Empty));
                break;
            case MailMergeContext.UrlList:
                output.Append(EncodeAddress(name, _addressBegun ? value : value.Trim().Trim(','), " "));
                break;
            case MailMergeContext.Css:
                if (!value.All(character => char.IsLetterOrDigit(character) || character is '#' or '.' or '%' or '-' or '_' or ' ' or ','))
                    throw new InvalidDataException("The value of '" + name + "' cannot be used in a style.");
                output.Append(value);
                break;
            default:
                output.Append(value);
                break;
        }
    }

    // ----- Encoding -----

    /// <summary>Checks a value that begins an address, or encodes one that is a later part of it.</summary>
    private string EncodeAddress(string name, string value, string refused) {
        if (_addressBegun) return MailMergeUrl.EncodePart(value);
        string url = MailMergeUrl.RequireSafe(value, name);
        if (url.IndexOfAny(refused.ToCharArray()) >= 0) throw new InvalidDataException("The value of '" + name + "' is not a safe link address.");
        _addressBegun = url.Length > 0;
        return url;
    }

    internal string ToSingleLine(string value) {
        if (!value.Any(IsLineBreakOrControl)) return value;
        AddDiagnostic("EMAIL_MAIL_MERGE_LINE_BREAK_REMOVED", "Line breaks or control characters in a header value were replaced with spaces.");
        var result = new StringBuilder(value.Length);
        foreach (char character in value) {
            if (!IsLineBreakOrControl(character)) result.Append(character);
            else if (result.Length > 0 && result[result.Length - 1] != ' ') result.Append(' ');
        }
        return result.ToString();
    }

    private static bool IsLineBreakOrControl(char character) => char.IsControl(character) || character is '\u2028' or '\u2029';

    private static bool IsUnsafeInFileName(char character) => IsLineBreakOrControl(character) || "\\/:*?\"<>|".IndexOf(character) >= 0 ||
        character is >= '\u202A' and <= '\u202E' or >= '\u2066' and <= '\u2069' or '\u200E' or '\u200F';

    private static string EncodeHtml(string value, bool lineBreaks) {
        var result = new StringBuilder(value.Length + 16);
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            switch (character) {
                case '&': result.Append("&amp;"); break;
                case '<': result.Append("&lt;"); break;
                case '>': result.Append("&gt;"); break;
                case '"': result.Append("&quot;"); break;
                case '\'': result.Append("&#39;"); break;
                case '\r' when lineBreaks:
                    if (index + 1 >= value.Length || value[index + 1] != '\n') result.Append("<br>");
                    break;
                case '\n' when lineBreaks: result.Append("<br>"); break;
                default:
                    if (!char.IsControl(character) || character is '\t' or '\r' or '\n') result.Append(character);
                    break;
            }
        }
        return result.ToString();
    }

    private void AddResult(string name, EmailMailMergeFieldStatus status, string? value, string message) =>
        _fields.Add(new EmailMailMergeFieldResult(name, _part, status, value, message));

    private void AddDiagnostic(string code, string message) =>
        _diagnostics.Add(new EmailDiagnostic(code, message, OfficeDiagnosticSeverity.Warning, _part.ToString()));

    /// <summary>Reads the rows of a section as they are needed and keeps them for the next body, so an endless source meets a limit.</summary>
    private sealed class RowSource : IDisposable {
        private readonly List<object?> _read = new List<object?>();
        private readonly int _limit;
        private IEnumerator? _source;

        internal RowSource(IEnumerable source, int limit) {
            _source = source.GetEnumerator();
            _limit = limit;
        }

        internal bool TryGet(int index, out object? row) {
            while (_source != null && _read.Count <= index) {
                if (!_source.MoveNext()) {
                    Dispose();
                    break;
                }
                if (_read.Count >= _limit) throw EmailLimit.Exceeded(nameof(EmailMailMergeOptions.MaxBodyCharacters), _read.Count + 1L, _limit);
                _read.Add(_source.Current);
            }
            row = index < _read.Count ? _read[index] : null;
            return index < _read.Count;
        }

        public void Dispose() {
            (_source as IDisposable)?.Dispose();
            _source = null;
        }
    }
}
