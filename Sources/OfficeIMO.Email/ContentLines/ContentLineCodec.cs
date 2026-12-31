using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

internal enum ContentLineParameterEncoding {
    Rfc6868,
    Legacy
}

internal static class ContentLineCodec {
    internal static IReadOnlyList<ContentLineComponent> Parse(byte[] bytes, ContentLineLoadOptions options,
        bool decodeRfc6868Parameters = true, ICollection<EmailDiagnostic>? diagnostics = null) {
        ArgumentNullException.ThrowIfNull(bytes);
        ArgumentNullException.ThrowIfNull(options);
        options.Validated();
        if (bytes.LongLength > options.MaxInputBytes)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxInputBytes", options.MaxInputBytes, message: "The content-line document exceeds the configured byte limit.");
        if (!options.DetectsEncoding) return ParseText(options.Encoding.GetString(bytes), options, decodeRfc6868Parameters, diagnostics);
        if (bytes.Length >= 2 && (bytes[0] == 0xFF && bytes[1] == 0xFE || bytes[0] == 0xFE && bytes[1] == 0xFF)) {
            string text = new UnicodeEncoding(bytes[0] == 0xFE, false, true).GetString(bytes);
            return ParseText(text, options, decodeRfc6868Parameters, diagnostics, static (value, _) => value);
        }
        try {
            return ParseText(options.Encoding.GetString(bytes), options, decodeRfc6868Parameters, diagnostics);
        } catch (DecoderFallbackException) {
            // Each character stands for one byte until the property that has it names its character set.
            return ParseText(MimeTextCodec.DecodeLatin1(bytes), options, decodeRfc6868Parameters, diagnostics, DecodeBytes);
        }
    }

    private static string DecodeBytes(string value, string? charset) {
        if (value.All(static character => character < 0x80)) return value;
        var bytes = new byte[value.Length];
        for (int index = 0; index < bytes.Length; index++) bytes[index] = (byte)value[index];
        return MimeTextCodec.TryDecodeTextStrict(bytes, string.IsNullOrWhiteSpace(charset) ? "utf-8" : charset, out string text) ||
            MimeTextCodec.TryDecodeTextStrict(bytes, "utf-8", out text) ? text : MimeTextCodec.DecodeWindows1252(bytes);
    }

    /// <summary>Reads the values of a property from its own character set. The document is written in one, so its name goes.</summary>
    private static void DecodeProperty(ContentLineProperty property, Func<string, string?, string> decode) {
        ContentLineParameter? charset = property.GetParameter("CHARSET");
        string? name = charset?.Values.FirstOrDefault();
        property.Value = decode(property.Value, name);
        foreach (ContentLineParameter parameter in property.Parameters) {
            for (int index = 0; index < parameter.Values.Count; index++) parameter.Values[index] = decode(parameter.Values[index], name);
        }
        // Quoted-printable text is still in it.
        if (charset != null && !IsQuotedPrintableProperty(property)) property.Parameters.Remove(charset);
    }

    internal static IReadOnlyList<ContentLineComponent> Parse(string text, ContentLineLoadOptions options,
        bool decodeRfc6868Parameters = true, ICollection<EmailDiagnostic>? diagnostics = null) {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(options);
        options.Validated();
        if (options.Encoding.GetByteCount(text) > options.MaxInputBytes)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxInputBytes", options.MaxInputBytes, message: "The content-line document exceeds the configured byte limit.");
        return ParseText(text, options, decodeRfc6868Parameters, diagnostics);
    }

    private static IReadOnlyList<ContentLineComponent> ParseText(string text, ContentLineLoadOptions options,
        bool decodeRfc6868Parameters, ICollection<EmailDiagnostic>? diagnostics, Func<string, string?, string>? decode = null) {
        try {
            text = RemoveControlCharacters(text, diagnostics);
            var roots = new List<ContentLineComponent>();
            var stack = new Stack<OpenComponent>();
            var known = new RepeatedText(text.Length);
            var position = new LinePosition();
            var problems = new ContentLineProblems(options.StrictParsing, position, diagnostics);
            int componentCount = 0;
            int propertyCount = 0;
            foreach (string line in Unfold(text, options, position)) {
                if (line.Length == 0) continue;
                if (ReadProperty(line, decodeRfc6868Parameters, known, problems) is not { } property) {
                    CountProperty();
                    continue;
                }
                if (decode != null) DecodeProperty(property, decode);
                if (property.Group == null && string.Equals(property.Name, "BEGIN", StringComparison.OrdinalIgnoreCase)) {
                    if (property.Parameters.Count != 0) problems.Add(ContentLineProblem.DelimiterParameters);
                    if (++componentCount > options.MaxComponents)
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxComponents", options.MaxComponents, message: "The content-line document exceeds the configured component limit.");
                    if (stack.Count + 1 > options.MaxNestingDepth)
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxNestingDepth", options.MaxNestingDepth, message: "The content-line document exceeds the configured nesting limit.");
                    IList<ContentLineComponent> siblings = stack.Count == 0 ? roots : stack.Peek().Component.Components;
                    ContentLineComponent component;
                    try {
                        component = new ContentLineComponent(ContentLineSyntax.RequireToken(property.Value, "componentName"));
                        siblings.Add(component);
                    } catch (ArgumentException) when (!options.StrictParsing) {
                        // What stands inside does not belong to the component around it, so it is read and left out.
                        problems.Add(ContentLineProblem.ComponentName);
                        component = new ContentLineComponent("X-UNNAMED");
                        siblings = new List<ContentLineComponent>();
                    }
                    stack.Push(new OpenComponent(component, property.Value, siblings, position.Line));
                    continue;
                }
                if (property.Group == null && string.Equals(property.Name, "END", StringComparison.OrdinalIgnoreCase)) {
                    if (property.Parameters.Count != 0) problems.Add(ContentLineProblem.DelimiterParameters);
                    if (stack.Count == 0 || !stack.Peek().IsNamed(property.Value)) {
                        if (!stack.Any(open => open.IsNamed(property.Value))) {
                            problems.Add(ContentLineProblem.MismatchedEnd);
                            CountProperty();
                            continue;
                        }
                        while (!stack.Peek().IsNamed(property.Value)) CloseUnterminated(stack.Pop(), problems);
                    }
                    stack.Pop();
                    continue;
                }
                CountProperty();
                if (stack.Count == 0) problems.Add(ContentLineProblem.OutsideComponent);
                else stack.Peek().Component.Properties.Add(property);
            }
            while (stack.Count != 0) CloseUnterminated(stack.Pop(), problems);
            problems.Complete();

            void CountProperty() {
                if (++propertyCount > options.MaxProperties)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxProperties", options.MaxProperties, message: "The content-line document exceeds the configured property limit.");
            }
            return roots;
        } catch (ArgumentException exception) {
            throw new InvalidDataException("The content-line document contains an invalid token.", exception);
        }
    }

    /// <summary>A component whose END was not read yet, with the list it stands in.</summary>
    private readonly struct OpenComponent {
        private readonly string _name;

        internal OpenComponent(ContentLineComponent component, string name, IList<ContentLineComponent> siblings, int line) {
            Component = component;
            _name = name;
            Siblings = siblings;
            Line = line;
        }

        internal ContentLineComponent Component { get; }
        internal IList<ContentLineComponent> Siblings { get; }
        internal int Line { get; }

        internal bool IsNamed(string name) => string.Equals(_name, name, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Ends a component that has no END of its own. The entries after it were read as parts of it, so those go back beside it.
    /// </summary>
    private static void CloseUnterminated(OpenComponent open, ContentLineProblems problems) {
        problems.AddUnterminated(open.Component.Name, open.Line);
        IList<ContentLineComponent> children = open.Component.Components;
        ContentLineComponent[] following = children.Where(StandsBeside).ToArray();
        if (following.Length == 0) return;
        ContentLineComponent[] own = children.Where(child => !StandsBeside(child)).ToArray();
        children.Clear();
        foreach (ContentLineComponent child in own) children.Add(child);
        foreach (ContentLineComponent child in following) open.Siblings.Add(child);

        // An event or task can hold an alarm, but no other entry of a calendar. The two kinds of time in a time zone take turns.
        bool StandsBeside(ContentLineComponent child) => open.IsNamed(child.Name) ||
            (open.IsNamed("STANDARD") || open.IsNamed("DAYLIGHT")) && child.Name.ToUpperInvariant() is "STANDARD" or "DAYLIGHT" || !open.IsNamed("VCALENDAR") &&
            child.Name.ToUpperInvariant() is "VEVENT" or "VTODO" or "VJOURNAL" or "VFREEBUSY" or "VTIMEZONE";
    }

    /// <summary>Reads one line, or reports it and returns null when it does not follow the format.</summary>
    private static ContentLineProperty? ReadProperty(string line, bool decodeRfc6868Parameters, RepeatedText known, ContentLineProblems problems) {
        int colon = FindDelimiter(line, ':');
        if (colon <= 0) {
            problems.Add(ContentLineProblem.NoDelimiter);
            return null;
        }
        try {
            return ParseProperty(line, colon, decodeRfc6868Parameters, known);
        } catch (Exception exception) when (!problems.IsStrict && exception is InvalidDataException or ArgumentException) {
            problems.AddUnreadable(exception);
            return null;
        }
    }

    /// <summary>Neither format allows these characters, so a document that kept them could not be written again.</summary>
    private static string RemoveControlCharacters(string text, ICollection<EmailDiagnostic>? diagnostics) {
        int count = 0;
        for (int index = 0; index < text.Length; index++) if (IsProhibitedControl(text[index])) count++;
        if (count == 0) return text;
        var kept = new StringBuilder(text.Length);
        foreach (char character in text) if (!IsProhibitedControl(character)) kept.Append(character);
        diagnostics?.Add(new EmailDiagnostic("EMAIL_CONTENT_LINE_CONTROL_CHARACTERS_REMOVED",
            string.Concat("The source has ", count.ToString(CultureInfo.InvariantCulture), " control characters that the format does not allow. They were removed."),
            OfficeDiagnosticSeverity.Warning, null, OfficeConversionLossKind.Omission));
        return kept.ToString();

        static bool IsProhibitedControl(char character) => character < '\u0020' && character is not ('\t' or '\r' or '\n') || character == '\u007F';
    }

    internal static byte[] Serialize(IEnumerable<ContentLineComponent> components, ContentLineSaveOptions options,
        string format, OfficeSaveReport saved,
        Func<ContentLineComponent, ContentLineParameterEncoding>? parameterEncoding = null) {
        ArgumentNullException.ThrowIfNull(components);
        ArgumentNullException.ThrowIfNull(options);
        var output = new StringBuilder();
        long outputBytes = 0;
        var active = new HashSet<ContentLineComponent>();
        foreach (ContentLineComponent component in components) {
            ContentLineParameterEncoding encoding = parameterEncoding?.Invoke(component) ??
                ContentLineParameterEncoding.Rfc6868;
            WriteComponent(output, component, options, encoding, 1, active, ref outputBytes);
        }
        byte[] bytes = OfficeOutputBytes.Encode(output.ToString(), options.Encoding, options, format, saved);
        EnsureOutputLimit(bytes.LongLength, options);
        return bytes;
    }

    private static IEnumerable<string> Unfold(string text, ContentLineLoadOptions options, LinePosition position) {
        using (IEnumerator<string> physicalLines = EnumeratePhysicalLines(text).GetEnumerator()) {
            int read = 0;
            if (!MoveNext()) yield break;
            string physical = physicalLines.Current;
            while (true) {
                int line = read;
                bool hasNext = MoveNext();
                int currentBytes = Encoding.UTF8.GetByteCount(physical);
                if (!(hasNext && IsFolded(physicalLines.Current)) && !physical.EndsWith("=", StringComparison.Ordinal)) {
                    // Most lines are neither folded nor continued.
                    if (currentBytes > options.MaxUnfoldedLineBytes)
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxUnfoldedLineBytes", options.MaxUnfoldedLineBytes, message: "A content line exceeds the configured unfolded-line limit.");
                    position.Line = line;
                    yield return physical;
                    if (!hasNext) yield break;
                    physical = physicalLines.Current;
                    continue;
                }
                var current = new StringBuilder(physical);
                if (currentBytes > options.MaxUnfoldedLineBytes && !EndsWithEquals(current))
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxUnfoldedLineBytes", options.MaxUnfoldedLineBytes, message: "A content line exceeds the configured unfolded-line limit.");
                bool? currentIsQuotedPrintable = null;
                var deferredSoftBreaks = new List<int>();
                bool reachedEnd = true;
                for (; hasNext; hasNext = MoveNext()) {
                    string next = physicalLines.Current;
                    if (IsFolded(next)) {
                        if (EndsWithEquals(current)) {
                            if (currentIsQuotedPrintable == true) RemoveTrailingEquals(current, ref currentBytes);
                            else if (!currentIsQuotedPrintable.HasValue) {
                                int offset = current.Length - 1;
                                if (deferredSoftBreaks.Count == 0 ||
                                    deferredSoftBreaks[deferredSoftBreaks.Count - 1] != offset)
                                    deferredSoftBreaks.Add(offset);
                            }
                        }
                        AppendUnfolded(current, next.Substring(1), ref currentBytes,
                            options.MaxUnfoldedLineBytes,
                            currentIsQuotedPrintable.HasValue ? 0 : deferredSoftBreaks.Count);
                        continue;
                    }

                    ResolveQuotedPrintableState(current, deferredSoftBreaks,
                        ref currentIsQuotedPrintable, ref currentBytes);
                    if (currentIsQuotedPrintable == true && EndsWithEquals(current)) {
                        RemoveTrailingEquals(current, ref currentBytes);
                        AppendUnfolded(current, next, ref currentBytes, options.MaxUnfoldedLineBytes);
                        continue;
                    }
                    if (currentBytes > options.MaxUnfoldedLineBytes)
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxUnfoldedLineBytes", options.MaxUnfoldedLineBytes, message: "A content line exceeds the configured unfolded-line limit.");

                    physical = next;
                    reachedEnd = false;
                    break;
                }

                ResolveQuotedPrintableState(current, deferredSoftBreaks,
                    ref currentIsQuotedPrintable, ref currentBytes);
                if (currentBytes > options.MaxUnfoldedLineBytes)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxUnfoldedLineBytes", options.MaxUnfoldedLineBytes, message: "A content line exceeds the configured unfolded-line limit.");
                position.Line = line;
                yield return current.ToString();
                if (reachedEnd) yield break;
            }

            bool MoveNext() {
                if (!physicalLines.MoveNext()) return false;
                read++;
                return true;
            }
        }
    }

    private static bool IsFolded(string physical) => physical.Length > 0 && (physical[0] == ' ' || physical[0] == '\t');

    private static IEnumerable<string> EnumeratePhysicalLines(string text) {
        bool firstPhysicalLine = true;
        int start = 0;
        for (int index = 0; index <= text.Length; index++) {
            if (index < text.Length && text[index] != '\r' && text[index] != '\n') continue;
            string physical = text.Substring(start, index - start);
            if (index < text.Length && text[index] == '\r' && index + 1 < text.Length &&
                text[index + 1] == '\n') index++;
            start = index + 1;
            if (firstPhysicalLine) {
                firstPhysicalLine = false;
                if (physical.Length > 0 && physical[0] == '\uFEFF') physical = physical.Substring(1);
            }
            yield return physical;
        }
    }

    private static void AppendUnfolded(StringBuilder current, string value, ref int currentBytes,
        int maximumBytes, int deferredBytes = 0) {
        int addedBytes = Encoding.UTF8.GetByteCount(value);
        if (addedBytes > maximumBytes - (currentBytes - deferredBytes))
            throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxUnfoldedLineBytes", maximumBytes, message: "A content line exceeds the configured unfolded-line limit.");
        current.Append(value);
        currentBytes += addedBytes;
    }

    private static void ResolveQuotedPrintableState(StringBuilder current,
        List<int> deferredSoftBreaks, ref bool? currentIsQuotedPrintable, ref int currentBytes) {
        if (currentIsQuotedPrintable.HasValue) return;
        if (deferredSoftBreaks.Count == 0 && !EndsWithEquals(current)) {
            currentIsQuotedPrintable = false;
            return;
        }
        string line = current.ToString();
        int delimiter = FindDelimiter(line, ':');
        currentIsQuotedPrintable = delimiter > 0 &&
            IsQuotedPrintableHeader(line.Substring(0, delimiter));
        if (currentIsQuotedPrintable == true) {
            // A builder looks every index up in its blocks, so a long line is copied in parts instead.
            current.Clear();
            int start = 0;
            foreach (int softBreak in deferredSoftBreaks) {
                if (softBreak <= delimiter) continue;
                current.Append(line, start, softBreak - start);
                start = softBreak + 1;
                currentBytes--;
            }
            current.Append(line, start, line.Length - start);
        }
        deferredSoftBreaks.Clear();
    }

    private static bool EndsWithEquals(StringBuilder value) =>
        value.Length > 0 && value[value.Length - 1] == '=';

    private static void RemoveTrailingEquals(StringBuilder value, ref int currentBytes) {
        value.Length--;
        currentBytes--;
    }

    private static bool IsQuotedPrintableHeader(string header) {
        try {
            foreach (string segment in SplitDelimited(header, ';').Skip(1)) {
                int equals = FindDelimiter(segment, '=');
                // vCard 2.1 can write the encoding without its parameter name.
                if (equals < 0 && segment.Trim().Equals("QUOTED-PRINTABLE", StringComparison.OrdinalIgnoreCase)) return true;
                if (equals <= 0 || !string.Equals(segment.Substring(0, equals), "ENCODING",
                    StringComparison.OrdinalIgnoreCase)) continue;
                foreach (string value in SplitDelimited(segment.Substring(equals + 1), ',')) {
                    string encoding = Unquote(value);
                    if (string.Equals(encoding, "QUOTED-PRINTABLE", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(encoding, "QP", StringComparison.OrdinalIgnoreCase)) return true;
                }
            }
        } catch (InvalidDataException) {
            // Malformed quoting is rejected later by the full property parser.
        }
        return false;
    }

    private static ContentLineProperty ParseProperty(string line, int colon, bool decodeRfc6868Parameters, RepeatedText known) {
        List<string> segments = SplitDelimited(line, 0, colon, ';', known);
        string propertyToken = segments[0];
        string? group = null;
        int dot = propertyToken.IndexOf('.');
        if (dot >= 0) {
            group = ContentLineSyntax.RequireToken(propertyToken.Substring(0, dot), "group");
            propertyToken = propertyToken.Substring(dot + 1);
        }
        var property = new ContentLineProperty(propertyToken, known.Get(line, colon + 1, line.Length - colon - 1)) { Group = group };
        for (int index = 1; index < segments.Count; index++) {
            string segment = segments[index];
            int equals = FindDelimiter(segment, '=');
            if (equals < 0) {
                property.Parameters.Add(new ContentLineParameter(segment));
                continue;
            }
            if (equals == 0) throw new InvalidDataException("A content-line parameter is malformed.");
            var parameter = new ContentLineParameter(known.Get(segment, 0, equals));
            foreach (string value in SplitDelimited(segment, equals + 1, segment.Length, ',', known)) {
                bool quoted = value.Length >= 2 && value[0] == '"' && value[value.Length - 1] == '"';
                parameter.Values.Add(DecodeParameter(quoted ? known.Get(value, 1, value.Length - 2) : value, quoted, decodeRfc6868Parameters));
            }
            property.Parameters.Add(parameter);
        }
        return property;
    }

    private static void WriteComponent(StringBuilder output, ContentLineComponent component,
        ContentLineSaveOptions options, ContentLineParameterEncoding parameterEncoding,
        int depth, ISet<ContentLineComponent> active, ref long outputBytes) {
        if (component == null) throw new InvalidDataException("A null content-line component cannot be serialized.");
        if (depth > ContentLineComponent.MaxTraversalDepth)
            throw new InvalidDataException("The content-line component graph is too deeply nested.");
        if (!active.Add(component))
            throw new InvalidDataException("The content-line component graph contains a cycle.");
        try {
            string name = ContentLineSyntax.RequireToken(component.Name, nameof(component.Name));
            AppendFolded(output, new[] { "BEGIN:", name }, options, ref outputBytes);
            foreach (ContentLineProperty property in component.Properties)
                AppendFolded(output, GetPropertyParts(property, parameterEncoding), options, ref outputBytes,
                    avoidQuotedPrintableSoftBreak: IsQuotedPrintableProperty(property));
            foreach (ContentLineComponent child in component.Components)
                WriteComponent(output, child, options, parameterEncoding, depth + 1, active, ref outputBytes);
            AppendFolded(output, new[] { "END:", name }, options, ref outputBytes);
        } finally {
            active.Remove(component);
        }
    }

    private static IEnumerable<string> GetPropertyParts(ContentLineProperty property,
        ContentLineParameterEncoding parameterEncoding) {
        if (property == null) throw new InvalidDataException("A null content-line property cannot be serialized.");
        if (!string.IsNullOrEmpty(property.Group)) {
            yield return ContentLineSyntax.RequireToken(property.Group!, nameof(property.Group));
            yield return ".";
        }
        yield return ContentLineSyntax.RequireToken(property.Name, nameof(property.Name));
        foreach (ContentLineParameter parameter in property.Parameters) {
            yield return ";";
            yield return ContentLineSyntax.RequireToken(parameter.Name, nameof(parameter.Name));
            if (parameter.Values.Count == 0) continue;
            yield return "=";
            for (int index = 0; index < parameter.Values.Count; index++) {
                if (index > 0) yield return ",";
                yield return EncodeParameter(parameter.Values[index] ?? string.Empty, parameterEncoding);
            }
        }
        yield return ":";
        string value = property.Value ?? string.Empty;
        foreach (char character in value) {
            if (character < '\u0020' && character != '\t' || character == '\u007F') {
                throw new InvalidDataException(
                    "A content-line property value cannot contain an ASCII control character other than HTAB; " +
                    "use the format escape for textual line breaks.");
            }
        }
        yield return value;
    }

    private static void AppendFolded(StringBuilder output, IEnumerable<string> parts,
        ContentLineSaveOptions options, ref long outputBytes,
        bool avoidQuotedPrintableSoftBreak = false) {
        var current = new StringBuilder();
        var character = new char[2];
        int octets = 0;
        int newlineBytes = options.Encoding.GetByteCount("\r\n");
        foreach (string part in parts) {
            if (part == null) continue;
            for (int index = 0; index < part.Length;) {
                int length = char.IsHighSurrogate(part[index]) && index + 1 < part.Length &&
                    char.IsLowSurrogate(part[index + 1]) ? 2 : 1;
                part.CopyTo(index, character, 0, length);
                int bytes = options.Encoding.GetByteCount(character, 0, length);
                if (current.Length == 0 && bytes > options.FoldAtOctets)
                    throw new InvalidDataException(
                        "The configured fold limit cannot accommodate an encoded character.");
                if (current.Length > 0 && octets + bytes > options.FoldAtOctets) {
                    bool moveEqualsToContinuation = avoidQuotedPrintableSoftBreak &&
                        current[current.Length - 1] == '=';
                    int equalsBytes = 0;
                    if (moveEqualsToContinuation) {
                        equalsBytes = options.Encoding.GetByteCount("=");
                    }
                    int continuationBytes = options.Encoding.GetByteCount(" ") + equalsBytes;
                    if (continuationBytes + bytes > options.FoldAtOctets)
                        throw new InvalidDataException(
                            "The configured fold limit cannot accommodate a continuation prefix and encoded character.");
                    if (moveEqualsToContinuation) {
                        current.Length--;
                        octets -= equalsBytes;
                    }
                    EnsureOutputLimit(outputBytes + octets + newlineBytes, options);
                    output.Append(current).Append("\r\n");
                    outputBytes += octets + newlineBytes;
                    current.Clear();
                    current.Append(' ');
                    octets = continuationBytes - equalsBytes;
                    if (moveEqualsToContinuation) {
                        current.Append('=');
                        octets += equalsBytes;
                    }
                }
                EnsureOutputLimit(outputBytes + octets + bytes + newlineBytes, options);
                current.Append(character, 0, length);
                octets += bytes;
                index += length;
            }
        }
        EnsureOutputLimit(outputBytes + octets + newlineBytes, options);
        output.Append(current).Append("\r\n");
        outputBytes += octets + newlineBytes;
    }

    private static bool IsQuotedPrintableProperty(ContentLineProperty property) =>
        property.Parameters.Any(parameter => parameter.Values.Count == 0 &&
            string.Equals(parameter.Name, "QUOTED-PRINTABLE", StringComparison.OrdinalIgnoreCase)) ||
        property.Parameters.Where(parameter => string.Equals(
                parameter.Name, "ENCODING", StringComparison.OrdinalIgnoreCase))
            .SelectMany(parameter => parameter.Values)
            .Any(value => string.Equals(value, "QUOTED-PRINTABLE", StringComparison.OrdinalIgnoreCase) ||
                          string.Equals(value, "QP", StringComparison.OrdinalIgnoreCase));

    private static void EnsureOutputLimit(long projectedBytes, ContentLineSaveOptions options) {
        if (projectedBytes > options.MaxOutputBytes)
            throw EmailLimit.Exceeded(nameof(ContentLineSaveOptions.MaxOutputBytes), projectedBytes, options.MaxOutputBytes);
    }

    private static int FindDelimiter(string value, char delimiter) {
        bool quoted = false;
        bool hasAmbiguousQuotes = HasNonStandardEscapedQuoteCandidate(value);
        bool[]? canFinishUnquoted = null;
        bool[]? canFinishQuoted = null;
        if (hasAmbiguousQuotes) {
            BuildQuoteReachability(value, delimiter, out canFinishUnquoted, out canFinishQuoted);
        }
        for (int index = 0; index < value.Length; index++) {
            if (value[index] == '"') {
                if (hasAmbiguousQuotes && IsBackslashQuote(value, index) &&
                    ShouldTreatAsEscapedQuote(quoted, index,
                        canFinishUnquoted!, canFinishQuoted!)) continue;
                quoted = !quoted;
            }
            else if (value[index] == delimiter && !quoted) return index;
        }
        return -1;
    }

    private static List<string> SplitDelimited(string value, char delimiter) => SplitDelimited(value, 0, value.Length, delimiter, null);

    private static List<string> SplitDelimited(string value, int start, int end, char delimiter, RepeatedText? known) {
        bool hasAmbiguousQuotes = HasNonStandardEscapedQuoteCandidate(value, start, end);
        if (hasAmbiguousQuotes && end - start != value.Length) return SplitDelimited(value.Substring(start, end - start), delimiter);
        var parts = new List<string>();
        bool quoted = false;
        bool[]? canFinishUnquoted = null;
        bool[]? canFinishQuoted = null;
        if (hasAmbiguousQuotes) {
            BuildQuoteReachability(value, null, out canFinishUnquoted, out canFinishQuoted);
        }
        for (int index = start; index < end; index++) {
            if (value[index] == '"') {
                if (hasAmbiguousQuotes && IsBackslashQuote(value, index) &&
                    ShouldTreatAsEscapedQuote(quoted, index,
                        canFinishUnquoted!, canFinishQuoted!)) continue;
                quoted = !quoted;
            }
            else if (value[index] == delimiter && !quoted) {
                parts.Add(known?.Get(value, start, index - start) ?? value.Substring(start, index - start));
                start = index + 1;
            }
        }
        if (quoted) throw new InvalidDataException("A quoted content-line parameter is unterminated.");
        parts.Add(known?.Get(value, start, end - start) ?? value.Substring(start, end - start));
        return parts;
    }

    private static string Unquote(string value) => value.Length >= 2 && value[0] == '"' && value[value.Length - 1] == '"'
        ? value.Substring(1, value.Length - 2)
        : value;

    /// <summary>
    /// Gives the same instance for text that a document repeats, such as names and the people of each changed occurrence.
    /// It remembers one text for each slot, so it never holds more than a few.
    /// </summary>
    private sealed class RepeatedText {
        private const int MaxLength = 64;
        private readonly string?[] _slots;

        internal RepeatedText(int documentLength) {
            int slots = 64;
            while (slots < 2048 && slots < documentLength / 64) slots *= 2;
            _slots = new string?[slots];
        }

        internal string Get(string text, int start, int length) {
            if (length == 0) return string.Empty;
            if (length > MaxLength) return text.Substring(start, length);
            uint hash = 2166136261;
            for (int index = start; index < start + length; index++) hash = unchecked((hash ^ text[index]) * 16777619);
            ref string? slot = ref _slots[(int)((hash ^ hash >> 16) & (uint)(_slots.Length - 1))];
            if (slot == null || slot.Length != length || string.CompareOrdinal(slot, 0, text, start, length) != 0) slot = text.Substring(start, length);
            return slot;
        }
    }

    private static bool HasNonStandardEscapedQuoteCandidate(string value) => HasNonStandardEscapedQuoteCandidate(value, 0, value.Length);

    private static bool HasNonStandardEscapedQuoteCandidate(string value, int start, int end) {
        for (int index = start; index < end; index++) {
            if (value[index] == '"' && IsBackslashQuote(value, index)) return true;
        }
        return false;
    }

    private static bool IsBackslashQuote(string value, int index) =>
        index > 0 && value[index - 1] == '\\';

    private static void BuildQuoteReachability(string value, char? terminalDelimiter,
        out bool[] canFinishUnquoted, out bool[] canFinishQuoted) {
        canFinishUnquoted = new bool[value.Length + 1];
        canFinishQuoted = new bool[value.Length + 1];
        if (!terminalDelimiter.HasValue) canFinishUnquoted[value.Length] = true;
        for (int index = value.Length - 1; index >= 0; index--) {
            if (terminalDelimiter.HasValue && value[index] == terminalDelimiter.Value) {
                canFinishUnquoted[index] = true;
                canFinishQuoted[index] = canFinishQuoted[index + 1];
            } else if (value[index] == '"') {
                if (IsBackslashQuote(value, index)) {
                    bool reachable = canFinishUnquoted[index + 1] || canFinishQuoted[index + 1];
                    canFinishUnquoted[index] = reachable;
                    canFinishQuoted[index] = reachable;
                } else {
                    canFinishUnquoted[index] = canFinishQuoted[index + 1];
                    canFinishQuoted[index] = canFinishUnquoted[index + 1];
                }
            } else {
                canFinishUnquoted[index] = canFinishUnquoted[index + 1];
                canFinishQuoted[index] = canFinishQuoted[index + 1];
            }
        }
    }

    private static bool ShouldTreatAsEscapedQuote(bool quoted, int index,
        bool[] canFinishUnquoted, bool[] canFinishQuoted) {
        int next = index + 1;
        bool canStay = quoted ? canFinishQuoted[next] : canFinishUnquoted[next];
        bool canToggle = quoted ? canFinishUnquoted[next] : canFinishQuoted[next];
        return quoted ? canStay || !canToggle : !canToggle && canStay;
    }

    private static string DecodeParameter(string value, bool decodeLegacyQuotedBackslashes,
        bool decodeRfc6868Parameters) {
        if (value.IndexOf('^') < 0 && value.IndexOf('\\') < 0) return value;
        var result = new StringBuilder(value.Length);
        for (int index = 0; index < value.Length; index++) {
            if (decodeLegacyQuotedBackslashes && value[index] == '\\' && index + 1 < value.Length) {
                char escaped = value[index + 1];
                if (escaped == '"') {
                    result.Append(escaped);
                    index++;
                    continue;
                }
            }
            if (!decodeRfc6868Parameters || value[index] != '^' || index + 1 >= value.Length) {
                result.Append(value[index]);
                continue;
            }
            char next = value[index + 1];
            if (next == '^') { result.Append('^'); index++; }
            else if (next == 'n' || next == 'N') { result.Append('\n'); index++; }
            else if (next == '\'') { result.Append('"'); index++; }
            else result.Append('^');
        }
        return result.ToString();
    }

    internal static void DecodeRfc6868Parameters(ContentLineComponent component) {
        foreach (ContentLineProperty property in component.Properties) {
            foreach (ContentLineParameter parameter in property.Parameters) {
                for (int index = 0; index < parameter.Values.Count; index++) {
                    parameter.Values[index] = DecodeParameter(parameter.Values[index] ?? string.Empty,
                        decodeLegacyQuotedBackslashes: false, decodeRfc6868Parameters: true);
                }
            }
        }
        foreach (ContentLineComponent child in component.Components)
            DecodeRfc6868Parameters(child);
    }

    private static string EncodeParameter(string value, ContentLineParameterEncoding parameterEncoding) {
        foreach (char character in value) {
            if (character < '\u0020' && character != '\t' && character != '\r' && character != '\n' ||
                character == '\u007F') {
                throw new InvalidDataException(
                    "A content-line parameter value cannot contain an ASCII control character other than HTAB " +
                    "or a line break representable by RFC 6868.");
            }
        }
        if (parameterEncoding == ContentLineParameterEncoding.Legacy) {
            if (value.IndexOfAny(new[] { '\r', '\n' }) >= 0) {
                throw new InvalidDataException(
                    "A legacy content-line parameter contains a line break that its syntax cannot represent.");
            }
            bool legacyQuote = value.IndexOfAny(new[] { ':', ';', ',', '"' }) >= 0 ||
                (value.Length > 0 && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1])));
            string legacyEncoded = value.Replace("\"", "\\\"");
            return legacyQuote ? "\"" + legacyEncoded + "\"" : legacyEncoded;
        }
        string encoded = value.Replace("^", "^^").Replace("\r\n", "^n").Replace("\r", "^n")
            .Replace("\n", "^n").Replace("\"", "^'");
        bool quote = encoded.IndexOfAny(new[] { ':', ';', ',' }) >= 0 ||
            (encoded.Length > 0 && (char.IsWhiteSpace(encoded[0]) || char.IsWhiteSpace(encoded[encoded.Length - 1])));
        return quote ? "\"" + encoded + "\"" : encoded;
    }
}

internal static class ContentLineSyntax {
    internal static bool IsToken(string? value) {
        if (value == null || value.Length == 0) return false;
        foreach (char character in value) {
            if (character >= 'A' && character <= 'Z' ||
                character >= 'a' && character <= 'z' ||
                character >= '0' && character <= '9' ||
                character == '-') continue;
            return false;
        }
        return true;
    }

    internal static string RequireToken(string value, string parameterName) {
        if (string.IsNullOrWhiteSpace(value))
            throw new ArgumentException("A content-line token cannot be empty.", parameterName);
        if (!IsToken(value))
            throw new ArgumentException("A content-line token contains an invalid character.", parameterName);
        return value;
    }
}
