namespace OfficeIMO.Email;

internal static class MimeValueParser {
    internal const string DuplicateSecurityParameterDiagnosticCode = "EMAIL_MIME_PARAMETER_DUPLICATE";
    internal const string ParameterContinuationGapDiagnosticCode = "EMAIL_MIME_PARAMETER_CONTINUATION_GAP";
    internal const string InvalidExtendedParameterDiagnosticCode = "EMAIL_MIME_PARAMETER_EXTENDED_INVALID";
    private static readonly HashSet<string> SecurityRelevantParameters = new HashSet<string>(
        new[] {
            "boundary", "charset", "start", "type", "protocol", "micalg", "smime-type",
            "name", "filename", "format", "delsp", "method", "profile"
        },
        StringComparer.OrdinalIgnoreCase);

    internal static MimeValue Parse(string? input, string defaultValue, IList<EmailDiagnostic> diagnostics, string location) {
        if (string.IsNullOrWhiteSpace(input)) return new MimeValue(defaultValue);
        List<string> segments = Split(input!);
        MimeValue result = new MimeValue(segments[0].Trim().ToLowerInvariant());
        HashSet<string> extendedParameters = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        Dictionary<string, SortedDictionary<int, ContinuationPart>> continuations =
            new Dictionary<string, SortedDictionary<int, ContinuationPart>>(StringComparer.OrdinalIgnoreCase);
        var scalarParameters = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var continuationSegments = new Dictionary<string, HashSet<int>>(StringComparer.OrdinalIgnoreCase);
        var reportedDuplicates = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        for (int i = 1; i < segments.Count; i++) {
            int equals = segments[i].IndexOf('=');
            if (equals <= 0) continue;
            string name = segments[i].Substring(0, equals).Trim();
            string value = Unquote(segments[i].Substring(equals + 1).Trim());
            bool encoded = name.EndsWith("*", StringComparison.Ordinal);
            string baseName = name.TrimEnd('*');

            int star = baseName.LastIndexOf('*');
            if (star > 0 && int.TryParse(baseName.Substring(star + 1), NumberStyles.None, CultureInfo.InvariantCulture, out int part)) {
                string continuationName = baseName.Substring(0, star);
                if (SecurityRelevantParameters.Contains(continuationName)) {
                    if (!continuationSegments.TryGetValue(continuationName, out HashSet<int>? seenParts)) {
                        seenParts = new HashSet<int>();
                        continuationSegments[continuationName] = seenParts;
                    }
                    if (scalarParameters.Contains(continuationName) || !seenParts.Add(part)) {
                        ReportDuplicateSecurityParameter(continuationName, diagnostics, location, reportedDuplicates);
                    }
                }
                SortedDictionary<int, ContinuationPart> values;
                if (!continuations.TryGetValue(continuationName, out values!)) {
                    values = new SortedDictionary<int, ContinuationPart>();
                    continuations[continuationName] = values;
                }
                values[part] = new ContinuationPart(value, encoded);
            } else {
                if (SecurityRelevantParameters.Contains(baseName)
                    && (!scalarParameters.Add(baseName) || continuationSegments.ContainsKey(baseName))) {
                    ReportDuplicateSecurityParameter(baseName, diagnostics, location, reportedDuplicates);
                }
                if (encoded) {
                    result.Parameters[baseName] = DecodeExtended(value, baseName, diagnostics, location);
                    extendedParameters.Add(baseName);
                } else if (!extendedParameters.Contains(baseName)) {
                    result.Parameters[baseName] = value;
                }
            }
        }

        foreach (KeyValuePair<string, SortedDictionary<int, ContinuationPart>> continuation in continuations) {
            StringBuilder builder = new StringBuilder();
            StringBuilder encodedRun = new StringBuilder();
            int expected = 0;
            bool sawEncoded = false;
            bool sawUnencoded = false;
            string continuationCharset = "utf-8";
            foreach (KeyValuePair<int, ContinuationPart> part in continuation.Value) {
                if (part.Key != expected) {
                    diagnostics.Add(new EmailDiagnostic(ParameterContinuationGapDiagnosticCode,
                        string.Concat("Parameter '", continuation.Key, "' has a missing continuation segment."),
                        OfficeDiagnosticSeverity.Warning, location));
                    expected = part.Key;
                }
                if (part.Value.Encoded) {
                    sawEncoded = true;
                    encodedRun.Append(part.Value.Value);
                } else {
                    sawUnencoded = true;
                    AppendDecodedContinuationRun(
                        builder,
                        encodedRun,
                        continuation.Key,
                        diagnostics,
                        location,
                        ref continuationCharset);
                    builder.Append(part.Value.Value);
                }
                expected++;
            }
            AppendDecodedContinuationRun(
                builder,
                encodedRun,
                continuation.Key,
                diagnostics,
                location,
                ref continuationCharset);
            if (sawEncoded) {
                if (sawUnencoded && SecurityRelevantParameters.Contains(continuation.Key)) {
                    ReportInvalidExtendedParameter(continuation.Key, diagnostics, location);
                }
                result.Parameters[continuation.Key] = builder.ToString();
                extendedParameters.Add(continuation.Key);
            } else if (!extendedParameters.Contains(continuation.Key)) {
                result.Parameters[continuation.Key] = builder.ToString();
            }
        }
        return result;
    }

    private static void AppendDecodedContinuationRun(
        StringBuilder output,
        StringBuilder encodedRun,
        string parameterName,
        IList<EmailDiagnostic> diagnostics,
        string location,
        ref string charset) {
        if (encodedRun.Length == 0) return;
        output.Append(DecodeExtended(
            encodedRun.ToString(),
            parameterName,
            diagnostics,
            location,
            charset,
            out charset));
        encodedRun.Clear();
    }

    private static void ReportDuplicateSecurityParameter(
        string name,
        IList<EmailDiagnostic> diagnostics,
        string location,
        ISet<string> reported) {
        if (!reported.Add(name)) return;
        diagnostics.Add(new EmailDiagnostic(
            DuplicateSecurityParameterDiagnosticCode,
            string.Concat("MIME parameter '", name, "' is declared more than once."),
            OfficeDiagnosticSeverity.Warning,
            location));
    }

    private static string DecodeExtended(
        string value,
        string parameterName,
        IList<EmailDiagnostic> diagnostics,
        string location) => DecodeExtended(
            value,
            parameterName,
            diagnostics,
            location,
            "utf-8",
            out _);

    private static string DecodeExtended(
        string value,
        string parameterName,
        IList<EmailDiagnostic> diagnostics,
        string location,
        string defaultCharset,
        out string resolvedCharset) {
        string charset = defaultCharset;
        string payload = value;
        int first = value.IndexOf('\'');
        int second = first >= 0 ? value.IndexOf('\'', first + 1) : -1;
        if (first >= 0 && second > first) {
            // RFC 2231 lets the charset be left blank, as in ''name, which still ends the prefix
            if (first > 0) charset = value.Substring(0, first);
            payload = value.Substring(second + 1);
        }
        resolvedCharset = charset;

        bool invalid = false;
        using (MemoryStream output = new MemoryStream(payload.Length)) {
            for (int i = 0; i < payload.Length; i++) {
                if (payload[i] == '%' && i + 2 < payload.Length && byte.TryParse(payload.Substring(i + 1, 2),
                    NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte decoded)) {
                    output.WriteByte(decoded);
                    i += 2;
                } else {
                    if (payload[i] == '%' || payload[i] > 0x7f) invalid = true;
                    output.WriteByte((byte)payload[i]);
                }
            }
            byte[] bytes = output.ToArray();
            if (MimeTextCodec.TryDecodeTextStrict(bytes, charset, out string decodedText)) {
                if (invalid && SecurityRelevantParameters.Contains(parameterName)) {
                    ReportInvalidExtendedParameter(parameterName, diagnostics, location);
                }
                return decodedText;
            }

            if (SecurityRelevantParameters.Contains(parameterName)) {
                ReportInvalidExtendedParameter(parameterName, diagnostics, location);
            }
            return MimeTextCodec.DecodeText(bytes, charset, diagnostics, location);
        }
    }

    private static void ReportInvalidExtendedParameter(
        string parameterName,
        ICollection<EmailDiagnostic> diagnostics,
        string location) {
        diagnostics.Add(new EmailDiagnostic(
            InvalidExtendedParameterDiagnosticCode,
            string.Concat("MIME parameter '", parameterName, "' has an invalid extended value."),
            OfficeDiagnosticSeverity.Warning,
            location));
    }

    private static List<string> Split(string input) {
        List<string> segments = new List<string>();
        StringBuilder current = new StringBuilder();
        bool quoted = false;
        bool escaped = false;
        foreach (char character in input) {
            if (escaped) {
                current.Append(character);
                escaped = false;
            } else if (character == '\\' && quoted) {
                current.Append(character);
                escaped = true;
            } else if (character == '"') {
                current.Append(character);
                quoted = !quoted;
            } else if (character == ';' && !quoted) {
                segments.Add(current.ToString());
                current.Clear();
            } else {
                current.Append(character);
            }
        }
        segments.Add(current.ToString());
        return segments;
    }

    private static string Unquote(string value) {
        if (value.Length >= 2 && value[0] == '"' && value[value.Length - 1] == '"') {
            return value.Substring(1, value.Length - 2).Replace("\\\"", "\"").Replace("\\\\", "\\");
        }
        return value;
    }

    private sealed class ContinuationPart {
        internal ContinuationPart(string value, bool encoded) {
            Value = value;
            Encoded = encoded;
        }

        internal string Value { get; }

        internal bool Encoded { get; }
    }
}
