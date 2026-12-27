namespace OfficeIMO.Email;

/// <summary>Whether transport signatures were verified for an explanation.</summary>
public enum EmailSignatureVerificationStatus {
    /// <summary>The caller supplied no key resolver and signature verifier.</summary>
    NotRequested = 0,
    /// <summary>
    /// The original message bytes are not available: the message was loaded without
    /// <see cref="EmailLoadOptions.PreserveRawSource"/>, was edited, or comes from a format that does not keep them.
    /// </summary>
    SourceUnavailable = 1,
    /// <summary>The signatures were verified over the original message bytes; see the DKIM and ARC results.</summary>
    Performed = 2
}

/// <summary>
/// Authentication of a message. <see cref="Dkim"/> and <see cref="Arc"/> hold what was verified here;
/// <see cref="HeaderClaims"/> holds what header fields state about checks made elsewhere.
/// </summary>
public sealed class EmailAuthenticationSummary {
    internal EmailAuthenticationSummary(EmailSignatureVerificationStatus verification, EmailDkimVerificationResult? dkim,
        EmailArcVerificationResult? arc, IReadOnlyList<EmailAuthenticationClaim> headerClaims) {
        Verification = verification;
        Dkim = dkim;
        Arc = arc;
        HeaderClaims = headerClaims;
    }

    /// <summary>Whether signatures were verified here.</summary>
    public EmailSignatureVerificationStatus Verification { get; }

    /// <summary>DKIM signatures verified here; null unless <see cref="Verification"/> is performed.</summary>
    public EmailDkimVerificationResult? Dkim { get; }

    /// <summary>ARC chain verified here; null unless <see cref="Verification"/> is performed.</summary>
    public EmailArcVerificationResult? Arc { get; }

    /// <summary>
    /// Results stated by Authentication-Results and ARC-Authentication-Results header fields, top first. They were not checked
    /// here. Trust only fields added by your own mail servers, because a sender can add any others.
    /// </summary>
    public IReadOnlyList<EmailAuthenticationClaim> HeaderClaims { get; }
}

/// <summary>One parsed Authentication-Results field (RFC 8601). It is a statement by its author, not a verified result.</summary>
public sealed class EmailAuthenticationClaim {
    internal EmailAuthenticationClaim(string headerName, int headerIndex) {
        HeaderName = headerName;
        HeaderIndex = headerIndex;
    }

    /// <summary>Header field name.</summary>
    public string HeaderName { get; }

    /// <summary>Position among all header fields of the message, or among the same fields of an abuse report, top first.</summary>
    public int HeaderIndex { get; }

    /// <summary>ARC instance for ARC-Authentication-Results; otherwise null.</summary>
    public int? ArcInstance { get; internal set; }

    /// <summary>Name of the server that states the results; null when the field leaves it out.</summary>
    public string? AuthenticationServer { get; internal set; }

    /// <summary>Stated results in source order.</summary>
    public IReadOnlyList<EmailAuthenticationClaimResult> Results { get; internal set; } = Array.Empty<EmailAuthenticationClaimResult>();

    /// <summary>True when some of the field did not follow RFC 8601 and was left out.</summary>
    public bool IsMalformed { get; internal set; }

    /// <summary>True when the field is longer or has more results or properties than are read. The rest is left out.</summary>
    public bool WasTruncated { get; internal set; }
}

/// <summary>One stated authentication result, such as <c>dkim=pass header.d=example.com</c>.</summary>
public sealed class EmailAuthenticationClaimResult {
    internal EmailAuthenticationClaimResult(string method, string result) {
        Method = method;
        Result = result;
    }

    /// <summary>Method in lowercase without its version, such as <c>spf</c>, <c>dkim</c> or <c>dmarc</c>.</summary>
    public string Method { get; }

    /// <summary>Result in lowercase, such as <c>pass</c> or <c>fail</c>.</summary>
    public string Result { get; }

    /// <summary>Stated reason.</summary>
    public string? Reason { get; internal set; }

    /// <summary>Properties the result is based on, in source order.</summary>
    public IReadOnlyList<EmailAuthenticationClaimProperty> Properties { get; internal set; } = Array.Empty<EmailAuthenticationClaimProperty>();
}

/// <summary>One property of a stated result, such as <c>smtp.mailfrom=user@example.com</c>.</summary>
public sealed class EmailAuthenticationClaimProperty {
    internal EmailAuthenticationClaimProperty(string name, string value) {
        Name = name;
        Value = value;
    }

    /// <summary>Property name in lowercase, usually with its type, such as <c>header.d</c>.</summary>
    public string Name { get; }

    /// <summary>Property value.</summary>
    public string Value { get; }
}

/// <summary>Reads Authentication-Results field values (RFC 8601 section 2.2) in one pass.</summary>
internal static class EmailAuthenticationResultsParser {
    internal const int MaxHeaders = 50;
    private const int MaxFieldCharacters = 65536;
    private const int MaxResults = 100;
    private const int MaxProperties = 50;

    internal static EmailAuthenticationClaim Parse(string headerName, int headerIndex, string value) {
        var claim = new EmailAuthenticationClaim(headerName, headerIndex);
        if (value.Length > MaxFieldCharacters) {
            value = value.Substring(0, MaxFieldCharacters);
            claim.WasTruncated = true;
        }
        if (headerName.Equals("ARC-Authentication-Results", StringComparison.OrdinalIgnoreCase)) {
            int instance = EmailArc.ReadAuthenticationResultsInstance(value, out string? payload);
            if (instance == 0) claim.IsMalformed = true;
            else claim.ArcInstance = instance;
            value = payload ?? value;
        }
        value = MimeDateParser.RemoveComments(value, out int unclosed);
        if (unclosed >= 0) {
            value = value.Substring(0, unclosed);
            claim.IsMalformed = true;
        }

        var results = new List<EmailAuthenticationClaimResult>();
        int position = 0;
        bool first = true;
        while (position < value.Length) {
            EmailAuthenticationClaimResult? result = null;
            var properties = new List<EmailAuthenticationClaimProperty>();
            int word = 0;
            // One segment up to the next semicolon outside a quoted string.
            while (TryReadPair(value, ref position, out string name, out string? pairValue)) {
                if (pairValue == null) {
                    if (first && word == 0) claim.AuthenticationServer = name;
                    else if (!(first && word == 1 && name.All(character => character is >= '0' and <= '9')) &&
                        !(word == 0 && name.Equals("none", StringComparison.OrdinalIgnoreCase))) claim.IsMalformed = true;
                } else if (result == null) {
                    int version = name.IndexOf('/');
                    string method = (version < 0 ? name : name.Substring(0, version)).Trim().ToLowerInvariant();
                    if (method.Length == 0 || pairValue.Length == 0) {
                        claim.IsMalformed = true;
                    } else if (results.Count >= MaxResults) {
                        claim.WasTruncated = true;
                    } else {
                        result = new EmailAuthenticationClaimResult(method, pairValue.ToLowerInvariant());
                        results.Add(result);
                    }
                } else if (name.Equals("reason", StringComparison.OrdinalIgnoreCase)) {
                    result.Reason = pairValue;
                } else if (properties.Count < MaxProperties) {
                    properties.Add(new EmailAuthenticationClaimProperty(name.ToLowerInvariant(), pairValue));
                } else {
                    claim.WasTruncated = true;
                }
                word++;
            }
            if (result != null && properties.Count > 0) result.Properties = properties;
            first = false;
        }
        claim.Results = results;
        return claim;
    }

    // Reads "name" or "name = value". Returns false at the end of the segment, after its semicolon.
    private static bool TryReadPair(string value, ref int position, out string name, out string? pairValue) {
        name = string.Empty;
        pairValue = null;
        SkipWhiteSpace(value, ref position);
        if (position >= value.Length) return false;
        if (value[position] == ';') {
            position++;
            return false;
        }
        name = ReadToken(value, ref position, stopAtEquals: true);
        int afterName = position;
        SkipWhiteSpace(value, ref position);
        if (position < value.Length && value[position] == '=') {
            position++;
            SkipWhiteSpace(value, ref position);
            pairValue = ReadToken(value, ref position, stopAtEquals: false);
        } else {
            position = afterName;
        }
        return true;
    }

    private static string ReadToken(string value, ref int position, bool stopAtEquals) {
        var token = new StringBuilder();
        while (position < value.Length) {
            char character = value[position];
            if (char.IsWhiteSpace(character) || character == ';' || stopAtEquals && character == '=') break;
            position++;
            if (character != '"') {
                token.Append(character);
                continue;
            }
            while (position < value.Length && value[position] != '"') {
                if (value[position] == '\\' && position + 1 < value.Length) position++;
                token.Append(value[position++]);
            }
            if (position < value.Length) position++;
        }
        return token.ToString();
    }

    private static void SkipWhiteSpace(string value, ref int position) {
        while (position < value.Length && char.IsWhiteSpace(value[position])) position++;
    }
}
