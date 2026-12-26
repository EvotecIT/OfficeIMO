namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    private static bool IsAngleAutolinkStart(string text, int start) {
        if (start < 0 || start >= text.Length) return false;
        if (text[start] != '<') return false;
        return TryParseAngleAutolink(text, start, out _, out _, out _);
    }

    private static bool TryParseAngleAutolink(string text, int start, out int consumed, out string label, out string href) {
        consumed = 0;
        label = href = string.Empty;
        if (start < 0 || start >= text.Length || text[start] != '<') return false;
        // Autolinks can't contain '<', whitespace or controls, so stop at the first of those rather
        // than searching the rest of the text for '>' from every '<'.
        int gt = -1;
        for (int i = start + 1; i < text.Length; i++) {
            char c = text[i];
            if (c == '>') {
                gt = i;
                break;
            }

            if (c == '<' || char.IsWhiteSpace(c) || char.IsControl(c)) return false;
        }

        if (gt < 0) return false;
        if (gt == start + 1) return false;

        var inner = text.Substring(start + 1, gt - (start + 1));

        // URL form
        if (inner.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
            inner.StartsWith("https://", StringComparison.OrdinalIgnoreCase)) {
            label = inner;
            href = inner;
            consumed = gt - start + 1;
            return true;
        }

        if (inner.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase)) {
            label = inner;
            href = inner;
            consumed = gt - start + 1;
            return true;
        }

        if (TryGetScheme(inner, out var scheme) && IsUriAngleAutolink(inner, scheme)) {
            label = inner;
            href = inner;
            consumed = gt - start + 1;
            return true;
        }

        // Email form
        if (IsEmailAutolinkAddress(inner)) {
            label = inner;
            href = "mailto:" + inner;
            consumed = gt - start + 1;
            return true;
        }

        return false;
    }

    private static bool IsUriAngleAutolink(string inner, string scheme) {
        if (string.IsNullOrEmpty(inner) || string.IsNullOrEmpty(scheme)) return false;

        // Match CommonMark-style absolute URI autolinks instead of limiting support to scheme://...
        // This keeps tel:, urn:, xmpp:, etc. on the same policy-controlled path as http(s)/mailto.
        if (scheme.Length < 2 || scheme.Length > 32) return false;
        if (inner.Length <= scheme.Length || inner[scheme.Length] != ':') return false;

        for (int i = scheme.Length + 1; i < inner.Length; i++) {
            char c = inner[i];
            if (char.IsWhiteSpace(c) || char.IsControl(c) || c == '<' || c == '>') return false;
        }

        return true;
    }

    // The address inside "<...>" as the CommonMark specification defines it. A bare address in text has to pass
    // the narrower LooksLikeEmail.
    private static bool IsEmailAutolinkAddress(string address) {
        int at = address.IndexOf('@');
        if (at <= 0 || at == address.Length - 1) return false;
        for (int i = 0; i < at; i++) {
            if (!(IsAsciiLetter(address[i]) || address[i] is >= '0' and <= '9') && ".!#$%&'*+/=?^_`{|}~-".IndexOf(address[i]) < 0) return false;
        }

        int labelStart = at + 1;
        for (int i = labelStart; i <= address.Length; i++) {
            if (i < address.Length && address[i] != '.') {
                if (!(IsAsciiLetter(address[i]) || address[i] is >= '0' and <= '9') && address[i] != '-') return false;
                continue;
            }

            if (i == labelStart || i - labelStart > 63 || address[labelStart] == '-' || address[i - 1] == '-') return false;
            labelStart = i + 1;
        }

        return true;
    }

    private static bool LooksLikeEmail(string s) {
        if (string.IsNullOrEmpty(s)) return false;
        int at = s.IndexOf('@');
        if (at <= 0 || at == s.Length - 1) return false;
        // Reject "mailto:" which is a URL form and will be handled above if ever enabled.
        if (s.IndexOf(':') >= 0) return false;

        string domain = s.Substring(at + 1);
        // Require at least one '.' in domain and not at the ends.
        int dot = domain.IndexOf('.');
        if (dot <= 0 || dot == domain.Length - 1) return false;
        if (!char.IsLetterOrDigit(domain[domain.Length - 1])) return false;

        // Basic character checks (no spaces/control already enforced by caller).
        for (int i = 0; i < s.Length; i++) {
            char c = s[i];
            if (c == '@') continue;
            if (i > at && c == '+') return false;
            if (c == '.' || c == '-' || c == '_' || c == '+') continue;
            if (char.IsLetterOrDigit(c)) continue;
            return false;
        }
        return true;
    }

    private static readonly MarkdownLoadOptions s_defaultAddressOptions = MarkdownLoadOptions.CreateOfficeIMOProfile();
    private static readonly MarkdownLoadOptions s_gitHubAddressOptions = MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile();

    /// <summary>Finds the first address in a word, when both the default and the GitHub profile make it a link without any markup.</summary>
    internal static bool TryFindBareAddress(string word, out int start, out int end) {
        end = 0;
        start = word.IndexOf("www.", StringComparison.OrdinalIgnoreCase);
        int scheme = word.IndexOf("://", StringComparison.Ordinal);
        while (scheme > 0 && char.IsLetter(word[scheme - 1])) scheme--;
        if (scheme >= 0 && (start < 0 || scheme < start)) start = scheme;
        if (start < 0
            || !StartsWithAddress(word, start, s_defaultAddressOptions, out int defaultEnd)
            || !StartsWithAddress(word, start, s_gitHubAddressOptions, out int gitHubEnd)) return false;
        end = Math.Min(defaultEnd, gitHubEnd);
        return true;
    }

    private static bool StartsWithAddress(string text, int start, MarkdownLoadOptions options, out int end) =>
        StartsWithHttp(text, start, options, out end) || StartsWithWww(text, start, options, out end);

    private static bool StartsWithHttp(string text, int start, MarkdownLoadOptions options, out int end) {
        end = start;
        if (start + 7 > text.Length) return false;
        // Require a boundary on the left so we don't linkify inside longer words.
        if (HasInvalidAutolinkLeftBoundary(text, start, options)) return false;
        if (IsAfterInvalidReferenceDefinitionPrefix(text, start)) return false;
        if (!(StartsWithOrdinal(text, start, "http://") || StartsWithOrdinal(text, start, "https://"))) return false;
        int rawEnd = ConsumeLiteralUrl(text, start, options);
        int i = TrimTrailingAutolinkPunctuation(text, start, rawEnd, options);
        if (ShouldRejectUnmatchedOpeningSingleQuote(text, start, rawEnd, i)) return false;
        if (options.AutolinkRejectUserInfoAuthority && AutolinkAuthorityContainsUserInfo(text, start, i)) return false;
        if (options.AutolinkRejectUnderscoreInUrlHost && AutolinkAuthorityHostContainsUnderscore(text, start, i)) return false;
        if (!options.AutolinkAllowQueryAndFragmentSpecialCharacters && ShouldRejectQueryFragmentSpecialCharsAutolink(text, start, i)) return false;
        if (!options.AutolinkAllowBalancedParenthesesWithTrailingPunctuation && ShouldRejectAmbiguousTrailingParen(text, start, rawEnd, i)) return false;
        if (!options.AutolinkAllowDomainWithoutPeriod && !HttpAutolinkHasDomainPeriod(text, start, i)) return false;
        end = i; return end > start + 7;
    }

    private static bool StartsWithWww(string text, int start, MarkdownLoadOptions options, out int end) {
        end = start;
        if (start + 4 > text.Length) return false;
        if (HasInvalidAutolinkLeftBoundary(text, start, options)) return false;
        if (IsAfterInvalidReferenceDefinitionPrefix(text, start)) return false;
        if (options.AutolinkRequireLowercaseWwwPrefix) {
            if (!StartsWithOrdinal(text, start, "www.")) return false;
        } else if (!StartsWithOrdinalIgnoreCase(text, start, "www.")) return false;

        int rawEnd = ConsumeLiteralUrl(text, start, options);
        int i = TrimTrailingAutolinkPunctuation(text, start, rawEnd, options);
        int scanEnd = rawEnd;
        if (ShouldRejectUnmatchedOpeningSingleQuote(text, start, rawEnd, i)) return false;
        if (options.AutolinkRejectUserInfoAuthority && AutolinkAuthorityContainsUserInfo(text, start, i)) return false;
        if (!options.AutolinkAllowQueryAndFragmentSpecialCharacters && ShouldRejectQueryFragmentSpecialCharsAutolink(text, start, i)) return false;
        if (!options.AutolinkAllowBalancedParenthesesWithTrailingPunctuation && ShouldRejectAmbiguousTrailingParen(text, start, rawEnd, i)) return false;

        // Must include at least one dot after the www.
        var token = text.Substring(start, i - start);
        if (token.Length <= 4) return false;
        if (!options.AutolinkAllowDomainWithoutPeriod && token.IndexOf('.', 4) < 0) return false;
        if (!IsGfmWwwHostAllowed(
            token,
            options.AutolinkAllowDomainWithoutPeriod,
            options.AutolinkRejectUnderscoreInWwwHost,
            options.AutolinkRejectUnderscoreInWwwSubdomainLabels)) return false;

        // Right boundary: avoid linking as part of an identifier-like token.
        if (scanEnd < text.Length && IsEmailChar(text[scanEnd])) return false;

        end = i;
        return end > start + 4;
    }

    private static bool IsGfmWwwHostAllowed(
        string token,
        bool allowDomainWithoutPeriod,
        bool rejectUnderscoreInHost,
        bool rejectUnderscoreInSubdomainLabels) {
        if (string.IsNullOrEmpty(token) || !token.StartsWith("www.", StringComparison.OrdinalIgnoreCase)) return false;

        int hostEnd = token.Length;
        for (int i = 4; i < token.Length; i++) {
            char c = token[i];
            if (c == '/' || c == '?' || c == '#') {
                hostEnd = i;
                break;
            }
        }

        if (hostEnd <= 4) return false;

        string host = token.Substring(0, hostEnd);
        string[] labels = host.Split('.');
        if (labels.Length < (allowDomainWithoutPeriod ? 2 : 3)) return false;

        for (int i = 1; i < labels.Length; i++) {
            string label = labels[i];
            if (label.Length == 0) {
                return false;
            }

            if (rejectUnderscoreInHost && label.IndexOf('_') >= 0) {
                return false;
            }

            if (!rejectUnderscoreInHost &&
                rejectUnderscoreInSubdomainLabels &&
                i >= 2 &&
                label.IndexOf('_') >= 0) {
                return false;
            }

        }

        return true;
    }

    private static bool AutolinkAuthorityContainsUserInfo(string text, int start, int end) {
        if (string.IsNullOrEmpty(text) || start < 0 || end <= start || end > text.Length) return false;

        int authorityStart = start;
        int schemeSeparator = text.IndexOf("://", start, end - start, StringComparison.Ordinal);
        if (schemeSeparator >= start) {
            authorityStart = schemeSeparator + 3;
        }

        int authorityEnd = end;
        for (int i = authorityStart; i < end; i++) {
            char c = text[i];
            if (c == '/' || c == '?' || c == '#') {
                authorityEnd = i;
                break;
            }
        }

        return text.IndexOf('@', authorityStart, authorityEnd - authorityStart) >= 0;
    }

    private static bool AutolinkAuthorityHostContainsUnderscore(string text, int start, int end) {
        if (string.IsNullOrEmpty(text) || start < 0 || end <= start || end > text.Length) return false;

        int schemeSeparator = text.IndexOf("://", start, end - start, StringComparison.Ordinal);
        if (schemeSeparator < start) return false;

        int authorityStart = schemeSeparator + 3;
        int authorityEnd = end;
        for (int i = authorityStart; i < end; i++) {
            char c = text[i];
            if (c == '/' || c == '?' || c == '#') {
                authorityEnd = i;
                break;
            }
        }

        if (authorityEnd <= authorityStart) return false;

        int hostStart = authorityStart;
        int at = text.LastIndexOf('@', authorityEnd - 1, authorityEnd - authorityStart);
        if (at >= authorityStart) {
            hostStart = at + 1;
        }

        int hostEnd = authorityEnd;
        for (int i = hostStart; i < authorityEnd; i++) {
            if (text[i] == ':') {
                hostEnd = i;
                break;
            }
        }

        return hostEnd > hostStart && text.IndexOf('_', hostStart, hostEnd - hostStart) >= 0;
    }

    private static bool TryConsumeBareSchemeAutolink(string text, int start, MarkdownLoadOptions options, out int end, out string label, out string href) {
        end = start;
        label = href = string.Empty;
        if (start < 0 || start >= text.Length) return false;
        // Plain text reaches here at every f, m, t and x; two characters rule out every scheme.
        if (!CanStartBareScheme(text, start)) return false;
        if (HasInvalidAutolinkLeftBoundary(text, start, options)) return false;
        if (IsAfterInvalidReferenceDefinitionPrefix(text, start)) return false;

        if (IsBareSchemePrefixEnabled(options, "mailto:") &&
            StartsWithAutolinkScheme(text, start, "mailto:", options)) {
            if (ShouldRejectBareSchemeAfterOpeningSingleQuote(text, start, options)) return false;
            int emailStart = start + "mailto:".Length;
            if (!TryConsumeBareMailtoAddress(text, emailStart, options, out int emailEnd, out string email)) return false;
            end = emailEnd;
            label = options.AutolinkBareMailtoDisplayAddressOnly
                ? email
                : text.Substring(start, end - start);
            href = "mailto:" + email;
            return true;
        }

        if (IsBareSchemePrefixEnabled(options, "ftp://") &&
            StartsWithAutolinkScheme(text, start, "ftp://", options)) {
            int rawEnd = ConsumeLiteralUrl(text, start, options);
            int i = TrimTrailingAutolinkPunctuation(text, start, rawEnd, options);
            if (ShouldRejectUnmatchedOpeningSingleQuote(text, start, rawEnd, i)) return false;
            if (options.AutolinkRejectUserInfoAuthority && AutolinkAuthorityContainsUserInfo(text, start, i)) return false;
            if (options.AutolinkRejectUnderscoreInUrlHost && AutolinkAuthorityHostContainsUnderscore(text, start, i)) return false;
            if (!options.AutolinkAllowQueryAndFragmentSpecialCharacters && ShouldRejectQueryFragmentSpecialCharsAutolink(text, start, i)) return false;
            if (!options.AutolinkAllowBalancedParenthesesWithTrailingPunctuation && ShouldRejectAmbiguousTrailingParen(text, start, rawEnd, i)) return false;
            if (!options.AutolinkAllowDomainWithoutPeriod && !HttpAutolinkHasDomainPeriod(text, start, i)) return false;
            if (i <= start + "ftp://".Length) return false;
            end = i;
            label = text.Substring(start, end - start);
            href = label;
            return true;
        }

        if (IsBareSchemePrefixEnabled(options, "tel:") &&
            StartsWithAutolinkScheme(text, start, "tel:", options)) {
            if (ShouldRejectBareSchemeAfterOpeningSingleQuote(text, start, options)) return false;
            int valueStart = start + "tel:".Length;
            int rawEnd = ConsumeLiteralUrl(text, start, options);
            int i = TrimTrailingAutolinkPunctuation(text, start, rawEnd, options);
            if (i <= valueStart) return false;
            end = i;
            label = text.Substring(valueStart, end - valueStart);
            href = text.Substring(start, end - start);
            return true;
        }

        if (IsBareSchemePrefixEnabled(options, "xmpp:") &&
            StartsWithAutolinkScheme(text, start, "xmpp:", options)) {
            int rawEnd = ConsumeLiteralUrl(text, start, options);
            int i = TrimTrailingAutolinkPunctuation(text, start, rawEnd, options);
            if (i <= start + "xmpp:".Length) return false;
            end = i;
            label = text.Substring(start, end - start);
            href = label;
            return true;
        }

        return false;
    }

    private static bool IsBareSchemePrefixEnabled(MarkdownLoadOptions options, string prefix) {
        if (options.AutolinkBareSchemePrefixes == null) {
            return true;
        }

        for (int i = 0; i < options.AutolinkBareSchemePrefixes.Length; i++) {
            if (string.Equals(options.AutolinkBareSchemePrefixes[i], prefix, StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
        }

        return false;
    }

    private static bool StartsWithAutolinkScheme(string text, int start, string scheme, MarkdownLoadOptions options) {
        if (options.AutolinkRequireLowercaseBareSchemePrefix) {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(scheme)) return false;
            if (start < 0 || start + scheme.Length > text.Length) return false;
            return string.Compare(text, start, scheme, 0, scheme.Length, StringComparison.Ordinal) == 0;
        }

        return StartsWithOrdinalIgnoreCase(text, start, scheme);
    }

    private static bool TryConsumeBareMailtoAddress(string text, int start, MarkdownLoadOptions options, out int end, out string email) {
        end = start;
        email = string.Empty;
        if (start < 0 || start >= text.Length) return false;

        int rawEnd = ConsumeLiteralUrl(text, start, options);
        int i = TrimTrailingAutolinkPunctuation(text, start, rawEnd, options);
        if (i <= start) return false;

        if (options.AutolinkBareMailtoLiteralBeforeSemicolon) {
            if (!TryApplyBareMailtoSemicolonRule(text, start, rawEnd, ref i)) {
                return false;
            }
        }

        int addressEnd = i;
        for (int scan = start; scan < i; scan++) {
            char c = text[scan];
            if (c == '/' || c == '?' || c == '#') {
                addressEnd = scan;
                break;
            }
        }

        if (addressEnd <= start) return false;

        string address = text.Substring(start, addressEnd - start);
        if (!LooksLikeEmail(address)) {
            if (!options.AutolinkBareMailtoLiteralBeforeSemicolon
                || !TryTrimBareMailtoAddressSuffix(text, start, ref addressEnd, out address)) {
                return false;
            }
        }

        end = i;
        email = text.Substring(start, i - start);
        return true;
    }

    private static bool TryTrimBareMailtoAddressSuffix(string text, int start, ref int addressEnd, out string address) {
        address = string.Empty;
        if (string.IsNullOrEmpty(text) || addressEnd <= start) return false;

        char suffix = text[addressEnd - 1];
        if (suffix != ':' && suffix != '-') return false;

        int candidateEnd = addressEnd - 1;
        if (candidateEnd <= start) return false;

        string candidate = text.Substring(start, candidateEnd - start);
        if (!LooksLikeEmail(candidate)) return false;

        addressEnd = candidateEnd;
        address = candidate;
        return true;
    }

    private static bool ShouldRejectBareSchemeAfterOpeningSingleQuote(string text, int start, MarkdownLoadOptions options) {
        return options.AutolinkKeepTrailingQuotePunctuation
            && start > 0
            && text[start - 1] == '\'';
    }

    private static bool TryApplyBareMailtoSemicolonRule(string text, int start, int rawEnd, ref int end) {
        if (rawEnd <= end || !ContainsOnlySemicolons(text, end, rawEnd)) {
            return true;
        }

        if (MailtoTargetHasPathQueryOrFragment(text, start, end)) {
            end = rawEnd;
            return true;
        }

        return false;
    }

    private static bool ContainsOnlySemicolons(string text, int start, int end) {
        if (start < 0 || end <= start || end > text.Length) return false;

        for (int i = start; i < end; i++) {
            if (text[i] != ';') {
                return false;
            }
        }

        return true;
    }

    private static bool MailtoTargetHasPathQueryOrFragment(string text, int start, int end) {
        for (int i = start; i < end; i++) {
            char c = text[i];
            if (c == '/' || c == '?' || c == '#') {
                return true;
            }
        }

        return false;
    }

    private static bool StartsWithOrdinalIgnoreCase(string text, int start, string value) {
        if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(value)) return false;
        if (start < 0 || start + value.Length > text.Length) return false;
        return string.Compare(text, start, value, 0, value.Length, StringComparison.OrdinalIgnoreCase) == 0;
    }

    // The first two characters of "mailto:", "ftp://", "tel:" or "xmpp:", compared as
    // StartsWithAutolinkScheme compares them.
    private static bool CanStartBareScheme(string text, int start) {
        if (start + 4 > text.Length) return false;
        char second = char.ToUpperInvariant(text[start + 1]);
        switch (char.ToUpperInvariant(text[start])) {
            case 'M': return second == 'A';
            case 'F': return second == 'T';
            case 'T': return second == 'E';
            case 'X': return second == 'M';
            default: return false;
        }
    }

    private static bool IsBareSchemeAutolinkStartCandidate(char c) {
        return c == 'f' || c == 'F'
            || c == 'm' || c == 'M'
            || c == 't' || c == 'T'
            || c == 'x' || c == 'X';
    }

    private static int TrimTrailingAutolinkPunctuation(string text, int start, int rawEnd, MarkdownLoadOptions options) {
        if (options.AutolinkTrimSingleTrailingPunctuationOrUnderscore) {
            return TrimSingleTrailingAutolinkPunctuationOrUnderscore(text, start, rawEnd, options);
        }

        int i = rawEnd;
        bool removedClosingParenthesis = false;
        bool changed;
        do {
            changed = false;

            int parenTrimmed = TrimUnmatchedTrailingClosingParentheses(text, start, i);
            if (parenTrimmed != i) {
                removedClosingParenthesis = true;
                i = parenTrimmed;
                changed = true;
            }

            int entitySuffixStart = FindTrailingEntityLikeSuffixStart(text, start, i);
            if (entitySuffixStart >= 0) {
                i = entitySuffixStart;
                changed = true;
                continue;
            }

            // Emphasis markers after an address close the emphasis around it.
            while (i > start && (text[i - 1] is '*' or '_' or '~' || IsTrailingAutolinkPunctuation(text[i - 1]))) {
                if (options.AutolinkKeepTrailingSemicolonPunctuation && text[i - 1] == ';') {
                    break;
                }

                if (options.AutolinkKeepTrailingQuotePunctuation && IsAutolinkQuotePunctuation(text[i - 1])) {
                    break;
                }

                if (options.AutolinkAllowTrailingPunctuationBeforeClosingParenthesis && removedClosingParenthesis) {
                    break;
                }

                i--;
                changed = true;
            }
        } while (changed && i > start);

        return i;
    }

    private static int TrimSingleTrailingAutolinkPunctuationOrUnderscore(string text, int start, int rawEnd, MarkdownLoadOptions options) {
        int i = rawEnd;
        bool removedClosingParenthesis = false;
        bool trimmedSingleDelimiter = false;

        while (i > start) {
            int parenTrimmed = TrimUnmatchedTrailingClosingParentheses(text, start, i);
            if (parenTrimmed != i) {
                removedClosingParenthesis = true;
                i = parenTrimmed;
                continue;
            }

            int entitySuffixStart = FindTrailingEntityLikeSuffixStart(text, start, i);
            if (entitySuffixStart >= 0) {
                i = entitySuffixStart;
                continue;
            }

            char last = text[i - 1];
            if (!trimmedSingleDelimiter && IsTrailingAutolinkPunctuationOrUnderscore(last)) {
                if (options.AutolinkKeepTrailingSemicolonPunctuation && last == ';') {
                    break;
                }

                if (options.AutolinkKeepTrailingQuotePunctuation && IsAutolinkQuotePunctuation(last)) {
                    break;
                }

                if (options.AutolinkAllowTrailingPunctuationBeforeClosingParenthesis
                    && removedClosingParenthesis
                    && IsTrailingAutolinkPunctuation(last)) {
                    break;
                }

                i--;
                trimmedSingleDelimiter = true;
                continue;
            }

            break;
        }

        return i;
    }

    private static int TrimUnmatchedTrailingClosingParentheses(string text, int start, int end) {
        int i = end;
        while (i > start && text[i - 1] == ')' && HasMoreClosingThanOpeningParentheses(text, start, i)) {
            i--;
        }

        return i;
    }

    private static bool HasMoreClosingThanOpeningParentheses(string text, int start, int end) {
        int balance = 0;
        for (int i = start; i < end; i++) {
            if (text[i] == '(') {
                balance++;
            } else if (text[i] == ')') {
                balance--;
            }
        }

        return balance < 0;
    }

    private static int FindTrailingEntityLikeSuffixStart(string text, int start, int end) {
        if (end - start < 3 || text[end - 1] != ';') {
            return -1;
        }

        int ampersand = text.LastIndexOf('&', end - 2, end - start - 1);
        if (ampersand < start || ampersand + 1 >= end - 1) {
            return -1;
        }

        for (int i = ampersand + 1; i < end - 1; i++) {
            if (!char.IsLetterOrDigit(text[i])) {
                return -1;
            }
        }

        return ampersand;
    }

    private static bool IsTrailingAutolinkPunctuation(char c) {
        return c == '.'
            || c == ','
            || c == ';'
            || c == ':'
            || c == '!'
            || c == '?'
            || c == '\''
            || c == '"';
    }

    private static bool IsTrailingAutolinkPunctuationOrUnderscore(char c) {
        return c == '_' || IsTrailingAutolinkPunctuation(c);
    }

    private static bool IsAutolinkQuotePunctuation(char c) {
        return c == '\'' || c == '"';
    }

    private static bool HasInvalidAutolinkLeftBoundary(string text, int start, MarkdownLoadOptions? options = null) {
        if (string.IsNullOrEmpty(text) || start <= 0 || start > text.Length) return false;

        char previous = text[start - 1];
        if (options?.AutolinkValidPreviousCharacters != null) {
            return !char.IsWhiteSpace(previous)
                && options.AutolinkValidPreviousCharacters.IndexOf(previous) < 0;
        }

        return char.IsLetterOrDigit(previous)
            || previous == '_'
            || previous == '/'
            || previous == ':'
            || previous == '.'
            || previous == '+'
            || previous == '-'
            || previous == '='
            || previous == '&'
            || (previous == '(' && options?.AutolinkAllowBalancedParenthesesWithTrailingPunctuation != true)
            || previous == '[';
    }

    private static bool ShouldRejectUnmatchedOpeningSingleQuote(string text, int start, int rawEnd, int trimmedEnd) {
        if (string.IsNullOrEmpty(text) || start <= 0) return false;
        if (text[start - 1] != '\'') return false;

        for (int i = trimmedEnd; i < rawEnd; i++) {
            if (text[i] == '\'') return false;
        }

        return true;
    }

    private static bool IsAfterInvalidReferenceDefinitionPrefix(string text, int start) {
        if (string.IsNullOrEmpty(text) || start <= 0 || start > text.Length) return false;

        // Every autolink candidate on a line asks about the same line, so the verdict is kept
        // instead of searching for the line bounds again from each position.
        if (InlineScanIndexCache.TryGetLineVerdict(text, start, out bool cachedVerdict)) return cachedVerdict;

        int lineStart = text.LastIndexOf('\n', start - 1);
        lineStart = lineStart < 0 ? 0 : lineStart + 1;
        int lineEnd = text.IndexOf('\n', start);
        if (lineEnd < 0) lineEnd = text.Length;

        bool verdict = IsInvalidReferenceDefinitionLine(text, lineStart, lineEnd);
        InlineScanIndexCache.SetLineVerdict(text, lineStart, lineEnd, verdict);
        return verdict;
    }

    private static bool IsInvalidReferenceDefinitionLine(string text, int lineStart, int lineEnd) {
        // A reference definition label starts with '[' after leading whitespace; skip copying any other line.
        int firstContent = lineStart;
        while (firstContent < lineEnd && char.IsWhiteSpace(text[firstContent])) firstContent++;
        if (firstContent == lineEnd || text[firstContent] != '[') return false;

        string line = text.Substring(lineStart, lineEnd - lineStart);
        if (!StartsWithReferenceDefinitionLikeLabel(line)) return false;

        return !TryParseReferenceLinkDefinition(new[] { line }, 0, new MarkdownLoadOptions(), out _, out _, out _, out _);
    }

    private static int ConsumeLiteralUrl(string text, int start, MarkdownLoadOptions options) {
        int i = start;
        int parenDepth = 0;
        while (i < text.Length) {
            char c = text[i];
            if (char.IsWhiteSpace(c)) break;
            if (c == ']' && !options.AutolinkAllowClosingBracketInUrl) {
                if (!IsClosingBracketForBracketedAuthority(text, start, i)) {
                    break;
                }

                i++;
                continue;
            }

            if (c == '<') break;
            if (c == '(') {
                parenDepth++;
                i++;
                continue;
            }
            if (c == ')') {
                if (parenDepth == 0) {
                    if (!options.AutolinkAllowBalancedParenthesesWithTrailingPunctuation) break;
                } else {
                    parenDepth--;
                }
                i++;
                continue;
            }
            i++;
        }

        return i;
    }

    private static bool IsClosingBracketForBracketedAuthority(string text, int start, int bracketIndex) {
        int schemeEnd = text.IndexOf("://", start, StringComparison.Ordinal);
        if (schemeEnd < 0) {
            return false;
        }

        int authorityStart = schemeEnd + 3;
        return authorityStart < bracketIndex && text[authorityStart] == '[';
    }

    private static bool ShouldRejectAmbiguousTrailingParen(string text, int start, int rawEnd, int trimmedEnd) {
        if (string.IsNullOrEmpty(text) || start < 0 || trimmedEnd <= start) return false;

        bool extraClosingParenOutsideUrl = rawEnd < text.Length && text[rawEnd] == ')';
        bool trailingPunctuationTrimmedAfterBalancedParen = rawEnd > trimmedEnd && text[trimmedEnd - 1] == ')';
        if (!extraClosingParenOutsideUrl && !trailingPunctuationTrimmedAfterBalancedParen) return false;
        if (start > 0 && text[start - 1] == '(') return false;

        bool sawOpenParen = false;
        for (int i = start; i < trimmedEnd - 1; i++) {
            if (text[i] == '(') {
                sawOpenParen = true;
                break;
            }
        }

        return sawOpenParen;
    }

    private static bool ShouldRejectQueryFragmentSpecialCharsAutolink(string text, int start, int end) {
        if (string.IsNullOrEmpty(text) || start < 0 || end <= start) return false;

        int queryOrFragmentIndex = -1;
        for (int i = start; i < end; i++) {
            char ch = text[i];
            if (ch == '?' || ch == '#') {
                queryOrFragmentIndex = i;
                break;
            }
        }

        if (queryOrFragmentIndex < 0) return false;

        for (int i = queryOrFragmentIndex + 1; i < end; i++) {
            char ch = text[i];
            if (ch == '(' || ch == ')' || ch == '&') {
                return true;
            }
        }

        return false;
    }

    private static bool HttpAutolinkHasDomainPeriod(string text, int start, int end) {
        int schemeEnd = text.IndexOf("://", start, StringComparison.Ordinal);
        if (schemeEnd < 0 || schemeEnd + 3 >= end) return false;

        int hostStart = schemeEnd + 3;
        int authorityEnd = end;
        for (int i = hostStart; i < end; i++) {
            char c = text[i];
            if (c == '/' || c == '?' || c == '#') {
                authorityEnd = i;
                break;
            }
        }

        if (authorityEnd <= hostStart) return false;

        int at = text.LastIndexOf('@', authorityEnd - 1, authorityEnd - hostStart);
        if (at >= hostStart) {
            hostStart = at + 1;
        }

        if (text[hostStart] == '[') {
            for (int i = hostStart + 1; i < authorityEnd; i++) {
                char c = text[i];
                if (c == ']') return true;
            }

            return false;
        }

        int hostEnd = authorityEnd;
        for (int i = hostStart; i < authorityEnd; i++) {
            char c = text[i];
            if (c == ':') {
                hostEnd = i;
                break;
            }
        }

        if (hostEnd <= hostStart) return false;
        return text.IndexOf('.', hostStart, hostEnd - hostStart) >= 0;
    }

    private static bool TryConsumePlainEmail(string text, int start, MarkdownLoadOptions options, out int end, out string email) {
        end = start;
        email = string.Empty;
        if (start < 0 || start >= text.Length) return false;
        if (!IsEmailStartChar(text[start])) return false;
        if (options.AutolinkValidPreviousCharacters != null) {
            if (HasInvalidAutolinkLeftBoundary(text, start, options)) return false;
        } else if (start > 0 && (IsEmailChar(text[start - 1]) || text[start - 1] == '+' || text[start - 1] == '/' || text[start - 1] == ':' || text[start - 1] == '=' || text[start - 1] == '&' || text[start - 1] == '(' || text[start - 1] == '\'' || text[start - 1] == '[')) return false;
        if (IsImmediatelyAfterStandaloneMailtoScheme(text, start, options)) return false;

        int i = start;
        bool sawAt = false;
        // Stop at whitespace or common "outside token" delimiters; keep it pragmatic.
        while (i < text.Length) {
            char c = text[i];
            if (char.IsWhiteSpace(c)) break;
            if (c == ')' || c == ']' || c == '<') break;
            if (!IsEmailChar(c)) break;
            if (c == '@') sawAt = true;
            i++;
        }
        if (!sawAt) return false;

        int scanEnd = i;
        int j = i;
        while (j > start && (text[j - 1] == '.' || text[j - 1] == ',' || text[j - 1] == ';' || text[j - 1] == ':')) j--;
        if (j <= start) return false;

        var token = text.Substring(start, j - start);
        if (!LooksLikeEmail(token)) return false;
        if (scanEnd < text.Length) {
            if (IsEmailChar(text[scanEnd])) return false;
            if (text[scanEnd] == '/' || text[scanEnd] == '#') return false;
        }

        end = j;
        email = token;
        return true;
    }

    private static bool IsEmailStartChar(char c) => char.IsLetterOrDigit(c);

    private static bool IsEmailChar(char c) {
        if (char.IsLetterOrDigit(c)) return true;
        return c == '@' || c == '.' || c == '-' || c == '_' || c == '+';
    }

    private static bool IsImmediatelyAfterStandaloneMailtoScheme(string text, int start, MarkdownLoadOptions options) {
        if (string.IsNullOrEmpty(text) || start < 7) return false;
        if (text[start - 1] != ':') return false;

        int schemeStart = start - 7;
        return string.Compare(text, schemeStart, "mailto:", 0, 7, StringComparison.OrdinalIgnoreCase) == 0
            && !HasInvalidAutolinkLeftBoundary(text, schemeStart, options);
    }
}
