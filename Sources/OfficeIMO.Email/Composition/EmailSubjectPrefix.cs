namespace OfficeIMO.Email;

/// <summary>Finds what mail programs put in front of the subject of a reply or forward.</summary>
internal static class EmailSubjectPrefix {
    /// <summary>These can be written without a space after the colon. The other ones are also ordinary abbreviations.</summary>
    private static readonly string[] Common = { "RE", "FW", "FWD" };

    // One-letter prefixes (Italian "R:" and "I:") and words such as "Ref:" or "Ang:" are left out, because subjects start with them.
    private static readonly HashSet<string> Known = new HashSet<string>(Common.Concat(new[] {
        "AW", "WG",             // German
        "SV", "VB", "VS", "VL", // Swedish, Danish, Norwegian, Finnish
        "ODP", "PD",            // Polish
        "TR",                   // French
        "RV",                   // Spanish
        "RES", "ENC",           // Portuguese
        "RIF",                  // Italian
        "ANTW", "DOORST",       // Dutch
        "YNT", "\u0130LT",      // Turkish
        "V\u00C1",              // Hungarian
        "ODG",                  // Croatian, Slovenian
        "\u0391\u03A0", "\u03A3\u03A7\u0395\u03A4", "\u03A0\u03A1\u0398", // Greek
        "\u0397\u0410", "\u041E\u0422\u0412", // Russian
        "\u7B54\u590D", "\u56DE\u590D", "\u8F6C\u53D1", "\u7B54\u8986", "\u56DE\u8986", "\u8F49\u5BC4", // Chinese
        "\u8FD4\u4FE1", "\u8EE2\u9001", // Japanese
        "\uD68C\uC2E0", "\uC804\uB2EC", // Korean
        "\u05D4\u05E9\u05D1", "\u05D4\u05D5\u05E2\u05D1\u05E8", // Hebrew
        "\u0631\u062F", "\u0625\u0639\u0627\u062F\u0629 \u062A\u0648\u062C\u064A\u0647" // Arabic
    }), StringComparer.OrdinalIgnoreCase);

    private static readonly int MaxLength = Known.Max(prefix => prefix.Length);

    /// <summary>Gets a subject without the prefixes in front of it.</summary>
    /// <param name="subject">The subject of a message.</param>
    /// <param name="own">Prefixes the caller uses, which count too.</param>
    internal static string Remove(string subject, params string[] own) {
        // A subject can have any number of prefixes, so each place is read once. One that only counts when another one follows it
        // moves the position and not the start.
        int start = SkipSpaces(subject, 0), position = start;
        while (position < subject.Length && Match(subject, position, own, out bool needsAnother) is int end) {
            position = SkipSpaces(subject, end);
            if (!needsAnother) start = position;
        }
        return subject.Substring(start);
    }

    /// <summary>Gets where a prefix ends that starts at a position, or null when there is none.</summary>
    private static int? Match(string subject, int start, string[] own, out bool needsAnother) {
        needsAnother = false;
        foreach (string prefix in own) {
            string text = prefix.Trim();
            int after = start + text.Length;
            if (text.Length > 0 && string.Compare(subject, start, text, 0, text.Length, StringComparison.OrdinalIgnoreCase) == 0 &&
                (after == subject.Length || char.IsWhiteSpace(subject[after]))) return after;
        }
        int colon = subject.IndexOfAny(new[] { ':', '\uFF1A' }, start, Math.Min(subject.Length - start, MaxLength + 16));
        if (colon < 0) return null;
        string name = RemoveCount(subject.Substring(start, colon - start).TrimEnd());
        // Half of a surrogate pair cannot be normalized, and no prefix has one.
        if (name.Any(char.IsSurrogate) || !Known.Contains(name = name.Normalize(NormalizationForm.FormC))) return null;
        int next = colon + 1;
        if (next == subject.Length || char.IsWhiteSpace(subject[next]) || subject[colon] != ':' || name[0] > '\u2E7F') return next;
        // "re:Invent" is a name. "RE:Topic" and "Re:Re: Topic" are answers.
        bool isWord = char.IsLower(subject[start]) && char.IsLetter(subject[next]);
        needsAnother = isWord || !Common.Contains(name, StringComparer.OrdinalIgnoreCase);
        return next;
    }

    /// <summary>Takes off how often a message was answered: "Re[2]", "Re(2)" or "Re^2".</summary>
    private static string RemoveCount(string name) {
        int end = name.Length;
        bool isClosed = end > 0 && name[end - 1] is ']' or ')';
        if (isClosed) end--;
        int digits = end;
        while (digits > 0 && name[digits - 1] is >= '0' and <= '9') digits--;
        if (digits == end || digits == 0 || end - digits > 4) return name;
        char open = name[digits - 1];
        bool isCount = isClosed ? open == (name[name.Length - 1] == ']' ? '[' : '(') : open == '^';
        return isCount ? name.Substring(0, digits - 1).TrimEnd() : name;
    }

    private static int SkipSpaces(string text, int position) {
        while (position < text.Length && char.IsWhiteSpace(text[position])) position++;
        return position;
    }
}
