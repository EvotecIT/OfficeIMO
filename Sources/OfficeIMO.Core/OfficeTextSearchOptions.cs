using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO;

/// <summary>How the search text of <see cref="OfficeTextSearchOptions"/> is interpreted.</summary>
public enum OfficeTextMatchMode {
    /// <summary>The search text is matched literally.</summary>
    Literal,

    /// <summary>
    /// The search text is a .NET regular expression, matched culture-invariantly with a bounded match time. A replacement
    /// may refer to captured groups, such as <c>$1</c> or <c>${name}</c>.
    /// </summary>
    RegularExpression
}

/// <summary>
/// Comparison settings shared by the document <c>Find</c> and <c>ReplaceAll</c> operations in Word, PowerPoint and PDF.
/// </summary>
/// <remarks>
/// The defaults are the same in every format: matching is ordinal and case-insensitive, and a match may start or end
/// inside a word. Each format applies these settings to its own text model; see the format's <c>Find</c> and
/// <c>ReplaceAll</c> documentation for the scope a single match can span.
/// </remarks>
[PowerForge.Fluent.Fluent]
public class OfficeTextSearchOptions {
    /// <summary>Uses ordinal case-sensitive matching when <c>true</c>. The default, <c>false</c>, matches ordinally ignoring case.</summary>
    public bool MatchCase { get; set; }

    /// <summary>
    /// Requires a match to start and end at a word boundary when <c>true</c>. A word character is a letter, digit,
    /// combining mark or underscore. The default is <c>false</c>.
    /// </summary>
    public bool WholeWords { get; set; }

    /// <summary>
    /// How the search text is interpreted. The default, <see cref="OfficeTextMatchMode.Literal"/>, matches it literally.
    /// <see cref="OfficeTextMatchMode.RegularExpression"/> treats it as a regular expression; <see cref="MatchCase"/> and
    /// <see cref="WholeWords"/> still apply. An operation that cannot match regular expressions throws
    /// <see cref="NotSupportedException"/>.
    /// </summary>
    public OfficeTextMatchMode MatchMode { get; set; }
}

/// <summary>Literal matching helpers that apply <see cref="OfficeTextSearchOptions"/> to plain strings.</summary>
internal static class OfficeTextSearch {
    /// <summary>Longest time one regular-expression match may run.</summary>
    internal static readonly TimeSpan RegexMatchTimeout = TimeSpan.FromSeconds(2);

    internal static StringComparison GetComparison(OfficeTextSearchOptions? options) =>
        options?.MatchCase == true ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;

    /// <summary>Returns whether the options ask for regular-expression matching, rejecting an undefined mode.</summary>
    internal static bool IsRegularExpression(OfficeTextSearchOptions? options) {
        OfficeTextMatchMode mode = options?.MatchMode ?? OfficeTextMatchMode.Literal;
        if (mode is not (OfficeTextMatchMode.Literal or OfficeTextMatchMode.RegularExpression))
            throw new ArgumentOutOfRangeException(nameof(OfficeTextSearchOptions.MatchMode));
        return mode == OfficeTextMatchMode.RegularExpression;
    }

    /// <summary>Throws when an operation that matches only literal text is asked for regular-expression matching.</summary>
    internal static void RequireLiteral(OfficeTextSearchOptions? options, string operation) {
        if (IsRegularExpression(options))
            throw new NotSupportedException(operation + " matches literal text only; OfficeTextMatchMode.RegularExpression is not supported here.");
    }

    /// <summary>Creates the regular expression for <paramref name="pattern"/> with the case setting of <paramref name="options"/>.</summary>
    /// <param name="pattern">Regular expression.</param>
    /// <param name="options">Search settings.</param>
    /// <param name="wholeWords">Anchors the expression to word boundaries, using the same word characters as literal matching.</param>
    internal static Regex CreateRegex(string pattern, OfficeTextSearchOptions? options, bool wholeWords = false) {
        ValidateSearchText(pattern, "text");
        RegexOptions regexOptions = RegexOptions.CultureInvariant;
        if (options?.MatchCase != true) regexOptions |= RegexOptions.IgnoreCase;
        if (wholeWords) pattern = "(?<!" + WordCharacterClass + ")(?:" + pattern + ")(?!" + WordCharacterClass + ")";
        try {
            return new Regex(pattern, regexOptions, RegexMatchTimeout);
        } catch (ArgumentException exception) {
            throw new ArgumentException("The search text is not a valid regular expression: " + exception.Message, "text", exception);
        }
    }

    private const string WordCharacterClass = @"[\p{L}\p{Nd}\p{Mn}\p{Mc}\p{Me}_]";

    /// <summary>Counts matches in <paramref name="value"/> using the literal or regular-expression mode of <paramref name="options"/>.</summary>
    internal static int Count(string value, string text, OfficeTextSearchOptions? options, string? precedingText = null, string? followingText = null) {
        if (!IsRegularExpression(options)) return Count(value, text, GetComparison(options), options?.WholeWords == true, precedingText, followingText);
        bool wholeWords = options!.WholeWords;
        int count = 0;
        foreach (Match match in CreateRegex(text, options, wholeWords).Matches(value)) {
            if (match.Length > 0 && (!wholeWords || HasWordBoundaries(value, match.Index, match.Length, precedingText, followingText))) count++;
        }
        return count;
    }

    /// <summary>
    /// Replaces every match in <paramref name="value"/> using the literal or regular-expression mode of
    /// <paramref name="options"/>. In regular-expression mode the replacement may refer to captured groups.
    /// </summary>
    /// <returns><paramref name="value"/> itself when nothing matched; otherwise the replaced string.</returns>
    internal static string Replace(string value, string text, string? replacement, OfficeTextSearchOptions? options, ref int count, string? precedingText = null, string? followingText = null) {
        if (!IsRegularExpression(options)) return Replace(value, text, replacement, GetComparison(options), options?.WholeWords == true, ref count, precedingText, followingText);
        bool wholeWords = options!.WholeWords;
        string pattern = replacement ?? string.Empty;
        int found = 0;
        // The boundaries are part of the pattern so alternations and quantifiers backtrack to a whole word; the
        // callback still checks the text around this fragment.
        string result = CreateRegex(text, options, wholeWords).Replace(value, match => {
            if (match.Length == 0 || (wholeWords && !HasWordBoundaries(value, match.Index, match.Length, precedingText, followingText))) return match.Value;
            found++;
            return match.Result(pattern);
        });
        if (found == 0) return value;
        count += found;
        return result;
    }

    internal static void ValidateSearchText(string text, string parameterName) {
        ArgumentNullException.ThrowIfNull(text, parameterName);
        if (text.Length == 0) throw new ArgumentException("Search text cannot be empty.", parameterName);
    }

    /// <summary>Counts matches of <paramref name="text"/> in <paramref name="value"/>.</summary>
    /// <param name="value">Text to search.</param>
    /// <param name="text">Literal text to find.</param>
    /// <param name="comparison">Comparison used for matching.</param>
    /// <param name="wholeWords">Requires word boundaries around each match.</param>
    /// <param name="precedingText">Text immediately before <paramref name="value"/>, used for the leading word boundary.</param>
    /// <param name="followingText">Text immediately after <paramref name="value"/>, used for the trailing word boundary.</param>
    internal static int Count(string value, string text, StringComparison comparison, bool wholeWords, string? precedingText = null, string? followingText = null) {
        int count = 0;
        int start = 0;
        while (start <= value.Length - text.Length) {
            int found = value.IndexOf(text, start, comparison);
            if (found < 0) break;
            if (wholeWords && !HasWordBoundaries(value, found, text.Length, precedingText, followingText)) {
                start = found + 1;
                continue;
            }
            count++;
            start = found + text.Length;
        }
        return count;
    }

    /// <summary>Replaces every match of <paramref name="text"/> in <paramref name="value"/>.</summary>
    /// <returns><paramref name="value"/> itself when nothing matched; otherwise the replaced string.</returns>
    internal static string Replace(string value, string text, string? replacement, StringComparison comparison, bool wholeWords, ref int count, string? precedingText = null, string? followingText = null) {
        StringBuilder? builder = null;
        int copied = 0;
        int start = 0;
        while (start <= value.Length - text.Length) {
            int found = value.IndexOf(text, start, comparison);
            if (found < 0) break;
            if (wholeWords && !HasWordBoundaries(value, found, text.Length, precedingText, followingText)) {
                start = found + 1;
                continue;
            }
            builder ??= new StringBuilder(value.Length);
            builder.Append(value, copied, found - copied);
            builder.Append(replacement);
            count++;
            copied = start = found + text.Length;
        }
        if (builder == null) return value;
        builder.Append(value, copied, value.Length - copied);
        return builder.ToString();
    }

    internal static bool HasWordBoundaries(string value, int start, int length, string? precedingText = null, string? followingText = null) {
        bool left = start > 0
            ? !IsWordCharacter(value, start - 1)
            : string.IsNullOrEmpty(precedingText) || !IsWordCharacter(precedingText!, precedingText!.Length - 1);
        if (!left) return false;
        int end = start + length;
        return end < value.Length
            ? !IsWordCharacter(value, end)
            : string.IsNullOrEmpty(followingText) || !IsWordCharacter(followingText!, 0);
    }

    internal static bool IsWordCharacter(string text, int index) {
        if (index > 0 && char.IsLowSurrogate(text[index]) && char.IsHighSurrogate(text[index - 1])) index--;
        if (text[index] == '_' || char.IsLetterOrDigit(text, index)) return true;
        UnicodeCategory category = char.GetUnicodeCategory(text, index);
        return category is UnicodeCategory.NonSpacingMark or
            UnicodeCategory.SpacingCombiningMark or
            UnicodeCategory.EnclosingMark;
    }
}
