using System;
using System.Collections.Generic;
using System.Globalization;

namespace OfficeIMO;

/// <summary>
/// Represents a document-relative, caller-ordered page selection expression.
/// </summary>
/// <remarks>
/// Selectors are resolved against a document page count. Supported terms include absolute pages and
/// ranges (<c>1</c>, <c>1-3</c>, <c>5..2</c>), end-relative pages (<c>last</c>, <c>last-2</c>),
/// <c>all</c>, <c>odd</c>, <c>even</c>, and exclusions prefixed with <c>!</c>. Formats with named parts, such as
/// worksheets, also accept names (<c>Summary,Data</c>, <c>!Archive</c>); quote a name that looks like a page term or
/// contains a separator (<c>"2024", "Q1; Q2"</c>), and double a quote inside a quoted name (<c>"Data""2024"</c>).
/// Names match without regard to case.
/// </remarks>
public sealed class OfficePageSelector : IEquatable<OfficePageSelector> {
    private static readonly char[] TermSeparators = { ',', ';' };
    private readonly string _expression;
    private readonly SelectorTerm[] _terms;

    private OfficePageSelector(string expression, SelectorTerm[] terms) {
        _expression = expression;
        _terms = terms;
    }

    /// <summary>Original normalized selector expression.</summary>
    public string Expression => _expression;

    /// <summary>Parses a document-relative page selector.</summary>
    public static OfficePageSelector Parse(string expression) {
        ArgumentNullException.ThrowIfNull(expression);
        string normalized = expression.Trim();
        if (normalized.Length == 0) {
            throw new ArgumentException("Page selector expression cannot be empty.", nameof(expression));
        }

        List<string> rawTerms = SplitTerms(normalized, nameof(expression));
        var terms = new SelectorTerm[rawTerms.Count];
        for (int i = 0; i < rawTerms.Count; i++) {
            string token = rawTerms[i].Trim();
            if (token.Length == 0) {
                throw new ArgumentException("Page selector expression contains an empty term.", nameof(expression));
            }

            bool exclude = token[0] == '!';
            if (exclude) {
                token = token.Substring(1).Trim();
                if (token.Length == 0) {
                    throw new ArgumentException("Page selector exclusion cannot be empty.", nameof(expression));
                }
            }

            terms[i] = token.Length >= 2 && token[0] == '"' && token[token.Length - 1] == '"'
                ? SelectorTerm.Named(token.Substring(1, token.Length - 2), exclude, nameof(expression), quoted: true)
                : ParseTermOrName(token, exclude, nameof(expression));
        }

        return new OfficePageSelector(normalized, terms);
    }

    /// <summary>Selects one-based pages in the given order; a page listed twice is selected twice.</summary>
    public static OfficePageSelector From(params int[] pageNumbers) {
        ArgumentNullException.ThrowIfNull(pageNumbers);
        if (pageNumbers.Length == 0) throw new ArgumentException("At least one page number must be specified.", nameof(pageNumbers));
        var parts = new string[pageNumbers.Length];
        for (int i = 0; i < pageNumbers.Length; i++) {
            if (pageNumbers[i] < 1) throw new ArgumentOutOfRangeException(nameof(pageNumbers), "Page numbers must be 1 or greater.");
            parts[i] = pageNumbers[i].ToString(CultureInfo.InvariantCulture);
        }
        return Parse(string.Join(",", parts));
    }

    /// <summary>Selects an inclusive one-based page range; a first page after the last page selects the pages in reverse order.</summary>
    public static OfficePageSelector FromRange(int firstPage, int lastPage) {
        if (firstPage < 1) throw new ArgumentOutOfRangeException(nameof(firstPage), "Page numbers must be 1 or greater.");
        if (lastPage < 1) throw new ArgumentOutOfRangeException(nameof(lastPage), "Page numbers must be 1 or greater.");
        return Parse(firstPage.ToString(CultureInfo.InvariantCulture) + "-" + lastPage.ToString(CultureInfo.InvariantCulture));
    }

    /// <summary>Attempts to parse a document-relative page selector.</summary>
    public static bool TryParse(string? expression, out OfficePageSelector? selector) {
        selector = null;
        if (expression is null) {
            return false;
        }

        try {
            selector = Parse(expression);
            return true;
        } catch (ArgumentException) {
            return false;
        } catch (FormatException) {
            return false;
        } catch (OverflowException) {
            return false;
        }
    }

    /// <summary>Resolves the selector to caller-ordered, one-based page numbers.</summary>
    public IReadOnlyList<int> Resolve(int pageCount) => Resolve(pageCount, int.MaxValue);

    /// <summary>Resolves the ordered selection, rejecting it before retaining more than the supplied page budget.</summary>
    /// <exception cref="ArgumentException">The selector names parts, and pages of this document have no names.</exception>
    /// <exception cref="OfficeLimitExceededException">The selection holds more than <paramref name="maxPages"/> pages.</exception>
    public IReadOnlyList<int> Resolve(int pageCount, int maxPages) =>
        Resolve(pageCount, maxPages, OfficeLimitOwners.Office, nameof(maxPages));

    /// <summary>Resolves the pages of an image export, reporting <c>MaxOutputs</c> when the selection is larger.</summary>
    internal IReadOnlyList<int> ResolveOutputs(int pageCount, int maxOutputs) =>
        Resolve(pageCount, maxOutputs, OfficeLimitOwners.ImageExportBatch, nameof(OfficeImageExportOptions.MaxOutputs));

    /// <summary>Resolves the named parts of an image export, reporting <c>MaxOutputs</c> when the selection is larger.</summary>
    internal IReadOnlyList<int> ResolveOutputs(IReadOnlyList<string> partNames, int maxOutputs) =>
        Resolve(partNames, maxOutputs, OfficeLimitOwners.ImageExportBatch, nameof(OfficeImageExportOptions.MaxOutputs));

    /// <summary>Resolves the selection against a limit the caller set under another name.</summary>
    internal IReadOnlyList<int> Resolve(int pageCount, int maxPages, string owner, string limitName) {
        if (pageCount < 1) {
            throw new ArgumentOutOfRangeException(nameof(pageCount), "Document page count must be 1 or greater.");
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxPages);
        foreach (SelectorTerm term in _terms) {
            if (term.Kind == SelectorTermKind.Name) {
                throw new ArgumentException("The selector names a part ('" + term.Name + "'), but this document's parts are numbered, not named.");
            }
        }
        return ResolveTerms(_terms, pageCount, maxPages, owner, limitName);
    }

    /// <summary>
    /// Resolves the ordered selection against named parts, such as worksheets, returning one-based positions in
    /// <paramref name="partNames"/>. Names and position terms can be mixed.
    /// </summary>
    /// <exception cref="ArgumentException">A named part does not exist.</exception>
    /// <exception cref="OfficeLimitExceededException">The selection holds more than <paramref name="maxParts"/> parts.</exception>
    public IReadOnlyList<int> Resolve(IReadOnlyList<string> partNames, int maxParts) =>
        Resolve(partNames, maxParts, OfficeLimitOwners.Office, nameof(maxParts));

    private IReadOnlyList<int> Resolve(IReadOnlyList<string> partNames, int maxParts, string owner, string limitName) {
        ArgumentNullException.ThrowIfNull(partNames);
        if (partNames.Count < 1) throw new ArgumentOutOfRangeException(nameof(partNames), "The document has no parts to select.");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxParts);
        var terms = new SelectorTerm[_terms.Length];
        for (int i = 0; i < _terms.Length; i++) {
            SelectorTerm term = _terms[i];
            if (term.Kind != SelectorTermKind.Name) {
                terms[i] = term;
                continue;
            }
            int position = -1;
            for (int index = 0; index < partNames.Count; index++) {
                if (string.Equals(partNames[index], term.Name, StringComparison.OrdinalIgnoreCase)) {
                    position = index + 1;
                    break;
                }
            }
            if (position < 0) throw new ArgumentException("No part named '" + term.Name + "' exists.", nameof(partNames));
            terms[i] = SelectorTerm.Page(PageEndpoint.Absolute(position), term.Exclude);
        }
        return ResolveTerms(terms, partNames.Count, maxParts, owner, limitName);
    }

    private static IReadOnlyList<int> ResolveTerms(SelectorTerm[] selectorTerms, int pageCount, int maximumPages, string owner, string limitName) {
        var excludedRanges = new List<ExcludedRange>();
        bool excludeOdd = false;
        bool excludeEven = false;
        bool hasIncludes = false;
        for (int i = 0; i < selectorTerms.Length; i++) {
            SelectorTerm term = selectorTerms[i];
            if (!term.Exclude) {
                hasIncludes = true;
                continue;
            }

            if (term.Kind == SelectorTermKind.Odd) {
                excludeOdd = true;
            } else if (term.Kind == SelectorTermKind.Even) {
                excludeEven = true;
            } else {
                ResolvedTerm range = term.Resolve(pageCount);
                excludedRanges.Add(new ExcludedRange(Math.Min(range.First, range.Last), Math.Max(range.First, range.Last)));
            }
        }

        MergeExcludedRanges(excludedRanges);
        var excluded = new ResolvedExclusions(excludedRanges, excludeOdd, excludeEven);
        var pages = new List<int>();
        if (!hasIncludes) {
            AppendResolvedPages(new ResolvedTerm(1, pageCount, 1), excluded, pages, maximumPages, owner, limitName);
        } else {
            for (int i = 0; i < selectorTerms.Length; i++) {
                SelectorTerm term = selectorTerms[i];
                if (term.Exclude) {
                    continue;
                }

                AppendResolvedPages(term.Resolve(pageCount), excluded, pages, maximumPages, owner, limitName);
            }
        }

        if (pages.Count == 0) {
            throw new InvalidOperationException("Page selector resolved to an empty page set.");
        }

        return pages.AsReadOnly();
    }

    // Exclusions are retained as intervals and parity predicates, independent of the document page count.
    private static void MergeExcludedRanges(List<ExcludedRange> ranges) {
        ranges.Sort(static (left, right) => left.FirstPage.CompareTo(right.FirstPage));
        int retained = 0;
        for (int i = 0; i < ranges.Count; i++) {
            ExcludedRange next = ranges[i];
            if (retained > 0 && next.FirstPage <= (long)ranges[retained - 1].LastPage + 1) {
                ExcludedRange previous = ranges[retained - 1];
                ranges[retained - 1] = new ExcludedRange(previous.FirstPage, Math.Max(previous.LastPage, next.LastPage));
            } else {
                ranges[retained++] = next;
            }
        }
        ranges.RemoveRange(retained, ranges.Count - retained);
    }

    private static void AppendResolvedPages(ResolvedTerm term, ResolvedExclusions excluded, List<int> pages, int maximumPages, string owner, string limitName) {
        if (excluded.ExcludeOdd && excluded.ExcludeEven) return;

        // A long cursor lets a terminal page or exclusion end at int.MaxValue without wrapping.
        long page = term.First;
        long step = term.Step;
        if (step == 2) {
            if (excluded.IsParityExcluded(page)) return;
        } else if (excluded.ExcludeOdd || excluded.ExcludeEven) {
            if (excluded.IsParityExcluded(page)) page += step;
            step *= 2;
        }
        long parity = page & 1;
        while (step > 0 ? page <= term.Last : page >= term.Last) {
            if (excluded.TryGetRange(page, out ExcludedRange range)) {
                // Jump over a whole covered run, then restore the inclusion's surviving parity.
                page = step > 0 ? (long)range.LastPage + 1 : (long)range.FirstPage - 1;
                if ((step == 2 || step == -2) && (page & 1) != parity) page += step > 0 ? 1 : -1;
                continue;
            }

            if (pages.Count >= maximumPages) {
                throw new OfficeLimitExceededException(owner, limitName, maximumPages, message: "Page selection exceeds the limit of " + maximumPages + " pages.");
            }
            pages.Add((int)page);
            page += step;
        }
    }

    /// <inheritdoc />
    public bool Equals(OfficePageSelector? other) {
        return other is not null && string.Equals(_expression, other._expression, StringComparison.OrdinalIgnoreCase);
    }

    /// <inheritdoc />
    public override bool Equals(object? obj) {
        return obj is OfficePageSelector other && Equals(other);
    }

    /// <inheritdoc />
    public override int GetHashCode() {
        return StringComparer.OrdinalIgnoreCase.GetHashCode(_expression);
    }

    /// <inheritdoc />
    public override string ToString() {
        return _expression;
    }

    // Splits on separators outside double quotes, so a quoted name can contain a comma or semicolon. A doubled quote inside
    // a quoted name toggles twice, so it stays inside the name.
    private static List<string> SplitTerms(string expression, string paramName) {
        var terms = new List<string>();
        int start = 0;
        bool quoted = false;
        for (int i = 0; i < expression.Length; i++) {
            char c = expression[i];
            if (c == '"') quoted = !quoted;
            else if (!quoted && Array.IndexOf(TermSeparators, c) >= 0) {
                terms.Add(expression.Substring(start, i - start));
                start = i + 1;
            }
        }
        if (quoted) throw new ArgumentException("Page selector expression has an unterminated quote. Quote a name that contains a quote and double the quote inside it, for example \"Data\"\"2024\".", paramName);
        terms.Add(expression.Substring(start));
        return terms;
    }

    // A term that is not page syntax and contains a letter is a part name; malformed numbers stay errors.
    private static SelectorTerm ParseTermOrName(string token, bool exclude, string paramName) {
        try {
            return ParseTerm(token, exclude, paramName);
        } catch (FormatException) when (HasLetter(token) && !StartsWithPageAlias(token)) {
            return SelectorTerm.Named(token, exclude, paramName);
        } catch (FormatException exception) when (HasLetter(token)) {
            throw new FormatException(exception.Message + " A part name that starts like a page term needs quotes, for example \"Last Quarter\".", exception);
        }
    }

    // "last+" or "end-x" is a mistyped page term, not a name; "Ending" or "Zurich" is a name.
    private static bool StartsWithPageAlias(string token) {
        foreach (string alias in new[] { "last", "end", "z" }) {
            if (token.Length >= alias.Length && token.StartsWith(alias, StringComparison.OrdinalIgnoreCase)
                && (token.Length == alias.Length || !char.IsLetter(token[alias.Length]))) {
                return true;
            }
        }
        return false;
    }

    private static bool HasLetter(string token) {
        foreach (char c in token) {
            if (char.IsLetter(c)) return true;
        }
        return false;
    }

    private static SelectorTerm ParseTerm(string token, bool exclude, string paramName) {
        if (token.Equals("all", StringComparison.OrdinalIgnoreCase)) {
            return SelectorTerm.All(exclude);
        }

        if (token.Equals("odd", StringComparison.OrdinalIgnoreCase)) {
            return SelectorTerm.Odd(exclude);
        }

        if (token.Equals("even", StringComparison.OrdinalIgnoreCase)) {
            return SelectorTerm.Even(exclude);
        }

        int dotRange = token.IndexOf("..", StringComparison.Ordinal);
        if (dotRange >= 0) {
            if (token.IndexOf("..", dotRange + 2, StringComparison.Ordinal) >= 0) {
                throw new ArgumentException("Page selector range must contain exactly two endpoints.", paramName);
            }

            string first = token.Substring(0, dotRange).Trim();
            string last = token.Substring(dotRange + 2).Trim();
            return SelectorTerm.Range(ParseEndpoint(first, paramName), ParseEndpoint(last, paramName), exclude);
        }

        int numericDash = FindNumericRangeDash(token);
        if (numericDash > 0) {
            string first = token.Substring(0, numericDash).Trim();
            string last = token.Substring(numericDash + 1).Trim();
            return SelectorTerm.Range(ParseEndpoint(first, paramName), ParseEndpoint(last, paramName), exclude);
        }

        return SelectorTerm.Page(ParseEndpoint(token, paramName), exclude);
    }

    private static int FindNumericRangeDash(string token) {
        for (int i = 1; i < token.Length - 1; i++) {
            if (token[i] == '-' && char.IsDigit(token[i - 1]) && char.IsDigit(token[i + 1])) {
                return i;
            }
        }

        return -1;
    }

    private static PageEndpoint ParseEndpoint(string text, string paramName) {
        if (text.Length == 0) {
            throw new ArgumentException("Page selector endpoint cannot be empty.", paramName);
        }

        if (int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int absolutePage)) {
            if (absolutePage < 1) {
                throw new ArgumentOutOfRangeException(paramName, "Absolute page numbers must be 1 or greater.");
            }

            return PageEndpoint.Absolute(absolutePage);
        }

        string lowered = text.ToLowerInvariant();
        string alias;
        if (lowered.StartsWith("last", StringComparison.Ordinal)) {
            alias = "last";
        } else if (lowered.StartsWith("end", StringComparison.Ordinal)) {
            alias = "end";
        } else if (lowered.Length > 0 && lowered[0] == 'z') {
            alias = "z";
        } else {
            throw new FormatException("Page selector endpoint must be a positive page number or last-page alias.");
        }

        string suffix = lowered.Substring(alias.Length);
        if (suffix.Length == 0) {
            return PageEndpoint.FromEnd(0);
        }

        if (!TryParseLastPageOffset(suffix, out int offset)) {
            throw new FormatException("Last-page offsets must use the form last-N.");
        }

        return PageEndpoint.FromEnd(offset);
    }

    private static bool TryParseLastPageOffset(string suffix, out int offset) {
        offset = 0;
        if (suffix.Length < 2 || suffix[0] != '-') {
            return false;
        }

        try {
            checked {
                for (int i = 1; i < suffix.Length; i++) {
                    char digit = suffix[i];
                    if (digit < '0' || digit > '9') {
                        return false;
                    }

                    offset = (offset * 10) + digit - '0';
                }
            }
        } catch (OverflowException) {
            return false;
        }

        return true;
    }

    private readonly struct PageEndpoint {
        private PageEndpoint(int value, bool fromEnd) {
            Value = value;
            IsFromEnd = fromEnd;
        }

        public int Value { get; }
        public bool IsFromEnd { get; }

        public static PageEndpoint Absolute(int page) => new PageEndpoint(page, fromEnd: false);
        public static PageEndpoint FromEnd(int offset) => new PageEndpoint(offset, fromEnd: true);

        public int Resolve(int pageCount) {
            int page = IsFromEnd ? pageCount - Value : Value;
            if (page < 1 || page > pageCount) {
                throw new ArgumentOutOfRangeException(nameof(pageCount), "Page selector endpoint falls outside the document page count.");
            }

            return page;
        }
    }

    private enum SelectorTermKind {
        Page,
        Range,
        All,
        Odd,
        Even,
        Name
    }

    private readonly struct ResolvedTerm {
        public ResolvedTerm(int first, int last, int step) {
            First = first;
            Last = last;
            Step = step;
        }

        public int First { get; }
        public int Last { get; }
        public int Step { get; }
    }

    private readonly struct ExcludedRange {
        internal ExcludedRange(int firstPage, int lastPage) { FirstPage = firstPage; LastPage = lastPage; }
        internal int FirstPage { get; }
        internal int LastPage { get; }
    }

    private readonly struct ResolvedExclusions {
        private readonly List<ExcludedRange> _ranges;

        public ResolvedExclusions(List<ExcludedRange> ranges, bool excludeOdd, bool excludeEven) {
            _ranges = ranges;
            ExcludeOdd = excludeOdd;
            ExcludeEven = excludeEven;
        }

        public bool ExcludeOdd { get; }
        public bool ExcludeEven { get; }

        public bool IsParityExcluded(long page) => (page & 1) == 1 ? ExcludeOdd : ExcludeEven;

        public bool TryGetRange(long page, out ExcludedRange range) {
            int first = 0;
            int last = _ranges.Count - 1;
            while (first <= last) {
                int middle = first + (last - first) / 2;
                ExcludedRange candidate = _ranges[middle];
                if (page < candidate.FirstPage) {
                    last = middle - 1;
                } else if (page > candidate.LastPage) {
                    first = middle + 1;
                } else {
                    range = candidate;
                    return true;
                }
            }

            range = default;
            return false;
        }
    }

    private readonly struct SelectorTerm {
        private SelectorTerm(SelectorTermKind kind, PageEndpoint first, PageEndpoint last, bool exclude, string? name = null) {
            Kind = kind;
            First = first;
            Last = last;
            Exclude = exclude;
            Name = name;
        }

        public string? Name { get; }

        // A quoted name is taken exactly as written, so a part whose name has leading or trailing spaces can still be selected;
        // a doubled quote inside it stands for one quote character.
        public static SelectorTerm Named(string name, bool exclude, string paramName, bool quoted = false) {
            string value = quoted ? name.Replace("\"\"", "\"") : name.Trim();
            if (value.Length == 0) throw new ArgumentException("Page selector names cannot be empty.", paramName);
            return new SelectorTerm(SelectorTermKind.Name, default, default, exclude, value);
        }

        public SelectorTermKind Kind { get; }
        public PageEndpoint First { get; }
        public PageEndpoint Last { get; }
        public bool Exclude { get; }

        public static SelectorTerm Page(PageEndpoint page, bool exclude) => new SelectorTerm(SelectorTermKind.Page, page, page, exclude);
        public static SelectorTerm Range(PageEndpoint first, PageEndpoint last, bool exclude) => new SelectorTerm(SelectorTermKind.Range, first, last, exclude);
        public static SelectorTerm All(bool exclude) => new SelectorTerm(SelectorTermKind.All, default, default, exclude);
        public static SelectorTerm Odd(bool exclude) => new SelectorTerm(SelectorTermKind.Odd, default, default, exclude);
        public static SelectorTerm Even(bool exclude) => new SelectorTerm(SelectorTermKind.Even, default, default, exclude);

        public ResolvedTerm Resolve(int pageCount) {
            if (Kind == SelectorTermKind.All) {
                return new ResolvedTerm(1, pageCount, 1);
            }

            if (Kind == SelectorTermKind.Odd || Kind == SelectorTermKind.Even) {
                int first = Kind == SelectorTermKind.Odd ? 1 : 2;
                return new ResolvedTerm(first, pageCount, 2);
            }

            int resolvedFirst = First.Resolve(pageCount);
            int resolvedLast = Last.Resolve(pageCount);
            int direction = resolvedFirst <= resolvedLast ? 1 : -1;
            return new ResolvedTerm(resolvedFirst, resolvedLast, direction);
        }
    }
}
