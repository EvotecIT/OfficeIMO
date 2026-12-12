using System.Text.RegularExpressions;

namespace OfficeIMO.Pdf;

/// <summary>
/// The literal and regular-expression criteria behind a search-derived area. They travel with the area
/// so a plan rebuilt from selected areas can still clear and check copies of the searched text held
/// outside the page content. Literals follow the case rule of the search that matched the page text,
/// so a copy and its page text are found or kept together.
/// </summary>
internal sealed class PdfRedactionSearchCriteria {
    private readonly string[] _literals;
    private readonly Regex[] _expressions;
    private readonly StringComparison _comparison;

    private PdfRedactionSearchCriteria(string[] literals, Regex[] expressions, StringComparison comparison, bool coversAllPages, IReadOnlyCollection<string> affectedFields, IReadOnlyCollection<int> pageNumbers, PdfRedactionEntitySearch? entities) {
        Entities = entities;
        _literals = literals;
        _expressions = expressions;
        _comparison = comparison;
        CoversAllPages = coversAllPages;
        AffectedFields = affectedFields;
        PageNumbers = pageNumbers;
    }

    /// <summary>True when the search wasn't limited to pages, so content tied to no page is in scope.</summary>
    internal PdfRedactionEntitySearch? Entities { get; }
    internal bool CoversAllPages { get; }
    internal IReadOnlyCollection<int> PageNumbers { get; }

    /// <summary>Names of the fields this search clears. A name survives the renumbering of a rewrite, so identity can skip them.</summary>
    internal IReadOnlyCollection<string> AffectedFields { get; }

    internal PdfRedactionSearchCriteria WithAffectedFields(IEnumerable<string> fields) =>
        new PdfRedactionSearchCriteria(_literals, _expressions, _comparison, CoversAllPages, new HashSet<string>(fields, StringComparer.Ordinal), PageNumbers, Entities);

    internal static PdfRedactionSearchCriteria? Create(IEnumerable<string> literals, IEnumerable<Regex> expressions, bool matchCase, bool coversAllPages, IReadOnlyCollection<int>? pageNumbers = null, PdfRedactionEntitySearch? entities = null) {
        string[] literalCriteria = literals.ToArray();
        Regex[] expressionCriteria = expressions.ToArray();
        return entities is null && literalCriteria.Length == 0 && expressionCriteria.Length == 0
            ? null : new PdfRedactionSearchCriteria(literalCriteria, expressionCriteria, matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase, coversAllPages, Array.Empty<string>(), pageNumbers ?? Array.Empty<int>(), entities);
    }

    // Only the planning scan collects evidence. Verification uses the immutable criteria copy.
    internal Action<PdfRedactionEntity>? OnEntity { get; set; }

    private bool MatchesEntity(string text) {
        if (Entities == null) return false;
        var matches = Entities.Find(text);
        if (OnEntity != null) {
            foreach (var match in matches) OnEntity(new PdfRedactionEntity(match.Scheme.Id, match.Confidence));
        }
        return matches.Count > 0;
    }

    internal bool MatchesRepresentations(IEnumerable<string> representations) {
        if (OnEntity == null) return representations.Any(Matches);

        // A raw match does not account for identifiers found only after decoding the same holder.
        bool found = false;
        foreach (var text in representations.Distinct(StringComparer.Ordinal)) {
            found |= Matches(text);
        }
        return found;
    }

    internal bool Matches(string text) =>
        OnEntity != null && MatchesEntity(text) ||
        _literals.Any(literal => PdfTextSearchNormalization.Contains(text, literal, _comparison)) ||
        _expressions.Any(expression => expression.IsMatch(text)) || OnEntity == null && MatchesEntity(text);
}
