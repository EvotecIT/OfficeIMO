using System.Text.RegularExpressions;

namespace OfficeIMO.Pdf;

/// <summary>Explicit criteria used to derive reviewable redaction rectangles from logical content.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfRedactionSearchOptions : IPdfOperationCancellation {
    private readonly List<string> _entities = new();

    /// <summary>Scheme identifiers or entity kinds selected for native text search.</summary>
    public IList<string> Entities => _entities;

    /// <summary>Minimum recognition confidence, from zero to one.</summary>
    public double MinimumConfidence { get; set; } = 0.5;

    /// <summary>Search for any of the specified entity kinds or scheme identifiers.</summary>
    public PdfRedactionSearchOptions AddEntity(params string[] values) {
        AddValues(_entities, values, nameof(values));
        return this;
    }

    internal PdfRedactionEntitySearch? EntitySearch { get; set; }

    private readonly List<string> _literalText = new List<string>();
    private readonly List<string> _regularExpressions = new List<string>();
    private readonly List<string> _formFieldNames = new List<string>();
    private readonly HashSet<PdfLogicalElementKind> _logicalElementKinds = new HashSet<PdfLogicalElementKind>();

    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => MemberwiseClone();

    /// <summary>Case-sensitive literal matching when true.</summary>
    public bool MatchCase { get; set; }

    /// <summary>Selection granularity for literal and regular-expression criteria. Defaults to complete logical blocks.</summary>
    /// <remarks>MatchedGlyphs requires native encoded glyph evidence and cannot be combined with logical-kind criteria.</remarks>
    public PdfRedactionTextSelection TextSelection { get; set; }

    /// <summary>Intersecting-content policy applied to generated areas. Defaults to text and underlay removal.</summary>
    /// <remarks>Choose TextOnly to preserve images and artwork underneath text-search marks.</remarks>
    public PdfRedactionContentScope ContentScope { get; set; } = PdfRedactionContentScope.TextAndUnderlay;

    /// <summary>Timeout applied independently to every regular-expression match.</summary>
    public TimeSpan RegexTimeout { get; set; } = TimeSpan.FromSeconds(2);

    /// <summary>Maximum candidate rectangles produced before planning stops fail-closed.</summary>
    public int MaxCandidates { get; set; } = 100_000;

    /// <summary>Pages to search; null searches every page. Candidate limits apply only to these pages.</summary>
    public OfficePageSelector? PageSelector { get; set; }

    /// <summary>The selected pages of the searched document. Empty when the search is not limited to pages.</summary>
    internal IReadOnlyCollection<int> SearchedPages { get; private set; } = Array.Empty<int>();

    /// <summary>Copies these options for one document and resolves the page selection against its page count.</summary>
    internal PdfRedactionSearchOptions BindPages(int pageCount) {
        var bound = (PdfRedactionSearchOptions)MemberwiseClone();
        bound.SearchedPages = PageSelector is null ? Array.Empty<int>() : new HashSet<int>(PageSelector.Resolve(pageCount));
        return bound;
    }

    /// <summary>Regular-expression options. CultureInvariant is recommended for reproducible plans.</summary>
    public RegexOptions RegexOptions { get; set; } = RegexOptions.CultureInvariant;

    /// <summary>Literal text criteria.</summary>
    public IList<string> LiteralText => _literalText;

    /// <summary>Regular-expression criteria.</summary>
    public IList<string> RegularExpressions => _regularExpressions;

    /// <summary>Fully qualified AcroForm field names whose widgets should be selected.</summary>
    public IList<string> FormFieldNames => _formFieldNames;

    /// <summary>Logical element kinds whose text blocks should be selected.</summary>
    public ISet<PdfLogicalElementKind> LogicalElementKinds => _logicalElementKinds;

    /// <summary>Adds literal text criteria.</summary>
    public PdfRedactionSearchOptions AddLiteral(params string[] values) { AddValues(_literalText, values, nameof(values)); return this; }

    /// <summary>Adds bounded regular-expression criteria.</summary>
    public PdfRedactionSearchOptions AddRegex(params string[] patterns) { AddValues(_regularExpressions, patterns, nameof(patterns)); return this; }

    /// <summary>Adds fully qualified AcroForm field names.</summary>
    public PdfRedactionSearchOptions AddFormField(params string[] fieldNames) { AddValues(_formFieldNames, fieldNames, nameof(fieldNames)); return this; }

    /// <summary>Adds logical element kinds such as Heading, ListItem, or TextBlock.</summary>
    public PdfRedactionSearchOptions AddLogicalKind(params PdfLogicalElementKind[] kinds) { Guard.NotNull(kinds, nameof(kinds)); for (int i = 0; i < kinds.Length; i++) _logicalElementKinds.Add(kinds[i]); return this; }

    private static void AddValues(List<string> target, string[] values, string parameterName) { Guard.NotNull(values, parameterName); for (int i = 0; i < values.Length; i++) { Guard.NotNullOrWhiteSpace(values[i], parameterName); target.Add(values[i]); } }
}
