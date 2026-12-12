using OfficeIMO.Entities;
using System.Globalization;

namespace OfficeIMO.Pdf;

internal sealed class PdfRedactionEntitySearch {
    private readonly EntityFinder _finder;

    internal PdfRedactionEntitySearch(IEnumerable<string> selectors, double minimumConfidence) {
        if (double.IsNaN(minimumConfidence) || minimumConfidence < 0 || minimumConfidence > 1)
            throw new ArgumentOutOfRangeException(nameof(minimumConfidence));
        var options = new EntityFinderOptions { MinimumConfidence = minimumConfidence };
        foreach (string selector in selectors) {
            var schemes = EntityCatalog.Default.Schemes.Where(scheme =>
                scheme.Id.Equals(selector, StringComparison.OrdinalIgnoreCase) ||
                scheme.Kind.ToString().Equals(selector, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (schemes.Length == 0) throw new ArgumentException("Unknown entity kind or scheme.", nameof(selectors));
            foreach (EntityScheme scheme in schemes) options.IncludeSchemes.Add(scheme.Id);
        }
        _finder = new EntityFinder(options: options);
    }

    internal IReadOnlyList<EntityMatch> Find(string text, System.Threading.CancellationToken cancellationToken = default) {
        EntityFindResult result = _finder.Find(text, cancellationToken);
        if (result.Truncated) throw new InvalidDataException("Entity search exceeded its recognition limits.");
        return result.Matches;
    }

    // Geometry selection carries an opaque key until the area receives its search criteria.
    private readonly Dictionary<string, IReadOnlyList<PdfRedactionEntity>> _selections = new(StringComparer.Ordinal);

    internal string Register(IEnumerable<EntityMatch> matches) =>
        Register(matches.Select(static match => new PdfRedactionEntity(match.Scheme.Id, match.Confidence)));

    internal string Register(IEnumerable<PdfRedactionEntity> matches) {
        string key = "entity:" + _selections.Count.ToString(CultureInfo.InvariantCulture);
        _selections.Add(key, Array.AsReadOnly(matches.ToArray()));
        return key;
    }

    internal string CombineLabels(IEnumerable<string> labels, string fallback) {
        var evidence = labels.SelectMany(Resolve)
            .GroupBy(item => (item.Scheme, item.Confidence))
            .Select(items => items.First()).ToArray();
        return evidence.Length == 0 ? fallback : Register(evidence);
    }

    internal IReadOnlyList<PdfRedactionEntity> Resolve(string? label) =>
        label != null && _selections.TryGetValue(label, out var selection) ? selection : Array.Empty<PdfRedactionEntity>();
}
