using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

internal static partial class WordFieldUpdater {
    private const int BibliographyNs = OfficeXmlNamespaces.Bibliography;

    /// <summary>
    /// Writes a new citation or bibliography field in the APA form that Word uses by default. A result that Word calculated
    /// has formatting and paragraphs of its own, so it is left alone.
    /// </summary>
    private static bool TryEvaluateBibliographyField(WordDocument document, MutableFieldCandidate candidate,
        WordFieldInventory.ParsedFieldInstruction parsed, FieldEvaluationState state, out string? value, out WordFieldUpdateStatus status, out string message) {
        value = null;
        status = WordFieldUpdateStatus.Unsupported;
        bool isCitation = parsed.FieldType == WordFieldType.Citation;
        if (!state.FillsNewFields && GetResultText(candidate) != PlaceholderText(parsed.FieldType!.Value)) {
            message = "The citation or bibliography already has a result, which Word keeps up to date.";
            return false;
        }
        if (!WordBibliography.UsesDefaultStyle(document)) {
            message = "The document's citation style is calculated by Word.";
            return false;
        }
        if (parsed.Switches.Any(item => !item.TrimStart().StartsWith("\\l", StringComparison.OrdinalIgnoreCase))) {
            message = "The switches of this citation or bibliography are calculated by Word.";
            return false;
        }

        Dictionary<string, WordBibliographySource> sources = document.BibliographySourceValues;
        if (isCitation) {
            string? tag = parsed.Instructions.FirstOrDefault() is { } first ? TrimQuotes(first) : null;
            if (tag == null || !sources.TryGetValue(tag, out WordBibliographySource? source)) {
                message = $"The document has no bibliography source '{tag}'.";
                return false;
            }
            value = "(" + CitedText(source, sources.Values) + ")";
        } else {
            if (sources.Count == 0) {
                message = "The document has no bibliography sources.";
                return false;
            }
            value = string.Join("\n", sources.Values.Select(BibliographyEntry).OrderBy(entry => entry, StringComparer.CurrentCultureIgnoreCase));
        }
        if (!TryApplyReferenceTextFormat(parsed.FormatSwitches, value, out string formatted, out string? unsupportedFormat)) {
            value = null;
            message = $"The format switch {unsupportedFormat} of this citation or bibliography is calculated by Word.";
            return false;
        }
        value = formatted;
        status = WordFieldUpdateStatus.Updated;
        message = "Updated from the document's bibliography sources.";
        return true;
    }

    private static string YearOf(WordBibliographySource source) => string.IsNullOrWhiteSpace(source.Year) ? "n.d." : source.Year!.Trim();

    /// <summary>The people of the source as last name and initials, from <c>b:Author/b:Author/b:NameList</c>.</summary>
    private static List<(string Last, string Initials)> ReadAuthors(WordBibliographySource source) {
        var names = new List<(string, string)>();
        foreach (OfficeXmlNode person in source.Node.Child(BibliographyNs, "Author").Child(BibliographyNs, "Author")
            .Child(BibliographyNs, "NameList").Children(BibliographyNs, "Person")) {
            string last = person.ChildText(BibliographyNs, "Last")?.Trim() ?? string.Empty;
            string given = person.ChildText(BibliographyNs, "First") + " " + person.ChildText(BibliographyNs, "Middle");
            string initials = string.Join(" ", given.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Select(name => name.Substring(0, 1) + "."));
            if (last.Length > 0) names.Add((last, initials));
        }
        return names;
    }

    /// <summary>
    /// The text of a citation as Word writes it, so that updating the field in Word doesn't change it: the title is added
    /// when another source of the document has the same first author, and a missing year is left out.
    /// </summary>
    private static string CitedText(WordBibliographySource source, IEnumerable<WordBibliographySource> sources) {
        var parts = new List<string> { CitedNames(source) };
        if (ReadAuthors(source) is { Count: > 0 } authors && !string.IsNullOrWhiteSpace(source.Title) &&
            sources.Any(other => other != source && ReadAuthors(other) is { Count: > 0 } others && others[0] == authors[0])) parts.Add(source.Title!.Trim());
        if (!string.IsNullOrWhiteSpace(source.Year)) parts.Add(source.Year!.Trim());
        return string.Join(", ", parts);
    }

    private static string CitedNames(WordBibliographySource source) {
        string[] authors = ReadAuthors(source).Select(author => author.Last).ToArray();
        if (authors.Length > 5) return authors[0] + ", et al.";
        if (authors.Length == 2) return authors[0] + " & " + authors[1];
        if (authors.Length > 0) return JoinNames(authors);
        if (!string.IsNullOrWhiteSpace(source.Author)) return source.Author!.Trim();
        return string.IsNullOrWhiteSpace(source.Title) ? source.Tag ?? string.Empty : source.Title!.Trim();
    }

    private static string JoinNames(string[] names) => names.Length == 1 ? names[0]
        : string.Join(", ", names.Take(names.Length - 1)) + ", & " + names[names.Length - 1];

    private static string BibliographyEntry(WordBibliographySource source) {
        string[] authors = ReadAuthors(source).Select(author => author.Initials.Length == 0 ? author.Last : author.Last + ", " + author.Initials).ToArray();
        string names = authors.Length > 7 ? string.Join(", ", authors.Take(6)) + ", . . . " + authors[authors.Length - 1]
            : authors.Length > 0 ? JoinNames(authors) : source.Author?.Trim() ?? string.Empty;
        string title = source.Title?.Trim() ?? string.Empty;
        string year = "(" + YearOf(source) + ").";
        // Without an author the title comes first.
        string entry = names.Length > 0 ? Sentence(names) + " " + year + (title.Length > 0 ? " " + Sentence(title) : string.Empty)
            : title.Length > 0 ? Sentence(title) + " " + year : year;
        string? journal = source.Node.ChildText(BibliographyNs, "JournalName");
        string? publisher = source.Node.ChildText(BibliographyNs, "Publisher");
        string? city = source.Node.ChildText(BibliographyNs, "City");
        if (!string.IsNullOrWhiteSpace(journal)) entry += " " + Sentence(journal!.Trim());
        if (!string.IsNullOrWhiteSpace(publisher)) entry += " " + Sentence((string.IsNullOrWhiteSpace(city) ? string.Empty : city!.Trim() + ": ") + publisher!.Trim());
        return entry;
    }

    private static string Sentence(string text) => text.EndsWith(".", StringComparison.Ordinal) ? text : text + ".";
}
