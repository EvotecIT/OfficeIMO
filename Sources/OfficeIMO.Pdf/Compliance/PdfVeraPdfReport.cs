using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Pdf;

/// <summary>The outcome of one PDF in a veraPDF XML report.</summary>
internal sealed class PdfVeraPdfReport {
    private const int MaxDescriptionCharacters = 300;
    private static readonly string[] ErrorCounts = { "failedToParse", "encrypted", "outOfMemory", "veraExceptions" };
    private static readonly char[] WhiteSpace = { ' ', '\t', '\r', '\n' };
    private readonly IReadOnlyList<XElement> _failedRules;

    private PdfVeraPdfReport(string version, bool isCompliant, IReadOnlyList<XElement> failedRules) {
        Version = version;
        IsCompliant = isCompliant;
        _failedRules = failedRules;
    }

    internal string Version { get; }

    internal bool IsCompliant { get; }

    /// <summary>Reads a report that must hold one finished check of a PDF of this size against this profile.</summary>
    /// <exception cref="InvalidDataException">The report is incomplete, contradicts itself, or describes another file or profile.</exception>
    internal static PdfVeraPdfReport Read(string xml, PdfComplianceProfile profile, long sizeBytes) {
        XDocument document;
        using (var text = new StringReader(xml))
        using (XmlReader reader = XmlReader.Create(text, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) {
            document = XDocument.Load(reader);
        }

        XElement report = document.Root!;
        if (report.Name != "report") throw new InvalidDataException("The output is not a veraPDF report.");
        string? version = report.Elements("buildInformation").Elements("releaseDetails")
            .Where(static release => (string?)release.Attribute("id") == "core").Select(static release => (string?)release.Attribute("version")).FirstOrDefault();
        if (string.IsNullOrWhiteSpace(version)) throw new InvalidDataException("The report doesn't name the veraPDF version.");
        XElement job = Single(report.Elements("jobs").Elements("job"), "checked file");
        if (job.Element("taskException") is { } failure)
            throw new InvalidDataException("veraPDF could not check the PDF: " + OneLine((string?)failure.Element("exceptionMessage") ?? "no reason given") + ".");
        if ((string?)job.Element("item")?.Attribute("size") != sizeBytes.ToString(CultureInfo.InvariantCulture))
            throw new InvalidDataException("The report describes a file of another size.");

        XElement validation = Single(job.Elements("validationReport"), "validation result");
        string profileName = (string?)validation.Attribute("profileName") ?? string.Empty;
        // "PDF/A-3b validation profile", "PDF/UA-2 + Tagged PDF validation profile"
        if (!profileName.StartsWith(profile.DisplayName() + " ", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("The report is for \"" + profileName + "\" instead of " + profile.DisplayName() + ".");
        if ((string?)validation.Attribute("jobEndStatus") != "normal") throw new InvalidDataException("veraPDF stopped before it finished the check.");
        XElement summary = Single(report.Elements("batchSummary"), "summary");
        if ((string?)summary.Attribute("totalJobs") != "1"
            || ErrorCounts.Any(name => (string?)summary.Attribute(name) != "0"))
            throw new InvalidDataException("The report counts errors during the check.");

        XElement[] failedRules = validation.Elements("details").Elements("rule")
            .Where(static rule => string.Equals((string?)rule.Attribute("status"), "failed", StringComparison.OrdinalIgnoreCase))
            .OrderBy(static rule => (string?)rule.Attribute("specification"), StringComparer.Ordinal)
            .ThenBy(static rule => SortKey(RuleId(rule)), StringComparer.Ordinal)
            .ToArray();
        XElement details = Single(validation.Elements("details"), "rule count");
        switch ((string?)validation.Attribute("isCompliant")) {
            case "true":
                if (failedRules.Length != 0 || (string?)details.Attribute("failedRules") != "0" || (string?)details.Attribute("failedChecks") != "0")
                    throw new InvalidDataException("The report says the PDF conforms and also lists failures.");
                return new PdfVeraPdfReport(version!, true, failedRules);
            case "false":
                if (failedRules.Length == 0 || (string?)details.Attribute("failedRules") != failedRules.Length.ToString(CultureInfo.InvariantCulture))
                    throw new InvalidDataException("The report says the PDF doesn't conform but doesn't list every failed rule.");
                return new PdfVeraPdfReport(version!, false, failedRules);
            default:
                throw new InvalidDataException("The report doesn't say whether the PDF conforms.");
        }
    }

    /// <summary>One line with the outcome, then one line for each failed rule, such as <c>6.1.3-1 (ISO 19005-3:2012, 1 failed check): ...</c>.</summary>
    internal string Describe(string profileName) {
        if (IsCompliant) return "veraPDF " + Version + " found that the PDF conforms to " + profileName + ".";
        var text = new StringBuilder("veraPDF ").Append(Version).Append(" found that the PDF does not conform to ").Append(profileName)
            .Append(". Failed rules: ").Append(_failedRules.Count.ToString(CultureInfo.InvariantCulture)).Append('.');
        foreach (XElement rule in _failedRules) {
            string checks = (string?)rule.Attribute("failedChecks") ?? "0";
            text.Append('\n').Append(RuleId(rule)).Append(" (").Append((string?)rule.Attribute("specification")).Append(", ").Append(checks)
                .Append(checks == "1" ? " failed check): " : " failed checks): ").Append(OneLine((string?)rule.Element("description") ?? string.Empty));
        }
        return text.ToString();
    }

    private static string RuleId(XElement rule) => (string?)rule.Attribute("clause") + "-" + (string?)rule.Attribute("testNumber");

    // Pads the numbers so 6.2.10 sorts after 6.2.9.
    private static string SortKey(string ruleId) => string.Join(".", ruleId.Split('.', '-').Select(static part => part.PadLeft(6, '0')));

    private static string OneLine(string text) {
        string line = string.Join(" ", text.Split(WhiteSpace, StringSplitOptions.RemoveEmptyEntries));
        return Shorten(line, MaxDescriptionCharacters);
    }

    internal static string Shorten(string text, int maximumCharacters) =>
        text.Length <= maximumCharacters ? text : new StringBuilder(text, 0, maximumCharacters, maximumCharacters + 3).Append("...").ToString();

    private static XElement Single(IEnumerable<XElement> elements, string what) {
        XElement[] found = elements.Take(2).ToArray();
        return found.Length == 1 ? found[0] : throw new InvalidDataException("The report must hold one " + what + ".");
    }
}
