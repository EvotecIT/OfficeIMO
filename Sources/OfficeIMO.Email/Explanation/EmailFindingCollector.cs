using System.Collections.ObjectModel;

namespace OfficeIMO.Email;

/// <summary>Collects findings and coverage in area order under a per-area limit.</summary>
internal sealed class EmailFindingCollector {
    private const int MaxEvidenceCharacters = 300;
    private static readonly EmailExplanationArea[] Areas = {
        EmailExplanationArea.Delivery, EmailExplanationArea.Authentication, EmailExplanationArea.Sender, EmailExplanationArea.Links,
        EmailExplanationArea.HiddenText, EmailExplanationArea.Attachments, EmailExplanationArea.Report
    };
    private readonly int _maxFindingsPerArea;
    private readonly Dictionary<EmailExplanationArea, List<EmailFinding>> _findings = new Dictionary<EmailExplanationArea, List<EmailFinding>>();
    private readonly Dictionary<EmailExplanationArea, List<string>> _gaps = new Dictionary<EmailExplanationArea, List<string>>();
    private readonly HashSet<EmailExplanationArea> _notChecked = new HashSet<EmailExplanationArea>();

    internal EmailFindingCollector(int maxFindingsPerArea) => _maxFindingsPerArea = maxFindingsPerArea;

    internal void Information(string code, EmailExplanationArea area, EmailFindingBasis basis, string message, string? location,
        params (string Name, string? Value)[] evidence) =>
        Add(code, area, OfficeDiagnosticSeverity.Information, basis, message, location, evidence);

    internal void Warning(string code, EmailExplanationArea area, EmailFindingBasis basis, string message, string? location,
        params (string Name, string? Value)[] evidence) =>
        Add(code, area, OfficeDiagnosticSeverity.Warning, basis, message, location, evidence);

    internal void Add(string code, EmailExplanationArea area, OfficeDiagnosticSeverity severity, EmailFindingBasis basis,
        string message, string? location, params (string Name, string? Value)[] evidence) {
        if (!_findings.TryGetValue(area, out List<EmailFinding>? findings)) _findings.Add(area, findings = new List<EmailFinding>());
        if (findings.Count >= _maxFindingsPerArea) {
            Gap(area, "More findings were made than the configured limit.");
            return;
        }
        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach ((string name, string? value) in evidence) {
            if (value != null) values[name] = Clean(value);
        }
        findings.Add(new EmailFinding(code, area, severity, basis, message, location, new ReadOnlyDictionary<string, string>(values)));
    }

    /// <summary>Records content of an area that was not checked.</summary>
    internal void Gap(EmailExplanationArea area, string reason) {
        if (!_gaps.TryGetValue(area, out List<string>? reasons)) _gaps.Add(area, reasons = new List<string>());
        if (!reasons.Contains(reason)) reasons.Add(reason);
    }

    internal void NotChecked(EmailExplanationArea area, string reason) {
        _notChecked.Add(area);
        Gap(area, reason);
    }

    internal IReadOnlyList<EmailFinding> BuildFindings() =>
        _findings.OrderBy(pair => pair.Key).SelectMany(pair => pair.Value).ToArray();

    internal IReadOnlyList<EmailExplanationCoverage> BuildCoverage() =>
        Areas.Select(area => {
            string? message = _gaps.TryGetValue(area, out List<string>? reasons) ? string.Join(" ", reasons) : null;
            EmailExplanationStatus status = _notChecked.Contains(area) ? EmailExplanationStatus.NotChecked
                : message != null ? EmailExplanationStatus.Partial : EmailExplanationStatus.Completed;
            return new EmailExplanationCoverage(area, status, message);
        }).ToArray();

    /// <summary>
    /// Shortens a value, joins its lines and makes characters visible that would change how the evidence itself is displayed.
    /// </summary>
    internal static string Clean(string value) {
        var builder = new StringBuilder(Math.Min(value.Length, MaxEvidenceCharacters + 3));
        for (int index = 0; index < value.Length; index++) {
            if (builder.Length >= MaxEvidenceCharacters) {
                builder.Append("...");
                break;
            }
            char character = value[index];
            if (char.IsHighSurrogate(character) && index + 1 < value.Length && char.IsLowSurrogate(value[index + 1])) {
                builder.Append(character).Append(value[++index]);
                continue;
            }
            if (character is ' ' or '\t' or '\r' or '\n') {
                if (builder.Length > 0 && builder[builder.Length - 1] != ' ') builder.Append(' ');
                continue;
            }
            UnicodeCategory category = CharUnicodeInfo.GetUnicodeCategory(character);
            if (category is UnicodeCategory.Control or UnicodeCategory.Format or UnicodeCategory.Surrogate
                or UnicodeCategory.LineSeparator or UnicodeCategory.ParagraphSeparator) {
                builder.Append("\\u").Append(((int)character).ToString("X4", CultureInfo.InvariantCulture));
            } else {
                builder.Append(character);
            }
        }
        return builder.ToString();
    }
}
