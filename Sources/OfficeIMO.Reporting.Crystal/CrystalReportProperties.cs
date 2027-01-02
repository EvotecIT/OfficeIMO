using OfficeIMO.Core.Internal;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Document properties stored in the report. Missing properties are null.</summary>
public sealed class CrystalReportProperties {
    internal CrystalReportProperties(IReadOnlyList<OfficeOlePropertySection> sections) {
        const string path = OfficeOlePropertySetWriter.SummaryInformationStreamName;
        var matches = sections.Where(section => section.FormatId == OfficeOlePropertySetWriter.SummaryInformationFormatId).ToArray();
        if (matches.Length != 1)
            throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", path, "The report needs exactly one summary information section.");
        var summary = matches[0];
        HasUnknownValues = sections.Count != 1 || summary.Dictionary.Count != 0;
        foreach (var pair in summary.Properties) {
            switch (pair.Key, pair.Value.Value) {
                case (1, short or int): break; // Code page used by the property reader.
                case (2, string title): Title = title; break;
                case (3, string subject): Subject = subject; break;
                case (4, string author): Author = author; break;
                case (5, string keywords): Keywords = keywords; break;
                case (6, string comments): Comments = comments; break;
                case (12, DateTime created): Created = created; break;
                case (13, DateTime modified): Modified = modified; break;
                default: HasUnknownValues = true; break;
            }
        }
        Count = summary.Properties.Count;
    }

    /// <summary>The document title, which may differ from the report name.</summary>
    public string? Title { get; }

    /// <summary>Subject from the report summary.</summary>
    public string? Subject { get; }

    /// <summary>Author as recorded by the producer.</summary>
    public string? Author { get; }

    /// <summary>Keywords with the original delimiters.</summary>
    public string? Keywords { get; }

    /// <summary>Comments from the report summary.</summary>
    public string? Comments { get; }

    /// <summary>Creation time in UTC, when stored.</summary>
    public DateTime? Created { get; }

    /// <summary>Last modification time in UTC, when stored.</summary>
    public DateTime? Modified { get; }

    internal bool HasUnknownValues { get; }
    internal int Count { get; }
    internal long Characters => (long)(Title?.Length ?? 0) + (Subject?.Length ?? 0) + (Author?.Length ?? 0)
        + (Keywords?.Length ?? 0) + (Comments?.Length ?? 0);
}
