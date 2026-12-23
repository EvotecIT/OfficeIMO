using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Internal;

namespace OfficeIMO.Project;

public sealed partial class ProjectView {
    private readonly OfficeRenderingProfile? _typography;
    private readonly CultureInfo? _culture;
    private OfficeRasterCanvas? _measurement;

    private ProjectView(ProjectView source, OfficeRenderingProfile? typography, CultureInfo? culture) {
        Title = source.Title; ModelRevision = source.ModelRevision; Layout = source.Layout; Kind = source.Kind;
        Columns = source.Columns; Rows = source.Rows; Buckets = source.Buckets; Links = source.Links; Report = source.Report;
        _typography = typography;
        _culture = culture;
    }

    /// <summary>The same captured report, whose rendered dates and numbers follow the culture of one export.</summary>
    internal ProjectView WithCulture(CultureInfo? culture) => culture == null ? this : new ProjectView(this, _typography, culture);

    /// <summary>The culture of the export this report is written for; null writes invariant text.</summary>
    internal CultureInfo? Culture => _culture;

    /// <summary>A date and time as <c>yyyy-MM-dd HH:mm</c>, or in the short patterns of the culture.</summary>
    internal static string DateTimeText(DateTime? value, CultureInfo? culture) =>
        value.HasValue ? OfficeDateText.Format(value.Value, culture, "yyyy-MM-dd HH:mm", "g") : "";

    /// <summary>A date in the invariant format, or in the short date pattern of the export's culture.</summary>
    internal string DateText(DateTime value, string invariantFormat) => OfficeDateText.Format(value, _culture, invariantFormat, "d");

    /// <summary>Work hours with up to two decimals.</summary>
    internal string HoursText(decimal value) => value.ToString("0.##", _culture ?? CultureInfo.InvariantCulture);

    /// <summary>Measures and renders with the supplied profile or the managed default. The original view remains immutable and can be rendered concurrently.</summary>
    public IReadOnlyList<ProjectViewPage> Render(OfficeRenderingProfile? typography = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return new ProjectView(this, typography ?? OfficeRenderingProfile.Managed, _culture).RenderPages(cancellationToken);
    }

    private double MeasureWidth(string? value, double size, bool bold = false) {
        // The canvas owns the same font resolution and shaping path used by PNG rendering.
        _measurement ??= new OfficeRasterCanvas(new OfficeRasterImage(1, 1), font: null, fonts: _typography?.Fonts,
            textShapingProvider: _typography?.TextShapingProvider ?? OfficeManagedTextShapingProvider.Instance,
            textShapingLanguage: _typography?.TextShapingLanguage);
        return _measurement.MeasureText(value, size, "Arial", bold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular);
    }
}
