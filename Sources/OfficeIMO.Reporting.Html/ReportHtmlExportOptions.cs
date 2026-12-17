namespace OfficeIMO.Reporting.Html;

/// <summary>Controls HTML export of a report.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReportHtmlExportOptions : OfficeOutputOptions {
    /// <summary>Whether the HTML keeps the printed pages or reflows for the screen. Defaults to <see cref="ReportHtmlLayout.Pages"/>.</summary>
    public ReportHtmlLayout Layout { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public ReportHtmlExportOptions Clone() => (ReportHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ReportHtmlExportOptions { Layout = Layout };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (!Enum.IsDefined(typeof(ReportHtmlLayout), Layout)) throw new ArgumentOutOfRangeException(nameof(Layout));
    }

    internal static ReportHtmlExportOptions CreateEffective(ReportHtmlExportOptions? options) {
        var effective = options?.Clone() ?? new ReportHtmlExportOptions();
        effective.Validate();
        return effective;
    }
}
