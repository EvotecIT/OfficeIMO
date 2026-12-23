using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Reporting.Pdf;

/// <summary>Controls page image export of a report.</summary>
/// <remarks>
/// The default is one PNG per page at 96 DPI. Set <see cref="OfficeImageExportOptions.Scale"/> to 2 for 192 DPI, and
/// <see cref="OfficeImageExportOptions.PageSelector"/> to export only some pages.
/// </remarks>
public sealed class ReportImageExportOptions : OfficeImageExportOptions {
    /// <summary>Creates an independent copy of these settings.</summary>
    public new ReportImageExportOptions Clone() => (ReportImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopyImageExportOptionsTo(new ReportImageExportOptions());

    /// <inheritdoc />
    internal override bool FormatsCultureValues => true;

    internal static ReportImageExportOptions CreateEffective(ReportImageExportOptions? options) {
        var effective = options?.Clone() ?? new ReportImageExportOptions();
        effective.Validate();
        return effective;
    }

    internal PdfImageExportOptions ToPdfOptions() {
        var target = CopyImageExportOptionsTo(new PdfImageExportOptions());
        target.Culture = null;
        return target;
    }
}
