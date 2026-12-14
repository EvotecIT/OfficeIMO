using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Tests {
    /// <summary>Native measurements and a fixed clock, so expectations match the stored records exactly.</summary>
    internal static class AccessTestLayout {
        internal static OfficeLength Twips(int value) => OfficeLength.Emus(value * 635L);

        internal static int Twips(OfficeLength value) => checked((int)Math.Round(value.ToPoints() * 20));

        internal static int? Twips(OfficeLength? value) => value is OfficeLength length ? Twips(length) : null;

        internal static AccessBounds Bounds(int left, int top, int width, int height) =>
            new(Twips(left), Twips(top), Twips(width), Twips(height));

        internal static AccessReportPageSettings ReadPageSettings(this AccessDesigner report, int width, int height) =>
            report.ReadPageSettings(new OfficePageSize(Twips(width), Twips(height)));

        internal static OfficeDrawing CreateFormPreview(this AccessDesigner form, IReadOnlyDictionary<string, object?> row, CultureInfo culture,
            DateTime asOf, OfficeFontInfo? font = null, IReadOnlyList<AccessComboBoxLookup>? lookups = null,
            AccessPreviewMode mode = AccessPreviewMode.RequireEventFree, CancellationToken cancellationToken = default) =>
            form.CreateFormPreview(new[] { row }, culture, asOf, 0, font, lookups, mode, cancellationToken);

        internal static OfficeDrawing CreateFormPreview(this AccessDesigner form, IReadOnlyList<IReadOnlyDictionary<string, object?>> rows, CultureInfo culture,
            DateTime asOf, int currentRecordIndex = 0, OfficeFontInfo? font = null, IReadOnlyList<AccessComboBoxLookup>? lookups = null,
            AccessPreviewMode mode = AccessPreviewMode.RequireEventFree, CancellationToken cancellationToken = default) =>
            form.CreateFormPreview(rows, new AccessPreviewOptions {
                Culture = culture, AsOf = asOf, CurrentRecordIndex = currentRecordIndex, Font = font, Lookups = lookups, Mode = mode
            }, cancellationToken);

        internal static IEnumerable<AccessReportSection> Evaluate(this AccessReportPlan plan, IEnumerable<IReadOnlyDictionary<string, object?>> rows,
            CultureInfo culture, DateTime asOf, CancellationToken cancellationToken = default) =>
            plan.Read(rows, new AccessExpressionContext(culture, asOf), cancellationToken);

        internal static IEnumerable<AccessReportPage> Paginate(this AccessReportPlan plan, IEnumerable<IReadOnlyDictionary<string, object?>> rows,
            CultureInfo culture, DateTime asOf, AccessReportPageSettings settings, CancellationToken cancellationToken = default) =>
            plan.Paginate(rows, settings, new AccessExpressionContext(culture, asOf), cancellationToken);
    }
}
