using System.Collections.ObjectModel;
using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    public sealed partial class AccessDesigner {
        internal bool HasUnboundReportLayout() {
            try {
                AccessDesignReader.ReadUnboundReport(this);
                ReadLabelStyle(Definition!);
                return true;
            } catch (Exception ex) when (ex is NotSupportedException or ArgumentException or FormatException or InvalidOperationException) {
                return false;
            }
        }

        internal static (OfficeFontInfo? Font, OfficeColor? Color) ReadLabelStyle(AccessDesignerNode root) {
            OfficeFontInfo? font = null;
            OfficeColor? color = null;
            if (root.Children.FirstOrDefault()?.NativeKind == 100) {
                var defaults = root.Children[0].Properties;
                object? Property(int code) => defaults.SingleOrDefault(p => p.NativeCode == code)?.Value;
                if (Property(34) is not string family || string.IsNullOrWhiteSpace(family) ||
                    family.Length > 64 || family.Any(c => !char.IsLetterOrDigit(c) && c is not (' ' or '-')) ||
                    Property(35) is not short size || size is < 1 or > 127 ||
                    Property(204) is not int rgb || rgb is < 0 or > 0xffffff)
                    throw new NotSupportedException("Expected a desktop label font and an explicit RGB color.");
                font = new OfficeFontInfo(family, size);
                color = OfficeColor.FromRgb((byte)(rgb & 255), (byte)((rgb >> 8) & 255), (byte)(rgb >> 16));
            }
            return (font, color);
        }

        /// <summary>Places one unbound Detail section and optional static page content on a sheet.</summary>
        /// <remarks>Null settings use the paper size and margins stored in the report. No printer or database records are consulted and no events run.</remarks>
        public AccessReportPage CreateUnboundReportPage(AccessReportPageSettings? settings = null,
            AccessPreviewOptions? options = null, CancellationToken cancellationToken = default) {
            var preview = AccessPreviewOptions.ForReport(options);
            EnsureAttached();
            cancellationToken.ThrowIfCancellationRequested();
            if (!Document.Reports.Contains(this)) throw new InvalidOperationException("Select a report.");
            if (Document.Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Unbound report pages require Jet 4 or ACE 12.");
            var sections = AccessDesignReader.ReadUnboundReport(this, preview.Mode, cancellationToken);
            settings ??= ReadPageSettings();
            var root = Definition!;
            if (settings.Columns != null || root.WidthTwips!.Value > settings.WidthTwips - settings.LeftMarginTwips - settings.RightMarginTwips ||
                sections.Values.Sum(s => (long)s.HeightTwips!.Value) > settings.HeightTwips - settings.TopMarginTwips - settings.BottomMarginTwips)
                throw new ArgumentException("Choose a single printable area that fits every section.", nameof(settings));

            var (font, color) = ReadLabelStyle(root);
            var placements = new List<AccessReportPlacement>();
            int top = settings.TopMarginTwips;
            int remaining = 1000000;
            foreach (var kind in new[] { AccessSection.PageHeader, AccessSection.Detail, AccessSection.PageFooter }) {
                if (!sections.TryGetValue(kind, out var section)) continue;
                var values = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
                foreach (var label in section.Children) {
                    cancellationToken.ThrowIfCancellationRequested();
                    remaining -= label.Caption?.Length ?? 0;
                    if (remaining < 0) throw new InvalidOperationException("The report page exceeds one million text characters.");
                    values.Add(label.Name!, label.Caption);
                }
                var content = new AccessReportSection(kind, section, null, new ReadOnlyDictionary<string, object?>(values));
                int height = section.HeightTwips!.Value;
                if (kind == AccessSection.PageFooter) top = settings.HeightTwips - settings.BottomMarginTwips - height;
                placements.Add(new AccessReportPlacement(content, settings.LeftMarginTwips, top, height));
                top += height;
            }
            return new AccessReportPage(1, settings, preview.Culture, placements, preview.Font ?? font, color);
        }
    }
}
