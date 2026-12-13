namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        internal static bool HasReportTextBoxTemplate(AccessDesignerNode report) =>
            report is { NativeKind: 151, ExtendedCompact: false, RecordSource: not null } &&
            report.Children.FirstOrDefault()?.NativeKind == 109;

        internal static byte[] SetPageSettings(AccessDesigner host, byte[] blob, AccessDesignerNode definition, AccessReportPageSettings settings,
            int limit, CancellationToken cancellation) {
            // Validate both printer modes on the complete tree. The Unicode mode can live in
            // BlobDelta, whose payload offsets must never be used to write the base stream.
            var saved = AccessNativeReportSettings.Read(definition);
            var report = ReadReport(blob, limit, cancellation);
            if (settings.WidthTwips != saved.WidthTwips || settings.HeightTwips != saved.HeightTwips)
                throw new NotSupportedException("Retain the saved paper size and orientation when editing margins or columns.");
            if (HasReportTextBoxTemplate(report))
                host.PrepareReport(cancellationToken: cancellation).MeasurePage(settings);
            else ValidatePrintLayout(report, settings);
            var result = (byte[])blob.Clone();
            AccessNativeReportSettings.Write(result, report, settings);
            return result;
        }

        internal static byte[] EditBoundReportModes(AccessDesigner host, byte[] blob, Func<byte[], byte[]?, AccessDesignerNode, byte[]> edit,
            int limit, CancellationToken cancellation) {
            // Validate the local source and retained control identities separately
            // from the print bounds. A bound report may carry class event bindings.
            var report = ReadReport(blob, limit, cancellation);
            var plan = HasReportTextBoxTemplate(report) ? host.PrepareReport(cancellationToken: cancellation) : null;
            if (plan == null) ReadDesktopLayout(host);
            var result = edit(blob, null, report);
            var updated = ReadReport(result, limit, cancellation);
            var settings = AccessNativeReportSettings.Read(updated);
            if (plan != null) plan.MeasurePage(settings);
            else ValidatePrintLayout(updated, settings);
            return result;
        }

        internal static void CheckSavedPrintLayout(byte[] blob, int limit, CancellationToken cancellation) {
            var report = ReadReport(blob, limit, cancellation);
            // The bound Jet layout has a complete ANSI mode in the base stream.
            // Check even single-column layouts after resizing or changing orientation.
            if ((report.ExtendedCompact && report.RecordSource != null) || AccessNativeReportSettings.HasGrid(report))
                ValidatePrintLayout(report, AccessNativeReportSettings.Read(report));
        }

        private static AccessDesignerNode ReadReport(byte[] blob, int limit, CancellationToken cancellation) =>
            Read(blob, limit, cancellation) is { NativeKind: 151 } report
                ? report : throw new NotSupportedException("Expected a decoded native report.");

        private static void ValidatePrintLayout(AccessDesignerNode report, AccessReportPageSettings settings) {
            // Access desktop stores an unnamed label template before page header,
            // Detail and page footer. Do not infer the size of grouped or nested sections.
            var nodes = report.Children;
            if (nodes.Count != 4 || nodes[0].NativeKind != 100 || nodes[0].Name != null ||
                nodes[0].Children.Count != 0 || nodes[1].NativeKind != 155 ||
                nodes[2].NativeKind != 152 || nodes[3].NativeKind != 156)
                throw new NotSupportedException("Use an ungrouped desktop report with a label template and paired page sections.");
            int width = Coordinate(report, 99, 150);
            int printable = settings.WidthTwips - settings.LeftMarginTwips - settings.RightMarginTwips;
            if (width <= 0 || width > printable)
                throw new ArgumentException("The saved report must fit between the side margins.", nameof(settings));
            int capacity = settings.HeightTwips - settings.TopMarginTwips - settings.BottomMarginTwips;
            foreach (var section in nodes.Skip(1)) {
                int height = Coordinate(section, 96, 44);
                if (height <= 0) throw new NotSupportedException("Expected a positive explicit section height.");
                if (section.NativeKind != 152) capacity -= height;
                foreach (var control in section.Children) {
                    if (control.NativeKind != 100 || control.Children.Count != 0 || string.IsNullOrEmpty(control.Name))
                        throw new NotSupportedException("Expected named static labels with explicit geometry.");
                    AccessDesign.ValidateBounds(width, height, Coordinate(control, 96, 54), Coordinate(control, 97, 141),
                        Coordinate(control, 98, 150), Coordinate(control, 99, 44));
                }
            }
            if (settings.Columns != null) settings.Columns.Measure(nodes[2], width, settings, capacity);
            else if (nodes[2].HeightTwips > capacity)
                throw new ArgumentException("Detail must fit between the page header and footer.", nameof(settings));
        }
    }
}
