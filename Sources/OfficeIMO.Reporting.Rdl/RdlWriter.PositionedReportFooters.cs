using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private (IReadOnlyList<XElement> Elements, double Bottom) WriteReportFooters(IEnumerable<ReportItem> footers,
        PositionedBinding binding, double width, double top, bool usesLastRecord, double bodyCapacity) {
        var elements = new List<XElement>();
        var region = new List<ReportPositionedBandItem>();
        foreach (var item in footers) {
            _token.ThrowIfCancellationRequested();
            var band = RequireBand(item, usesLastRecord ? PositionedScope.ReportLastRecord : PositionedScope.Report,
                mapsReportFooter: true);
            double height = BandHeight(band);
            if (band.PageBreakBefore != ReportPageBreak.None && height > bodyCapacity + .001) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_FOOTER_PLACEMENT", "Report footer",
                    "The Crystal report footer exceeds the usable RDL page body height.");
            }
            if (usesLastRecord) {
                if (band.PageBreakBefore != ReportPageBreak.None) FlushRegion();
                region.Add(band);
            } else {
                elements.Add(WriteReportFooter(band, binding, width, top));
                top += height;
            }
        }
        FlushRegion();
        return (elements, top);

        void FlushRegion() {
            if (region.Count == 0) return;
            var (element, height) = WriteLastRecordReportFooters(region, binding, width, top);
            elements.Add(element);
            top += height;
            region.Clear();
        }
    }

    private XElement WriteReportFooter(ReportPositionedBandItem band, PositionedBinding binding, double width, double top) {
        const PositionedScope scope = PositionedScope.Report;
        string name = AnonymousName("ReportFooter");
        var items = WriteBandItems(band, 0, width, binding, scope);
        var visibility = band.HasSectionSuppression ? WriteSectionVisibility(band, binding, scope, name) : null;
        return new XElement(_ns + "Rectangle", new XAttribute("Name", name), new XElement(_ns + "KeepTogether", true),
            WriteReportFooterPageBreak(band, visibility), visibility,
            WriteOptionalReportItems(items), WriteBandBackground(band, binding, scope),
            WriteRectangle(new ReportRectangle(0, top, width, BandHeight(band)), name));
    }

    private (XElement Element, double Height) WriteLastRecordReportFooters(IReadOnlyList<ReportPositionedBandItem> footers,
        PositionedBinding binding, double width, double top) {
        const PositionedScope scope = PositionedScope.ReportLastRecord;
        const string location = "Report footer";
        if (binding.GroupName is not null) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_FOOTER_SCOPE", location,
                "The last record in a grouped Crystal report has no qualified RDL translation.");
        }

        string name = AnonymousName("CrystalReportFooters");
        var footerBinding = binding with { FooterRegion = name };
        var rows = new List<XElement>();
        var members = new List<XElement>();
        XElement? pageBreak = null;
        double height = 0;
        foreach (var band in footers) {
            _token.ThrowIfCancellationRequested();
            if (band.LastRecordDataset != binding.Dataset.Name) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_FOOTER_SCOPE", location,
                    "The report footer does not share the data region's selected records.");
            }
            string bandName = AnonymousName("ReportFooter");
            double bandHeight = BandHeight(band);
            var visibility = band.HasSectionSuppression ? WriteSectionVisibility(band, footerBinding, scope, bandName) : null;
            if (members.Count == 0) pageBreak = WriteReportFooterPageBreak(band, visibility);
            members.Add(new XElement(_ns + "TablixMember", visibility));
            rows.Add(WritePositionedRow(band, bandName, bandHeight, WriteBandItems(band, 0, width, footerBinding, scope), footerBinding, scope));
            height += bandHeight;
        }

        // A sort on the detail member does not order an aggregate evaluated at region scope.
        // These static rows share the filtered dataset and sort at the scope of Last, even with no selected rows.
        var columns = new XElement(_ns + "TablixColumns", new XElement(_ns + "TablixColumn", Size("Width", width, name, positive: true)));
        return (new XElement(_ns + "Tablix", new XAttribute("Name", name),
            new XElement(_ns + "TablixBody", columns, new XElement(_ns + "TablixRows", rows)),
            Hierarchy("TablixColumnHierarchy", new[] { new XElement(_ns + "TablixMember") }),
            Hierarchy("TablixRowHierarchy", members), WritePositionedSorts(binding), pageBreak,
            new XElement(_ns + "DataSetName", binding.Dataset.Name), Size("Top", top, name),
            Size("Width", width, name, positive: true), Size("Height", height, name, positive: true)), height);
    }

    private XElement? WriteReportFooterPageBreak(ReportPositionedBandItem band, XElement? visibility) =>
        band.PageBreakBefore == ReportPageBreak.BeforeBand
            ? new XElement(_ns + "PageBreak", new XElement(_ns + "BreakLocation", "Start"),
                visibility?.Element(_ns + "Hidden") is { } hidden ? new XElement(_ns + "Disabled", hidden.Value) : null)
            : null;

    private string PositionedReportFooterField(PositionedBinding binding, string field) =>
        $"Last({FieldValue(binding, field)}, {VbString(binding.FooterRegion!)})";
}
