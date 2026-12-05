using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private (XElement Element, double Height) WriteLastRecordReportFooters(IEnumerable<ReportItem> footers,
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
        double height = 0;
        foreach (var item in footers) {
            _token.ThrowIfCancellationRequested();
            var band = RequireBand(item, scope);
            if (band.LastRecordDataset != binding.Dataset.Name) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_FOOTER_SCOPE", location,
                    "The report footer does not share the data region's selected records.");
            }
            string bandName = AnonymousName("ReportFooter");
            double bandHeight = BandHeight(band);
            members.Add(new XElement(_ns + "TablixMember", band.HasSectionSuppression
                ? WriteSectionVisibility(band, footerBinding, scope, bandName) : null));
            rows.Add(WritePositionedRow(band, bandName, bandHeight, WriteBandItems(band, 0, width, footerBinding, scope), scope));
            height += bandHeight;
        }

        // A sort on the detail member does not order an aggregate evaluated at region scope.
        // These static rows share the filtered dataset and sort at the scope of Last, even with no selected rows.
        var columns = new XElement(_ns + "TablixColumns", new XElement(_ns + "TablixColumn", Size("Width", width, name, positive: true)));
        return (new XElement(_ns + "Tablix", new XAttribute("Name", name),
            new XElement(_ns + "TablixBody", columns, new XElement(_ns + "TablixRows", rows)),
            Hierarchy("TablixColumnHierarchy", new[] { new XElement(_ns + "TablixMember") }),
            Hierarchy("TablixRowHierarchy", members), WritePositionedSorts(binding),
            new XElement(_ns + "DataSetName", binding.Dataset.Name), Size("Top", top, name),
            Size("Width", width, name, positive: true), Size("Height", height, name, positive: true)), height);
    }

    private string PositionedReportFooterField(PositionedBinding binding, string field) =>
        $"Last({FieldValue(binding, field)}, {VbString(binding.FooterRegion!)})";
}
