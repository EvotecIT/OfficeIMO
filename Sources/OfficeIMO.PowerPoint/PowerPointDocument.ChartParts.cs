using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        internal const string AuthoredChartRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "chart";
        private const string AuthoredChartContentType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
        private const string ChartStyleContentType = "application/vnd.ms-office.chartstyle+xml";
        private const string ChartColorStyleContentType = "application/vnd.ms-office.chartcolorstyle+xml";
        private const string ChartColorStyleRelationship = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";

        internal PowerPointChartPart? TryAddPackageChartStorage(PowerPointPartRef owner, byte[] workbook,
            out string chartRelationship, out string workbookRelationship, Func<string, byte[]>? extendedMarkup) {
            chartRelationship = string.Empty;
            workbookRelationship = string.Empty;
            if (EditablePackage is not { } package) return null;

            // The PowerPoint chart template starts with the requested stem chart1 and then appends the chart number.
            bool extended = extendedMarkup != null;
            string contentType = extended ? OfficeOpenXmlChartExWriter.ContentType : AuthoredChartContentType;
            string chart = NextPartName(package, contentType, extended ? "/ppt/charts/chartEx" : "/ppt/charts/chart1", ".xml");
            string workbookId = OfficeOpcEditablePackage.RandomRelationshipId();
            string style = UniquePartName(package, ChartStyleContentType, "/ppt/charts/style1.xml");
            string colors = UniquePartName(package, ChartColorStyleContentType, "/ppt/charts/colors1.xml");
            string data = UniquePartName(package, OfficeOpenXmlChartWriter.SharedWorkbookContentType, "/ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx");
            if (extendedMarkup != null) package.CreateBinaryPart(chart, contentType, extendedMarkup(workbookId));
            else package.CreateXmlPart(chart, contentType, OfficeXmlNamespaces.Chart, "chartSpace");
            package.CreateBinaryPart(style, ChartStyleContentType, PowerPointUtils.DefaultChartStyle);
            package.CreateBinaryPart(colors, ChartColorStyleContentType, PowerPointUtils.DefaultChartColorStyle);

            package.AddDefaultContentType("xlsx", OfficeOpenXmlChartWriter.SharedWorkbookContentType);
            package.CreateBinaryPart(data, null, workbook);
            if (package.GetContentType(data) != OfficeOpenXmlChartWriter.SharedWorkbookContentType) {
                package.SetOverride(data, OfficeOpenXmlChartWriter.SharedWorkbookContentType);
            }

            package.AddRelationship(chart, PowerPointChartPart.ChartStyleRelationshipType, style, id: OfficeOpcEditablePackage.RandomRelationshipId());
            package.AddRelationship(chart, ChartColorStyleRelationship, colors, id: OfficeOpcEditablePackage.RandomRelationshipId());
            workbookRelationship = package.AddRelationship(chart, PowerPointChartPart.PackageRelationshipType, data, id: workbookId);
            chartRelationship = package.AddRelationship(owner.Name, extended ? OfficeOpenXmlChartExWriter.RelationshipType : AuthoredChartRelationship, chart, id: OfficeOpcEditablePackage.RandomRelationshipId());
            _rootedAuthoringTargets = true;
            InvalidatePackageRelationships();
            MarkPackageEdited();
            return new PowerPointChartPart(PowerPointPartRef.Package(this, chart), owner);
        }
    }
}
