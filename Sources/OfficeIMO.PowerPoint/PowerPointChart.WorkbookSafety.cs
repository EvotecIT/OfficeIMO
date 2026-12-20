using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        internal bool HasExclusiveChartWorkbook(string chart, string? workbook) {
            int chartOwners = 0, workbookOwners = 0;
            return ReadablePackage is { } package && TryVisitPackageGraph(package, default, edge => {
                if (string.Equals(edge.Part, chart, StringComparison.OrdinalIgnoreCase)) chartOwners++;
                if (string.Equals(edge.Part, workbook, StringComparison.OrdinalIgnoreCase)) workbookOwners++;
            }) && chartOwners == 1 && (workbook == null || workbookOwners == 1);
        }

        private const string ChartWorkbookContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

        /// <summary>
        /// Whether a package embedded in a chart is the chart's own data workbook, referenced from the chart's
        /// <c>c:externalData</c>, and simple enough for OfficeIMO to rewrite without changing its meaning.
        /// </summary>
        internal static bool IsSafeChartWorkbookPart(IOfficeChartPart chartPart, IOfficeChartEmbeddedPackage package) {
            ArgumentNullException.ThrowIfNull(chartPart);
            ArgumentNullException.ThrowIfNull(package);
            return IsSafeChartWorkbookPart(chartPart.ChartSpace, package.RelationshipId, package.ContentType, package.OpenRead);
        }

        private static bool IsSafeChartWorkbookPart(OfficeXmlNode chartSpace, string relationshipId, string? contentType, Func<Stream> openRead) {
            if (!string.Equals(contentType, ChartWorkbookContentType, StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            bool isReferenced = !chartSpace.IsNone
                && (chartSpace.Is(PowerPointChart.Cx, "chartSpace")
                    ? chartSpace.Child(PowerPointChart.Cx, "chartData").Child(PowerPointChart.Cx, "externalData")
                        .Attribute(OfficeXmlNamespaces.Relationships, "id") == relationshipId
                    : ReportDescendants(chartSpace, OfficeXmlNamespaces.Chart, "externalData")
                    .Any(externalData => string.Equals(
                        externalData.Attribute(OfficeXmlNamespaces.Relationships, "id"), relationshipId, StringComparison.Ordinal)));
            if (!isReferenced) {
                return false;
            }

            try {
                using Stream stream = openRead();
                byte[] workbookBytes = OfficeOpenXmlChartWorkbookSecurity.ReadAndValidate(stream);
                return PowerPointChartWorkbookEditor.IsSafelyEditable(workbookBytes);
            } catch (Exception exception) when (IsUnreadableChartWorkbook(exception)) {
                return false;
            }
        }

        // The failures that mean the workbook can't be read as a package.
        private static bool IsUnreadableChartWorkbook(Exception exception) {
            if (exception is InvalidDataException or IOException) return true;
            for (Type? type = exception.GetType(); type != null; type = type.BaseType) {
                if (type.FullName == "System.IO.FileFormatException") return true;
            }
            return false;
        }
    }
}
