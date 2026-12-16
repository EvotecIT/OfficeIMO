using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointUtils {
        internal static byte[] BuildChartWorkbook(PowerPointChartData data) =>
            OfficeOpenXmlChartWriter.BuildWorkbook(
                ToSharedChartData(data),
                OfficeChartType.ColumnClustered);

        internal static byte[] BuildChartWorkbook(PowerPointScatterChartData data) =>
            OfficeOpenXmlChartWriter.BuildWorkbook(
                ToSharedChartData(data),
                OfficeChartType.Scatter);

        internal static OfficeChartData ToSharedChartData(PowerPointChartData data) =>
            new(data.Categories, data.Series.Select(series => new OfficeSeries(series.Name, series.Values)));

        internal static OfficeChartData ToSharedChartData(PowerPointScatterChartData data) =>
            new(data.Series[0].XValues.Select(value => OfficeIMO.Core.Internal.OfficeRoundTripText.Format(value, CultureInfo.InvariantCulture)),
                data.Series.Select(series => new OfficeSeries(series.Name, series.YValues) { XValues = series.XValues }));
    }
}