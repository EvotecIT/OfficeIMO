using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal {
    internal static partial class OfficeOpenXmlChartWriter {
        private static OfficeXmlNode CreateSharedBubbleChart(OfficeXmlNode context, OfficeChartData data,
            uint xAxisId, uint yAxisId) {
            OfficeXmlNode chart = context.CreateElement(NsC, "bubbleChart");
            chart.AppendVal(NsC, "varyColors", Text(false));
            for (int seriesIndex = 0; seriesIndex < data.Series.Count; seriesIndex++) {
                chart.Append(CreateSharedBubbleSeries(chart, data, seriesIndex));
            }
            chart.Append(CreateDefaultDataLabels(chart));
            // The schema also allows c:bubble3D here, but Word and PowerPoint refuse files that have it. It belongs on the series.
            chart.AppendVal(NsC, "bubbleScale", Text(100U));
            chart.AppendVal(NsC, "showNegBubbles", Text(false));
            chart.AppendVal(NsC, "sizeRepresents", "area");
            chart.AppendVal(NsC, "axId", Text(xAxisId));
            chart.AppendVal(NsC, "axId", Text(yAxisId));
            return chart;
        }

        /// <summary>
        /// Drops the chart-level <c>c:bubble3D</c> that versions 4.0 and 4.1.0 wrote, so that saving such a file again makes
        /// it open in Office. The value was always off, which is also what a missing element means.
        /// </summary>
        internal static void RemoveRefusedBubbleElements(OfficeOpcEditablePackage package) {
            foreach (string name in package.PartNames.ToArray()) {
                if (package.GetContentType(name) != OfficeOpcContentTypes.Chart) continue;
                try {
                    // Most charts have no such element, and reading them as XML would cost more than this look.
                    if (package.GetParsedXml(name) == null && !MayHaveBubbleChart(package, name)) continue;
                    OfficeXmlTree tree = package.GetXml(name);
                    foreach (OfficeXmlNode chart in new OfficeXmlNode(tree, tree.Root).Child(NsC, "chart").Child(NsC, "plotArea").Children(NsC, "bubbleChart")) {
                        OfficeXmlNode refused = chart.Child(NsC, "bubble3D");
                        if (refused.Exists && refused.Attribute("val") is "0" or "false") refused.Remove();
                    }
                } catch (Exception exception) when (exception is InvalidDataException or IOException or System.Xml.XmlException) {
                    // A damaged or oversized chart is reported where the chart itself is read.
                }
            }
        }

        /// <summary>Searches the stored chart piece by piece, so that an oversized one is never held in memory.</summary>
        private static bool MayHaveBubbleChart(OfficeOpcEditablePackage package, string name) {
            ReadOnlySpan<byte> sought = "bubbleChart>"u8;
            byte[] buffer = new byte[16 * 1024];
            using Stream content = package.OpenPartContentStream(name, CancellationToken.None);
            int kept = 0, read;
            bool first = true;
            while ((read = content.Read(buffer, kept, buffer.Length - kept)) > 0) {
                int length = kept + read;
                if (first && length > 1) {
                    // A search for these bytes finds nothing in UTF-16, so such a chart is read as XML.
                    if (buffer[0] is 0 or 0xFE or 0xFF || buffer[1] == 0) return true;
                    first = false;
                }
                if (buffer.AsSpan(0, length).IndexOf(sought) >= 0) return true;
                kept = Math.Min(sought.Length - 1, length);
                Buffer.BlockCopy(buffer, length - kept, buffer, 0, kept);
            }
            return false;
        }

        private static OfficeXmlNode CreateSharedBubbleSeries(OfficeXmlNode context, OfficeChartData data,
            int seriesIndex) {
            OfficeSeries series = data.Series[seriesIndex];
            IReadOnlyList<double> xValues = series.XValues ?? ParseScatterCategories(data.Categories);
            int firstColumn = seriesIndex * 3 + 1;
            int lastRow = series.Values.Count + 1;
            string xColumn = ColumnLetter(firstColumn);
            string yColumn = ColumnLetter(firstColumn + 1);
            string sizeColumn = ColumnLetter(firstColumn + 2);
            OfficeXmlNode seriesElement = context.CreateElement(NsC, "ser");
            seriesElement.AppendVal(NsC, "idx", Text((uint)seriesIndex));
            seriesElement.AppendVal(NsC, "order", Text((uint)seriesIndex));
            AppendStringReference(seriesElement.AppendNew(NsC, "tx"),
                $"Sheet1!${yColumn}$1", new[] { series.Name });
            AppendNumberReference(seriesElement.AppendNew(NsC, "xVal"),
                $"Sheet1!${xColumn}$2:${xColumn}${lastRow}", xValues);
            AppendNumberReference(seriesElement.AppendNew(NsC, "yVal"),
                $"Sheet1!${yColumn}$2:${yColumn}${lastRow}", series.Values);
            AppendNumberReference(seriesElement.AppendNew(NsC, "bubbleSize"),
                $"Sheet1!${sizeColumn}$2:${sizeColumn}${lastRow}", series.BubbleSizes!);
            seriesElement.AppendVal(NsC, "bubble3D", Text(false));
            return seriesElement;
        }
    }
}
