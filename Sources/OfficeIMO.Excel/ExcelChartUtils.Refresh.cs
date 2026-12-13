using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    internal static partial class ExcelChartUtils {
        /// <summary>Copies calculated cell values into the numbers a chart stores for viewers that don't read the worksheet.</summary>
        internal static void RefreshNumberCaches(ExcelPartRef chartPart, ExcelSheet contextSheet) {
            var pointBudget = new ChartDataPointBudget();
            foreach (OfficeXmlNode reference in chartPart.Root.Descendants(C, "numRef")) {
                OfficeXmlNode cache = reference.Child(C, "numCache");
                if (cache.IsNone || !TryReadReferencedPlotValues(contextSheet, reference.ChildText(C, "f"), pointBudget, out IReadOnlyList<double>? values)) continue;
                // A range that was resized without its cache, or hidden cells left out of it, keep their points as they are.
                if (cache.Child(C, "ptCount").UInt32Val() != (uint)values!.Count) continue;
                foreach (OfficeXmlNode point in cache.Children(C, "pt")) {
                    if (point.UInt32Attribute("idx") is not { } index || index >= (uint)values.Count || double.IsNaN(values[(int)index])) continue;
                    string text = InvariantNumberText.Get(values[(int)index]);
                    OfficeXmlNode value = point.Child(C, "v");
                    if (value.Exists && value.InnerText != text) value.SetInnerText(text);
                }
            }
        }
    }
}
