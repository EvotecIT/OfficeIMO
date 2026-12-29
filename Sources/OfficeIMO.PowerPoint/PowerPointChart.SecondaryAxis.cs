using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

public partial class PowerPointChart {
    /// <summary>Sets independent bounds, tick spacing and appearance, and number format on the existing secondary value axis.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal PowerPointChart SetSecondaryValueAxis(OfficeChartValueAxisLayout layout) {
        OfficeXmlNode chart = ChartSpaceNode.Child(OfficeXmlNamespaces.Chart, "chart");
        OfficeOpenXmlChartSecondaryAxis.Apply(chart, layout);
        if (layout.IsTitleSpecified) OfficeOpenXmlChartThemeWriter.ApplyAxisTitle(OfficeOpenXmlChartSecondaryAxis.Resolve(chart.Child(OfficeXmlNamespaces.Chart, "plotArea")).Child(OfficeXmlNamespaces.Chart, "title"));
        MarkChartEdited();
        return this;
    }
}
