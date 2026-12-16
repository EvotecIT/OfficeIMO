using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordChart {
        /// <summary>The pie, 3-D pie or doughnut group of the chart, or none.</summary>
        private OfficeXmlNode PieFamily {
            get {
                OfficeXmlNode plot = PlotAreaOf(CurrentChart);
                if (plot.IsNone) return default;
                OfficeXmlNode family = plot.Child(NsC, "pieChart");
                if (family.IsNone) family = plot.Child(NsC, "pie3DChart");
                if (family.IsNone) family = plot.Child(NsC, "doughnutChart");
                return family;
            }
        }
    }
}
