using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word;

public partial class WordChart {
    /// <summary>The chart part's <c>c:chart</c>, or this instance's chart when the part has none.</summary>
    private OfficeXmlNode CurrentChart {
        get {
            OfficeXmlNode space = ChartSpaceNode;
            OfficeXmlNode chart = space.IsNone ? default : space.Child(NsC, "chart");
            return chart.IsNone ? ChartNode : chart;
        }
    }
}
