using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public sealed partial class ExcelChart {
    /// <summary>Native pie rotation and doughnut hole geometry, with native defaults when unspecified.</summary>
    public OfficeChartRadialLayout RadialLayout => OfficeOpenXmlChartRadialLayout.Read(ChartSpaceNode().Child(C, "chart"));

    /// <summary>How far the first slice is turned clockwise from the top, which a three-dimensional pie keeps in its view.</summary>
    internal int SliceAngle {
        get {
            OfficeXmlNode chart = ChartNode();
            return chart.Child(C, "plotArea").Child(C, "pie3DChart").Exists
                ? chart.Child(C, "view3D").Child(C, "rotY").UShortVal() ?? 0 : RadialLayout.FirstSliceAngleDegrees;
        }
        set {
            OfficeXmlNode chart = ChartNode(), plot = chart.Child(C, "plotArea");
            if (plot.Child(C, "pie3DChart").IsNone) {
                SetRadialLayout(new OfficeChartRadialLayout(value, RadialLayout.DoughnutHolePercent));
                return;
            }
            if (value == SliceAngle) return;
            OfficeXmlNode view = chart.Child(C, "view3D");
            if (view.Child(C, "rotY").Exists) {
                view.Child(C, "rotY").SetVal(value.ToString(System.Globalization.CultureInfo.InvariantCulture));
                Save();
                return;
            }
            if (view.Exists) view.Remove();
            view = chart.New(C, "view3D");
            view.Append(view.NewVal(C, "rotX", "30"));
            view.Append(view.NewVal(C, "rotY", value.ToString(System.Globalization.CultureInfo.InvariantCulture)));
            view.Append(view.NewVal(C, "rAngAx", false));
            chart.InsertBefore(view, plot);
            Save();
        }
    }

    /// <summary>Sets geometry for an existing native two-dimensional pie or doughnut chart.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal ExcelChart SetRadialLayout(OfficeChartRadialLayout layout) {
        OfficeOpenXmlChartRadialLayout.Apply(ChartSpaceNode().Child(C, "chart"), layout);
        Save();
        return this;
    }
}
