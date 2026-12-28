namespace OfficeIMO.Drawing;

internal static partial class OfficeShapePresets {
    private static bool DrawFlowchart(string name, OfficePresetPen p) {
        double w = p.W, h = p.H;
        switch (name) {
            case "flowchartinputoutput" or "flowchartdata":
                return p.Shares((0.2D, 0D), (1D, 0D), (0.8D, 1D), (0D, 1D)).TextShares(0.2D, 0D, 0.8D, 1D);
            case "flowchartpreparation":
                return p.Shares((0.2D, 0D), (0.8D, 0D), (1D, 0.5D), (0.8D, 1D), (0.2D, 1D), (0D, 0.5D)).TextShares(0.2D, 0D, 0.8D, 1D);
            case "flowchartmanualinput":
                return p.Shares((0D, 0.2D), (1D, 0D), (1D, 1D), (0D, 1D)).TextShares(0D, 0.2D, 1D, 1D);
            case "flowchartmanualoperation":
                return p.Shares((0D, 0D), (1D, 0D), (0.8D, 1D), (0.2D, 1D)).TextShares(0.2D, 0D, 0.8D, 1D);
            case "flowchartpunchedcard":
                return p.Shares((0.2D, 0D), (1D, 0D), (1D, 1D), (0D, 1D), (0D, 0.2D)).TextShares(0D, 0.2D, 1D, 1D);
            case "flowchartoffpageconnector":
                return p.Shares((0D, 0D), (1D, 0D), (1D, 0.8D), (0.5D, 1D), (0D, 0.8D)).TextShares(0D, 0D, 1D, 0.8D);
            case "flowchartcollate":
                return p.Shares((0D, 0D), (1D, 0D), (0D, 1D), (1D, 1D)).TextShares(0.25D, 0.25D, 0.75D, 0.75D);
            case "flowchartmerge":
                return p.Shares((0D, 0D), (1D, 0D), (0.5D, 1D)).TextShares(0.25D, 0D, 0.75D, 0.5D);
            case "flowchartofflinestorage":
                return p.Shares((0D, 0D), (1D, 0D), (0.5D, 1D)).Move(0.4D * w, 0.8D * h).Line(0.6D * w, 0.8D * h).TextShares(0.25D, 0D, 0.75D, 0.5D);
            case "flowchartsort":
                return p.Shares((0.5D, 0D), (1D, 0.5D), (0.5D, 1D), (0D, 0.5D)).Move(0D, h / 2D).Line(w, h / 2D).TextShares(0.25D, 0.25D, 0.75D, 0.75D);
            case "flowchartpredefinedprocess":
                return p.Box(0D, 0D, w, h).Move(w / 8D, 0D).Line(w / 8D, h).Move(w * 7D / 8D, 0D).Line(w * 7D / 8D, h).TextShares(0.125D, 0D, 0.875D, 1D);
            case "flowchartinternalstorage":
                return p.Box(0D, 0D, w, h).Move(w / 8D, 0D).Line(w / 8D, h).Move(0D, h / 8D).Line(w, h / 8D).TextShares(0.125D, 0.125D, 1D, 1D);
            case "flowchartsummingjunction": {
                const double edge = 0.14644660940672624D;
                return p.Oval(w / 2D, h / 2D, w / 2D, h / 2D).Move(edge * w, edge * h).Line((1D - edge) * w, (1D - edge) * h).Move((1D - edge) * w, edge * h).Line(edge * w, (1D - edge) * h).TextInOval();
            }
            case "flowchartor":
                return p.Oval(w / 2D, h / 2D, w / 2D, h / 2D).Move(w / 2D, 0D).Line(w / 2D, h).Move(0D, h / 2D).Line(w, h / 2D).TextInOval();
            case "flowchartterminator": {
                double rx = 0.161D * w, ry = h / 2D;
                return p.Move(rx, 0D).Line(w - rx, 0D).Arc(rx, ry, 270D, 180D).Line(rx, h).Arc(rx, ry, 90D, 180D).Close().TextShares(0.047D, 0.14645D, 0.953D, 0.85355D);
            }
            case "flowchartdelay":
                return p.Move(0D, 0D).Line(w / 2D, 0D).Arc(w / 2D, h / 2D, 270D, 180D).Line(0D, h).Close().TextShares(0D, 0.14645D, 0.85355D, 0.85355D);
            case "flowchartdisplay":
                return p.Move(0D, h / 2D).Line(w / 6D, 0D).Line(w * 5D / 6D, 0D).Arc(w / 6D, h / 2D, 270D, 180D).Line(w / 6D, h).Close().TextShares(1D / 6D, 0D, 5D / 6D, 1D);
            case "flowchartonlinestorage" or "flowchartstoreddata":
                return p.Move(w / 6D, 0D).Line(w, 0D).Arc(w / 6D, h / 2D, 270D, -180D).Line(w / 6D, h).Arc(w / 6D, h / 2D, 90D, 180D).Close().TextShares(1D / 6D, 0D, 5D / 6D, 1D);
            case "flowchartmagnetictape":
                return p.Move(w / 2D, h).Arc(w / 2D, h / 2D, 90D, 315D).Line(w, h * 0.85355D).Line(w, h).Close().TextInOval();
            case "flowchartmagneticdisk":
                Drum(p, h / 6D);
                return p.Part(OfficePresetPartFill.None).Move(w, h / 6D).Arc(w / 2D, h / 6D, 0D, 180D).TextShares(0D, 1D / 3D, 1D, 5D / 6D);
            case "flowchartmagneticdrum":
                p.Move(w / 6D, 0D).Line(w * 5D / 6D, 0D).Arc(w / 6D, h / 2D, 270D, 180D).Line(w / 6D, h).Arc(w / 6D, h / 2D, 90D, 180D).Close();
                return p.Part(OfficePresetPartFill.None).Move(w * 5D / 6D, h).Arc(w / 6D, h / 2D, 90D, 180D).TextShares(1D / 6D, 0D, 2D / 3D, 1D);
            case "flowchartpunchedtape": {
                double rx = w / 4D, ry = h / 10D;
                return p.Move(0D, ry).Arc(rx, ry, 180D, -180D).Arc(rx, ry, 180D, 180D).Line(w, h - ry).Arc(rx, ry, 0D, -180D).Arc(rx, ry, 0D, 180D).Close().TextShares(0D, 0.2D, 1D, 0.8D);
            }
            case "flowchartdocument":
                Sheet(p, 0D, 0D, w, 0.802D * h, 0.934D * h);
                return p.TextShares(0D, 0D, 1D, 0.802D);
            case "flowchartmultidocument":
                Sheet(p.Part(), 0.137D * w, 0D, w, 0.671D * h, 0.78D * h);
                Sheet(p.Part(), 0.069D * w, 0.084D * h, 0.931D * w, 0.755D * h, 0.865D * h);
                Sheet(p.Part(), 0D, 0.17D * h, 0.861D * w, 0.835D * h, 0.955D * h);
                return p.TextShares(0D, 0.17D, 0.861D, 0.835D);
            default:
                return false;
        }
    }

    /// <summary>A sheet of paper whose lower edge swings from the height on the right to the one on the left.</summary>
    private static void Sheet(OfficePresetPen p, double left, double top, double right, double lowerRight, double lowerLeft) {
        double middle = (left + right) / 2D;
        p.Move(left, top).Line(right, top).Line(right, lowerRight).Curve(middle, lowerRight, middle, lowerLeft + (lowerLeft - lowerRight) * 1.31D, left, lowerLeft).Close();
    }
}
