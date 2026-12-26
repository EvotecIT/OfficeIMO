namespace OfficeIMO.Drawing;

/// <summary>
/// Creates reusable <see cref="OfficeShape"/> descriptors for common DrawingML preset geometries.
/// </summary>
internal static partial class OfficeShapePresets {
    /// <summary>
    /// Attempts to create a shared OfficeIMO shape for a DrawingML-style preset name.
    /// </summary>
    /// <param name="presetName">Preset name such as <c>rect</c>, <c>triangle</c>, or <c>rightArrow</c>.</param>
    /// <param name="width">Requested shape width in the caller's layout unit.</param>
    /// <param name="height">Requested shape height in the caller's layout unit.</param>
    /// <param name="horizontalFlip">Whether the shape geometry should be mirrored horizontally.</param>
    /// <param name="verticalFlip">Whether the shape geometry should be mirrored vertically.</param>
    /// <param name="shape">Created shape when the preset is supported.</param>
    /// <returns><c>true</c> when the preset could be mapped; otherwise <c>false</c>.</returns>
    public static bool TryCreate(string? presetName, double width, double height, bool horizontalFlip, bool verticalFlip, out OfficeShape? shape) {
        shape = null;
        string normalized = NormalizePresetName(presetName);
        if (normalized.Length == 0 || !IsFiniteNonNegative(width) || !IsFiniteNonNegative(height)) {
            return false;
        }

        switch (normalized) {
            case "rect":
            case "rectangle":
                if (!HasArea(width, height)) return false;
                shape = OfficeShape.Rectangle(width, height);
                return true;
            case "round2samerect":
                shape = RoundedPairs(width, height, horizontalFlip, verticalFlip, 0.16667D, 0D, width, height);
                return shape != null;
            case "roundrect":
            case "roundrectangle":
            case "flowchartalternateprocess":
                if (!HasArea(width, height)) return false;
                shape = OfficeShape.RoundedRectangle(width, height, Math.Min(width, height) * 0.18D);
                return true;
            case "flowchartterminator":
                if (!HasArea(width, height)) return false;
                shape = OfficeShape.RoundedRectangle(width, height, Math.Min(width, height) / 2D);
                return true;
            case "flowchartpreparation":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.22D, 0D), (0.78D, 0D), (1D, 0.5D), (0.78D, 1D), (0.22D, 1D), (0D, 0.5D));
                return shape != null;
            case "flowchartmanualinput":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0D, 0.22D), (1D, 0D), (1D, 1D), (0D, 1D));
                return shape != null;
            case "flowchartmanualoperation":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0D, 0D), (1D, 0D), (0.78D, 1D), (0.22D, 1D));
                return shape != null;
            case "flowchartdelay":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0D, 0D),
                    OfficePathCommand.LineTo(0.55D, 0D),
                    OfficePathCommand.CubicBezierTo(1D, 0D, 1D, 1D, 0.55D, 1D),
                    OfficePathCommand.LineTo(0D, 1D),
                    OfficePathCommand.Close());
                return shape != null;
            case "flowchartoffpageconnector":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0D, 0D), (1D, 0D), (1D, 0.72D), (0.5D, 1D), (0D, 0.72D));
                return shape != null;
            case "flowchartconnector":
                if (!HasArea(width, height)) return false;
                shape = OfficeShape.Ellipse(width, height);
                return true;
            case "flowchartpunchedcard":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.16D, 0D), (1D, 0D), (1D, 1D), (0D, 1D), (0D, 0.16D));
                return shape != null;
            case "flowchartpunchedtape":
                shape = PunchedTape(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "flowchartsummingjunction":
                shape = EllipseWithCross(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "flowchartor":
                shape = EllipseWithPlus(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "flowchartcollate":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0D, 0D), (1D, 0D), (0D, 1D), (1D, 1D));
                return shape != null;
            case "flowchartsort":
                shape = Sort(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "flowchartextract":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.5D, 0D), (1D, 1D), (0D, 1D));
                return shape != null;
            case "flowchartmerge":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0D, 0D), (1D, 0D), (0.5D, 1D));
                return shape != null;
            case "flowchartpredefinedprocess":
                shape = PredefinedProcess(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "flowchartinternalstorage":
                shape = InternalStorage(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "flowchartstoreddata":
            case "flowchartmagneticdisk":
            case "flowchartonlinestorage":
            case "flowchartofflinestorage":
                shape = Can(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "flowchartmagnetictape":
                shape = MagneticTape(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "flowchartmagneticdrum":
                shape = MagneticDrum(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "flowchartmultidocument":
                shape = MultiDocument(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "flowchartdisplay":
                shape = Display(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "ellipse":
            case "oval":
                if (!HasArea(width, height)) return false;
                shape = OfficeShape.Ellipse(width, height);
                return true;
            case "line":
                if (width == 0D && height == 0D) return false;
                shape = OfficeShape.Line(
                    horizontalFlip ? width : 0D,
                    verticalFlip ? height : 0D,
                    horizontalFlip ? 0D : width,
                    verticalFlip ? 0D : height);
                return true;
            case "straightconnector1":
                if (width == 0D && height == 0D) return false;
                shape = OfficeShape.Line(
                    horizontalFlip ? width : 0D,
                    verticalFlip ? height : 0D,
                    horizontalFlip ? 0D : width,
                    verticalFlip ? 0D : height);
                return true;
            // Connector routes at their default adjustments, as open paths from the frame's top-left to bottom-right.
            case "bentconnector2":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0D, 0D), OfficePathCommand.LineTo(1D, 0D), OfficePathCommand.LineTo(1D, 1D));
                return shape != null;
            case "bentconnector3":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0D, 0D), OfficePathCommand.LineTo(0.5D, 0D), OfficePathCommand.LineTo(0.5D, 1D),
                    OfficePathCommand.LineTo(1D, 1D));
                return shape != null;
            case "bentconnector4":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0D, 0D), OfficePathCommand.LineTo(0.5D, 0D), OfficePathCommand.LineTo(0.5D, 0.5D),
                    OfficePathCommand.LineTo(1D, 0.5D), OfficePathCommand.LineTo(1D, 1D));
                return shape != null;
            case "curvedconnector2":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0D, 0D), OfficePathCommand.CubicBezierTo(0.5D, 0D, 1D, 0.5D, 1D, 1D));
                return shape != null;
            case "curvedconnector3":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0D, 0D),
                    OfficePathCommand.CubicBezierTo(0.25D, 0D, 0.5D, 0.25D, 0.5D, 0.5D),
                    OfficePathCommand.CubicBezierTo(0.5D, 0.75D, 0.75D, 1D, 1D, 1D));
                return shape != null;
            case "curvedconnector4":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0D, 0D),
                    OfficePathCommand.CubicBezierTo(0.25D, 0D, 0.5D, 0.125D, 0.5D, 0.25D),
                    OfficePathCommand.CubicBezierTo(0.5D, 0.375D, 0.625D, 0.5D, 0.75D, 0.5D),
                    OfficePathCommand.CubicBezierTo(0.875D, 0.5D, 1D, 0.75D, 1D, 1D));
                return shape != null;
            case "triangle":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.5D, 0D), (1D, 1D), (0D, 1D));
                return shape != null;
            case "rttriangle":
            case "righttriangle":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0D, 0D), (1D, 1D), (0D, 1D));
                return shape != null;
            case "diamond":
            case "flowchartdecision":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.5D, 0D), (1D, 0.5D), (0.5D, 1D), (0D, 0.5D));
                return shape != null;
            case "parallelogram":
            case "flowchartdata":
            case "flowchartinputoutput":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.22D, 0D), (1D, 0D), (0.78D, 1D), (0D, 1D));
                return shape != null;
            case "flowchartprocess":
                if (!HasArea(width, height)) return false;
                shape = OfficeShape.Rectangle(width, height);
                return true;
            case "trapezoid":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.22D, 0D), (0.78D, 0D), (1D, 1D), (0D, 1D));
                return shape != null;
            case "pentagon":
                shape = RegularPolygon(width, height, horizontalFlip, verticalFlip, 5, -90D);
                return shape != null;
            case "hexagon":
                shape = RegularPolygon(width, height, horizontalFlip, verticalFlip, 6, 30D);
                return shape != null;
            case "heptagon":
                shape = RegularPolygon(width, height, horizontalFlip, verticalFlip, 7, -90D);
                return shape != null;
            case "octagon":
                shape = RegularPolygon(width, height, horizontalFlip, verticalFlip, 8, 22.5D);
                return shape != null;
            case "decagon":
                shape = RegularPolygon(width, height, horizontalFlip, verticalFlip, 10, -90D);
                return shape != null;
            case "dodecagon":
                shape = RegularPolygon(width, height, horizontalFlip, verticalFlip, 12, -90D);
                return shape != null;
            case "plus":
                shape = Polygon(width, height, horizontalFlip, verticalFlip,
                    (0.38D, 0D), (0.62D, 0D), (0.62D, 0.38D), (1D, 0.38D),
                    (1D, 0.62D), (0.62D, 0.62D), (0.62D, 1D), (0.38D, 1D),
                    (0.38D, 0.62D), (0D, 0.62D), (0D, 0.38D), (0.38D, 0.38D));
                return shape != null;
            case "chevron":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0D, 0D), (0.72D, 0D), (1D, 0.5D), (0.72D, 1D), (0D, 1D), (0.28D, 0.5D));
                return shape != null;
            case "rightarrow":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0D, 0.25D), (0.62D, 0.25D), (0.62D, 0D), (1D, 0.5D), (0.62D, 1D), (0.62D, 0.75D), (0D, 0.75D));
                return shape != null;
            case "leftarrow":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (1D, 0.25D), (0.38D, 0.25D), (0.38D, 0D), (0D, 0.5D), (0.38D, 1D), (0.38D, 0.75D), (1D, 0.75D));
                return shape != null;
            case "uparrow":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.25D, 1D), (0.25D, 0.38D), (0D, 0.38D), (0.5D, 0D), (1D, 0.38D), (0.75D, 0.38D), (0.75D, 1D));
                return shape != null;
            case "downarrow":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.25D, 0D), (0.25D, 0.62D), (0D, 0.62D), (0.5D, 1D), (1D, 0.62D), (0.75D, 0.62D), (0.75D, 0D));
                return shape != null;
            case "leftrightarrow":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0D, 0.5D), (0.25D, 0D), (0.25D, 0.25D), (0.75D, 0.25D), (0.75D, 0D), (1D, 0.5D), (0.75D, 1D), (0.75D, 0.75D), (0.25D, 0.75D), (0.25D, 1D));
                return shape != null;
            case "updownarrow":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.5D, 0D), (1D, 0.25D), (0.75D, 0.25D), (0.75D, 0.75D), (1D, 0.75D), (0.5D, 1D), (0D, 0.75D), (0.25D, 0.75D), (0.25D, 0.25D), (0D, 0.25D));
                return shape != null;
            case "quadarrow":
                shape = Polygon(width, height, horizontalFlip, verticalFlip,
                    (0.5D, 0D), (0.65D, 0.18D), (0.57D, 0.18D), (0.57D, 0.43D),
                    (0.82D, 0.43D), (0.82D, 0.35D), (1D, 0.5D), (0.82D, 0.65D),
                    (0.82D, 0.57D), (0.57D, 0.57D), (0.57D, 0.82D), (0.65D, 0.82D),
                    (0.5D, 1D), (0.35D, 0.82D), (0.43D, 0.82D), (0.43D, 0.57D),
                    (0.18D, 0.57D), (0.18D, 0.65D), (0D, 0.5D), (0.18D, 0.35D),
                    (0.18D, 0.43D), (0.43D, 0.43D), (0.43D, 0.18D), (0.35D, 0.18D));
                return shape != null;
            case "leftuparrow":
                shape = LeftUpArrow(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "leftrightuparrow":
                shape = LeftRightUpArrow(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "bentuparrow":
                shape = BentUpArrow(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "uturnarrow":
                shape = UTurnArrow(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "rightarrowcallout":
                shape = RightArrowCallout(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "leftarrowcallout":
                shape = RightArrowCallout(width, height, !horizontalFlip, verticalFlip);
                return shape != null;
            case "uparrowcallout":
                shape = UpArrowCallout(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "downarrowcallout":
                shape = UpArrowCallout(width, height, horizontalFlip, !verticalFlip);
                return shape != null;
            case "leftrightarrowcallout":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0D, 0.5D), (0.22D, 0D), (0.22D, 0.18D), (0.78D, 0.18D), (0.78D, 0D), (1D, 0.5D), (0.78D, 1D), (0.78D, 0.82D), (0.22D, 0.82D), (0.22D, 1D));
                return shape != null;
            case "updownarrowcallout":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.5D, 0D), (1D, 0.22D), (0.82D, 0.22D), (0.82D, 0.78D), (1D, 0.78D), (0.5D, 1D), (0D, 0.78D), (0.18D, 0.78D), (0.18D, 0.22D), (0D, 0.22D));
                return shape != null;
            case "quadarrowcallout":
                shape = Polygon(width, height, horizontalFlip, verticalFlip,
                    (0.5D, 0D), (0.66D, 0.2D), (0.58D, 0.2D), (0.58D, 0.42D),
                    (0.8D, 0.42D), (0.8D, 0.34D), (1D, 0.5D), (0.8D, 0.66D),
                    (0.8D, 0.58D), (0.58D, 0.58D), (0.58D, 0.8D), (0.66D, 0.8D),
                    (0.5D, 1D), (0.34D, 0.8D), (0.42D, 0.8D), (0.42D, 0.58D),
                    (0.2D, 0.58D), (0.2D, 0.66D), (0D, 0.5D), (0.2D, 0.34D),
                    (0.2D, 0.42D), (0.42D, 0.42D), (0.42D, 0.2D), (0.34D, 0.2D));
                return shape != null;
            case "star5":
                shape = Star(width, height, horizontalFlip, verticalFlip, 5);
                return shape != null;
            case "star4":
                shape = Star(width, height, horizontalFlip, verticalFlip, 4);
                return shape != null;
            case "star6":
                shape = Star(width, height, horizontalFlip, verticalFlip, 6);
                return shape != null;
            case "star7":
                shape = Star(width, height, horizontalFlip, verticalFlip, 7);
                return shape != null;
            case "star8":
                shape = Star(width, height, horizontalFlip, verticalFlip, 8);
                return shape != null;
            case "star10":
                shape = Star(width, height, horizontalFlip, verticalFlip, 10);
                return shape != null;
            case "star12":
                shape = Star(width, height, horizontalFlip, verticalFlip, 12);
                return shape != null;
            case "star16":
                shape = Star(width, height, horizontalFlip, verticalFlip, 16);
                return shape != null;
            case "star24":
                shape = Star(width, height, horizontalFlip, verticalFlip, 24);
                return shape != null;
            case "star32":
                shape = Star(width, height, horizontalFlip, verticalFlip, 32);
                return shape != null;
            case "heart":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0.5D, 0.96D),
                    OfficePathCommand.CubicBezierTo(0.18D, 0.71D, 0.04D, 0.55D, 0.06D, 0.34D),
                    OfficePathCommand.CubicBezierTo(0.08D, 0.14D, 0.23D, 0.03D, 0.38D, 0.09D),
                    OfficePathCommand.CubicBezierTo(0.45D, 0.12D, 0.49D, 0.2D, 0.5D, 0.29D),
                    OfficePathCommand.CubicBezierTo(0.51D, 0.2D, 0.55D, 0.12D, 0.62D, 0.09D),
                    OfficePathCommand.CubicBezierTo(0.77D, 0.03D, 0.92D, 0.14D, 0.94D, 0.34D),
                    OfficePathCommand.CubicBezierTo(0.96D, 0.55D, 0.82D, 0.71D, 0.5D, 0.96D),
                    OfficePathCommand.Close());
                return shape != null;
            case "cloud":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0.18D, 0.7D),
                    OfficePathCommand.CubicBezierTo(0.05D, 0.7D, 0D, 0.58D, 0.09D, 0.48D),
                    OfficePathCommand.CubicBezierTo(0.03D, 0.32D, 0.19D, 0.18D, 0.34D, 0.26D),
                    OfficePathCommand.CubicBezierTo(0.42D, 0.04D, 0.72D, 0.08D, 0.75D, 0.32D),
                    OfficePathCommand.CubicBezierTo(0.94D, 0.27D, 1D, 0.46D, 0.91D, 0.61D),
                    OfficePathCommand.CubicBezierTo(0.84D, 0.75D, 0.63D, 0.76D, 0.54D, 0.68D),
                    OfficePathCommand.CubicBezierTo(0.46D, 0.82D, 0.25D, 0.82D, 0.18D, 0.7D),
                    OfficePathCommand.Close());
                return shape != null;
            case "wedgerectcallout":
            case "wedgerectanglecallout":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0D, 0D), (1D, 0D), (1D, 0.74D), (0.62D, 0.74D), (0.5D, 1D), (0.42D, 0.74D), (0D, 0.74D));
                return shape != null;
            case "wedgeroundrectcallout":
            case "wedgeroundrectanglecallout":
                shape = RoundedRectangleCallout(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "wedgeellipsecallout":
                shape = EllipseCallout(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "cloudcallout":
                shape = CloudCallout(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "donut":
                shape = Donut(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "can":
                shape = Can(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "cube":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.32D, 0D), (1D, 0.18D), (1D, 0.72D), (0.62D, 1D), (0D, 0.82D), (0D, 0.28D));
                return shape != null;
            case "foldedcorner":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0D, 0D),
                    OfficePathCommand.LineTo(0.76D, 0D),
                    OfficePathCommand.LineTo(1D, 0.24D),
                    OfficePathCommand.LineTo(1D, 1D),
                    OfficePathCommand.LineTo(0D, 1D),
                    OfficePathCommand.Close());
                return shape != null;
            case "plaque":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0.16D, 0D),
                    OfficePathCommand.CubicBezierTo(0.3D, 0.14D, 0.7D, 0.14D, 0.84D, 0D),
                    OfficePathCommand.LineTo(1D, 0.16D),
                    OfficePathCommand.CubicBezierTo(0.86D, 0.3D, 0.86D, 0.7D, 1D, 0.84D),
                    OfficePathCommand.LineTo(0.84D, 1D),
                    OfficePathCommand.CubicBezierTo(0.7D, 0.86D, 0.3D, 0.86D, 0.16D, 1D),
                    OfficePathCommand.LineTo(0D, 0.84D),
                    OfficePathCommand.CubicBezierTo(0.14D, 0.7D, 0.14D, 0.3D, 0D, 0.16D),
                    OfficePathCommand.Close());
                return shape != null;
            case "lightningbolt":
                shape = Polygon(width, height, horizontalFlip, verticalFlip, (0.58D, 0D), (0.16D, 0.54D), (0.46D, 0.54D), (0.34D, 1D), (0.86D, 0.38D), (0.56D, 0.38D));
                return shape != null;
            case "sun":
                shape = Star(width, height, horizontalFlip, verticalFlip, 8);
                return shape != null;
            case "moon":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0.78D, 0.08D),
                    OfficePathCommand.CubicBezierTo(0.48D, 0.14D, 0.28D, 0.39D, 0.28D, 0.64D),
                    OfficePathCommand.CubicBezierTo(0.28D, 0.88D, 0.52D, 0.98D, 0.86D, 0.82D),
                    OfficePathCommand.CubicBezierTo(0.62D, 0.84D, 0.43D, 0.69D, 0.39D, 0.49D),
                    OfficePathCommand.CubicBezierTo(0.35D, 0.29D, 0.5D, 0.12D, 0.78D, 0.08D),
                    OfficePathCommand.Close());
                return shape != null;
            case "leftbracket":
                shape = Bracket(width, height, horizontalFlip, verticalFlip, left: true);
                return shape != null;
            case "rightbracket":
                shape = Bracket(width, height, !horizontalFlip, verticalFlip, left: true);
                return shape != null;
            case "bracketpair":
                shape = BracketPair(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "leftbrace":
                shape = Brace(width, height, horizontalFlip, verticalFlip, left: true);
                return shape != null;
            case "rightbrace":
                shape = Brace(width, height, !horizontalFlip, verticalFlip, left: true);
                return shape != null;
            case "bracepair":
                shape = BracePair(width, height, horizontalFlip, verticalFlip);
                return shape != null;
            case "flowchartdocument":
                shape = Path(width, height, horizontalFlip, verticalFlip,
                    OfficePathCommand.MoveTo(0D, 0D),
                    OfficePathCommand.LineTo(1D, 0D),
                    OfficePathCommand.LineTo(1D, 0.82D),
                    OfficePathCommand.CubicBezierTo(0.76D, 0.96D, 0.56D, 0.7D, 0.34D, 0.86D),
                    OfficePathCommand.CubicBezierTo(0.18D, 0.98D, 0.07D, 0.93D, 0D, 0.86D),
                    OfficePathCommand.Close());
                return shape != null;
            default:
                return false;
        }
    }

    /// <summary>
    /// Attempts to create a shared OfficeIMO shape for a DrawingML-style preset name.
    /// </summary>
    public static bool TryCreate(string? presetName, double width, double height, out OfficeShape? shape) =>
        TryCreate(presetName, width, height, horizontalFlip: false, verticalFlip: false, out shape);

    /// <summary>
    /// Creates a preset shape using the adjustments a document stores for it, in 100,000ths, where this projection
    /// supports them: the tip of a chevron, the shaft width and head length of an arrow, the corners of a
    /// rectangle rounded in pairs, and the middle of a three-part connector. The adjustments are
    /// resolved in the shape's own size, before <paramref name="scaleX"/> and <paramref name="scaleY"/> stretch it into
    /// <paramref name="width"/> by <paramref name="height"/>, as a group does.
    /// </summary>
    internal static bool TryCreate(string? presetName, double width, double height, IReadOnlyDictionary<string, long>? adjustments, out OfficeShape? shape,
        double scaleX = 1D, double scaleY = 1D, bool horizontalFlip = false, bool verticalFlip = false) {
        string normalized = NormalizePresetName(presetName);
        if (adjustments != null && adjustments.TryGetValue("adj1", out long middleValue) && normalized is ("bentconnector3" or "curvedconnector3")) {
            double m = middleValue / 100000D;
            shape = null;
            if (!HasArea(width, height)) return false;
            // The middle can lie outside the frame, which stays the frame of the connector.
            shape = OfficeShape.Path(width, height, TransformCommands(width, height, horizontalFlip, verticalFlip, normalized == "bentconnector3"
                ? new[] { OfficePathCommand.MoveTo(0D, 0D), OfficePathCommand.LineTo(m, 0D), OfficePathCommand.LineTo(m, 1D), OfficePathCommand.LineTo(1D, 1D) }
                : new[] {
                    OfficePathCommand.MoveTo(0D, 0D),
                    OfficePathCommand.CubicBezierTo(m / 2D, 0D, m, 0.25D, m, 0.5D),
                    OfficePathCommand.CubicBezierTo(m, 0.75D, (1D + m) / 2D, 1D, 1D, 1D)
                }));
            shape.PathLeavesFrame = m < 0D || m > 1D;
            return true;
        }
        if (adjustments != null && HasArea(width, height) && IsFiniteNonNegative(width) && IsFiniteNonNegative(height)
            && scaleX > 0D && scaleY > 0D && !double.IsInfinity(scaleX) && !double.IsInfinity(scaleY)) {
            double w = width / scaleX, h = height / scaleY, shortSide = Math.Min(w, h);
            OfficePoint P(double x, double y) => new OfficePoint((horizontalFlip ? w - x : x) * scaleX, (verticalFlip ? h - y : y) * scaleY);
            if (normalized == "round2samerect") {
                shape = RoundedPairs(width, height, horizontalFlip, verticalFlip,
                    Fraction(adjustments.TryGetValue("adj1", out long upper) ? upper : 16667L, 0.5D), Fraction(adjustments.TryGetValue("adj2", out long lower) ? lower : 0L, 0.5D), w, h);
                return shape != null;
            }
            if (normalized == "chevron") {
                // The tip may exceed the shorter side when the shape is wider than it is tall; it stops at the width.
                double tip = Math.Min(w, shortSide * Fraction(adjustments.TryGetValue("adj", out long tipValue) ? tipValue : 50000L, double.MaxValue));
                shape = OfficeShape.Polygon(P(0, 0), P(w - tip, 0), P(w, h / 2), P(w - tip, h), P(0, h), P(tip, h / 2));
                return true;
            }
            if (normalized is "downarrow" or "uparrow" or "rightarrow" or "leftarrow") {
                bool upright = normalized is "downarrow" or "uparrow", back = normalized is "uparrow" or "leftarrow";
                double length = upright ? h : w, across = upright ? w : h;
                double shaft = across * Fraction(adjustments.TryGetValue("adj1", out long shaftValue) ? shaftValue : 50000L, 1D);
                double head = Math.Min(length, shortSide * Fraction(adjustments.TryGetValue("adj2", out long headValue) ? headValue : 50000L, double.MaxValue));
                double inset = (across - shaft) / 2D, shoulder = length - head;
                OfficePoint At(double side, double along) {
                    if (back) along = length - along;
                    return upright ? P(side, along) : P(along, side);
                }
                shape = OfficeShape.Polygon(At(inset, 0), At(across - inset, 0), At(across - inset, shoulder),
                    At(across, shoulder), At(across / 2, length), At(0, shoulder), At(inset, shoulder));
                return true;
            }
        }
        return TryCreate(presetName, width, height, horizontalFlip, verticalFlip, out shape);
    }

    /// <summary>A rectangle whose two upper and two lower corners have a radius each, as a share of the shorter side of the size it was drawn in.</summary>
    private static OfficeShape? RoundedPairs(double width, double height, bool horizontalFlip, bool verticalFlip, double upper, double lower, double ownWidth, double ownHeight) {
        if (!HasArea(width, height)) return null;
        const double k = 0.4477152501692064D;
        double side = Math.Min(ownWidth, ownHeight), ux = upper * side / ownWidth, uy = upper * side / ownHeight, lx = lower * side / ownWidth, ly = lower * side / ownHeight;
        return Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(ux, 0D), OfficePathCommand.LineTo(1D - ux, 0D),
            OfficePathCommand.CubicBezierTo(1D - ux * k, 0D, 1D, uy * k, 1D, uy), OfficePathCommand.LineTo(1D, 1D - ly),
            OfficePathCommand.CubicBezierTo(1D, 1D - ly * k, 1D - lx * k, 1D, 1D - lx, 1D), OfficePathCommand.LineTo(lx, 1D),
            OfficePathCommand.CubicBezierTo(lx * k, 1D, 0D, 1D - ly * k, 0D, 1D - ly), OfficePathCommand.LineTo(0D, uy),
            OfficePathCommand.CubicBezierTo(0D, uy * k, ux * k, 0D, ux, 0D), OfficePathCommand.Close());
    }

    private static double Fraction(long value, double maximum) => Math.Max(0D, Math.Min(maximum, value / 100000D));

    private static OfficeShape? Polygon(double width, double height, bool horizontalFlip, bool verticalFlip, params (double X, double Y)[] points) {
        if (!HasArea(width, height)) {
            return null;
        }

        return OfficeShape.Polygon(ToPoints(width, height, horizontalFlip, verticalFlip, points));
    }

    private static OfficeShape? RegularPolygon(double width, double height, bool horizontalFlip, bool verticalFlip, int sides, double rotationDegrees) {
        if (!HasArea(width, height) || sides < 3) {
            return null;
        }

        var points = new List<(double X, double Y)>(sides);
        double rotation = Math.PI * rotationDegrees / 180D;
        for (int i = 0; i < sides; i++) {
            double angle = rotation + Math.PI * 2D * i / sides;
            points.Add((0.5D + Math.Cos(angle) * 0.5D, 0.5D + Math.Sin(angle) * 0.5D));
        }

        return Polygon(width, height, horizontalFlip, verticalFlip, NormalizePoints(points).ToArray());
    }

    private static OfficeShape? Star(double width, double height, bool horizontalFlip, bool verticalFlip, int points) {
        if (!HasArea(width, height) || points < 3) {
            return null;
        }

        var coordinates = new List<(double X, double Y)>(points * 2);
        for (int i = 0; i < points * 2; i++) {
            double radius = i % 2 == 0 ? 0.5D : 0.22D;
            double angle = -Math.PI / 2D + Math.PI * i / points;
            coordinates.Add((0.5D + Math.Cos(angle) * radius, 0.5D + Math.Sin(angle) * radius));
        }

        return Polygon(width, height, horizontalFlip, verticalFlip, NormalizePoints(coordinates).ToArray());
    }

    private static OfficeShape? Donut(double width, double height, bool horizontalFlip, bool verticalFlip) {
        if (!HasArea(width, height)) {
            return null;
        }

        List<OfficePathCommand> commands = CreateEllipsePath(0.5D, 0.5D, 0.5D, 0.5D, clockwise: true);
        commands.AddRange(CreateEllipsePath(0.5D, 0.5D, 0.22D, 0.22D, clockwise: false));
        return Path(width, height, horizontalFlip, verticalFlip, commands);
    }

    private static OfficeShape? RightArrowCallout(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Polygon(width, height, horizontalFlip, verticalFlip, (0D, 0D), (0.66D, 0D), (0.66D, 0.22D), (1D, 0.5D), (0.66D, 0.78D), (0.66D, 1D), (0D, 1D));

    private static OfficeShape? UpArrowCallout(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Polygon(width, height, horizontalFlip, verticalFlip, (0D, 1D), (0D, 0.34D), (0.22D, 0.34D), (0.5D, 0D), (0.78D, 0.34D), (1D, 0.34D), (1D, 1D));

    private static OfficeShape? PredefinedProcess(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(0D, 0D),
            OfficePathCommand.LineTo(1D, 0D),
            OfficePathCommand.LineTo(1D, 1D),
            OfficePathCommand.LineTo(0D, 1D),
            OfficePathCommand.Close(),
            OfficePathCommand.MoveTo(0.14D, 0D),
            OfficePathCommand.LineTo(0.14D, 1D),
            OfficePathCommand.MoveTo(0.86D, 0D),
            OfficePathCommand.LineTo(0.86D, 1D));

    private static OfficeShape? InternalStorage(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(0D, 0D),
            OfficePathCommand.LineTo(1D, 0D),
            OfficePathCommand.LineTo(1D, 1D),
            OfficePathCommand.LineTo(0D, 1D),
            OfficePathCommand.Close(),
            OfficePathCommand.MoveTo(0.18D, 0D),
            OfficePathCommand.LineTo(0.18D, 1D),
            OfficePathCommand.MoveTo(0D, 0.22D),
            OfficePathCommand.LineTo(1D, 0.22D));

    private static OfficeShape? Can(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(0D, 0.18D),
            OfficePathCommand.CubicBezierTo(0D, 0.1026D, 0.2239D, 0.04D, 0.5D, 0.04D),
            OfficePathCommand.CubicBezierTo(0.7761D, 0.04D, 1D, 0.1026D, 1D, 0.18D),
            OfficePathCommand.LineTo(1D, 0.82D),
            OfficePathCommand.CubicBezierTo(1D, 0.8974D, 0.7761D, 0.96D, 0.5D, 0.96D),
            OfficePathCommand.CubicBezierTo(0.2239D, 0.96D, 0D, 0.8974D, 0D, 0.82D),
            OfficePathCommand.Close());

    private static OfficeShape? MagneticTape(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(0.5D, 0.08D),
            OfficePathCommand.CubicBezierTo(0.76D, 0.08D, 0.96D, 0.28D, 0.96D, 0.54D),
            OfficePathCommand.CubicBezierTo(0.96D, 0.8D, 0.76D, 1D, 0.5D, 1D),
            OfficePathCommand.LineTo(0.04D, 1D),
            OfficePathCommand.LineTo(0.04D, 0.76D),
            OfficePathCommand.LineTo(0.5D, 0.76D),
            OfficePathCommand.CubicBezierTo(0.62D, 0.76D, 0.72D, 0.66D, 0.72D, 0.54D),
            OfficePathCommand.CubicBezierTo(0.72D, 0.42D, 0.62D, 0.32D, 0.5D, 0.32D),
            OfficePathCommand.CubicBezierTo(0.38D, 0.32D, 0.28D, 0.42D, 0.28D, 0.54D),
            OfficePathCommand.LineTo(0.04D, 0.54D),
            OfficePathCommand.CubicBezierTo(0.04D, 0.28D, 0.24D, 0.08D, 0.5D, 0.08D),
            OfficePathCommand.Close());

    private static OfficeShape? MagneticDrum(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(0.18D, 0D),
            OfficePathCommand.LineTo(0.82D, 0D),
            OfficePathCommand.CubicBezierTo(0.8974D, 0D, 0.96D, 0.2239D, 0.96D, 0.5D),
            OfficePathCommand.CubicBezierTo(0.96D, 0.7761D, 0.8974D, 1D, 0.82D, 1D),
            OfficePathCommand.LineTo(0.18D, 1D),
            OfficePathCommand.CubicBezierTo(0.1026D, 1D, 0.04D, 0.7761D, 0.04D, 0.5D),
            OfficePathCommand.CubicBezierTo(0.04D, 0.2239D, 0.1026D, 0D, 0.18D, 0D),
            OfficePathCommand.Close(),
            OfficePathCommand.MoveTo(0.18D, 0D),
            OfficePathCommand.CubicBezierTo(0.2574D, 0D, 0.32D, 0.2239D, 0.32D, 0.5D),
            OfficePathCommand.CubicBezierTo(0.32D, 0.7761D, 0.2574D, 1D, 0.18D, 1D));

    private static OfficeShape? MultiDocument(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(0.12D, 0D),
            OfficePathCommand.LineTo(0.92D, 0D),
            OfficePathCommand.LineTo(0.92D, 0.66D),
            OfficePathCommand.CubicBezierTo(0.72D, 0.78D, 0.56D, 0.56D, 0.38D, 0.7D),
            OfficePathCommand.CubicBezierTo(0.25D, 0.8D, 0.17D, 0.76D, 0.12D, 0.7D),
            OfficePathCommand.Close(),
            OfficePathCommand.MoveTo(0.06D, 0.12D),
            OfficePathCommand.LineTo(0.96D, 0.12D),
            OfficePathCommand.LineTo(0.96D, 0.78D),
            OfficePathCommand.CubicBezierTo(0.75D, 0.9D, 0.58D, 0.68D, 0.39D, 0.82D),
            OfficePathCommand.CubicBezierTo(0.23D, 0.94D, 0.11D, 0.88D, 0.06D, 0.82D),
            OfficePathCommand.Close(),
            OfficePathCommand.MoveTo(0D, 0.24D),
            OfficePathCommand.LineTo(1D, 0.24D),
            OfficePathCommand.LineTo(1D, 0.9D),
            OfficePathCommand.CubicBezierTo(0.76D, 1D, 0.56D, 0.78D, 0.34D, 0.92D),
            OfficePathCommand.CubicBezierTo(0.18D, 0.99D, 0.07D, 0.97D, 0D, 0.92D),
            OfficePathCommand.Close());

    private static OfficeShape? PunchedTape(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(0D, 0.2D),
            OfficePathCommand.CubicBezierTo(0.22D, 0D, 0.38D, 0.36D, 0.58D, 0.16D),
            OfficePathCommand.CubicBezierTo(0.74D, 0D, 0.88D, 0.04D, 1D, 0.16D),
            OfficePathCommand.LineTo(1D, 0.8D),
            OfficePathCommand.CubicBezierTo(0.78D, 1D, 0.62D, 0.64D, 0.42D, 0.84D),
            OfficePathCommand.CubicBezierTo(0.26D, 1D, 0.12D, 0.96D, 0D, 0.84D),
            OfficePathCommand.Close());

    private static OfficeShape? EllipseWithCross(double width, double height, bool horizontalFlip, bool verticalFlip) {
        List<OfficePathCommand> commands = CreateEllipsePath(0.5D, 0.5D, 0.5D, 0.5D, clockwise: true);
        commands.Add(OfficePathCommand.MoveTo(0.25D, 0.25D));
        commands.Add(OfficePathCommand.LineTo(0.75D, 0.75D));
        commands.Add(OfficePathCommand.MoveTo(0.75D, 0.25D));
        commands.Add(OfficePathCommand.LineTo(0.25D, 0.75D));
        return Path(width, height, horizontalFlip, verticalFlip, commands);
    }

    private static OfficeShape? EllipseWithPlus(double width, double height, bool horizontalFlip, bool verticalFlip) {
        List<OfficePathCommand> commands = CreateEllipsePath(0.5D, 0.5D, 0.5D, 0.5D, clockwise: true);
        commands.Add(OfficePathCommand.MoveTo(0.5D, 0.18D));
        commands.Add(OfficePathCommand.LineTo(0.5D, 0.82D));
        commands.Add(OfficePathCommand.MoveTo(0.18D, 0.5D));
        commands.Add(OfficePathCommand.LineTo(0.82D, 0.5D));
        return Path(width, height, horizontalFlip, verticalFlip, commands);
    }

    private static OfficeShape? Sort(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(0.5D, 0D),
            OfficePathCommand.LineTo(1D, 0.5D),
            OfficePathCommand.LineTo(0.5D, 1D),
            OfficePathCommand.LineTo(0D, 0.5D),
            OfficePathCommand.Close(),
            OfficePathCommand.MoveTo(0.16D, 0.5D),
            OfficePathCommand.LineTo(0.84D, 0.5D));

    private static OfficeShape? Display(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(0D, 0D),
            OfficePathCommand.LineTo(0.78D, 0D),
            OfficePathCommand.CubicBezierTo(1D, 0.08D, 1D, 0.92D, 0.78D, 1D),
            OfficePathCommand.LineTo(0D, 1D),
            OfficePathCommand.LineTo(0.16D, 0.5D),
            OfficePathCommand.Close());

    private static OfficeShape? RoundedRectangleCallout(double width, double height, bool horizontalFlip, bool verticalFlip) {
        if (!HasArea(width, height)) {
            return null;
        }

        const double radius = 0.14D;
        const double bottom = 0.74D;
        const double k = 0.5522847498307936D;
        return Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(radius, 0D),
            OfficePathCommand.LineTo(1D - radius, 0D),
            OfficePathCommand.CubicBezierTo(1D - radius + radius * k, 0D, 1D, radius - radius * k, 1D, radius),
            OfficePathCommand.LineTo(1D, bottom - radius),
            OfficePathCommand.CubicBezierTo(1D, bottom - radius + radius * k, 1D - radius + radius * k, bottom, 1D - radius, bottom),
            OfficePathCommand.LineTo(0.62D, bottom),
            OfficePathCommand.LineTo(0.5D, 1D),
            OfficePathCommand.LineTo(0.42D, bottom),
            OfficePathCommand.LineTo(radius, bottom),
            OfficePathCommand.CubicBezierTo(radius - radius * k, bottom, 0D, bottom - radius + radius * k, 0D, bottom - radius),
            OfficePathCommand.LineTo(0D, radius),
            OfficePathCommand.CubicBezierTo(0D, radius - radius * k, radius - radius * k, 0D, radius, 0D),
            OfficePathCommand.Close());
    }

    private static OfficeShape? EllipseCallout(double width, double height, bool horizontalFlip, bool verticalFlip) {
        if (!HasArea(width, height)) {
            return null;
        }

        List<OfficePathCommand> commands = CreateEllipsePath(0.5D, 0.38D, 0.5D, 0.34D, clockwise: true);
        commands.Add(OfficePathCommand.MoveTo(0.44D, 0.68D));
        commands.Add(OfficePathCommand.LineTo(0.5D, 1D));
        commands.Add(OfficePathCommand.LineTo(0.6D, 0.68D));
        commands.Add(OfficePathCommand.Close());
        return Path(width, height, horizontalFlip, verticalFlip, commands);
    }

    private static OfficeShape? CloudCallout(double width, double height, bool horizontalFlip, bool verticalFlip) {
        if (!HasArea(width, height)) {
            return null;
        }

        return Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(0.18D, 0.64D),
            OfficePathCommand.CubicBezierTo(0.05D, 0.64D, 0D, 0.53D, 0.09D, 0.44D),
            OfficePathCommand.CubicBezierTo(0.03D, 0.28D, 0.19D, 0.16D, 0.34D, 0.23D),
            OfficePathCommand.CubicBezierTo(0.42D, 0.03D, 0.72D, 0.07D, 0.75D, 0.29D),
            OfficePathCommand.CubicBezierTo(0.94D, 0.24D, 1D, 0.42D, 0.91D, 0.56D),
            OfficePathCommand.CubicBezierTo(0.84D, 0.69D, 0.63D, 0.7D, 0.54D, 0.63D),
            OfficePathCommand.CubicBezierTo(0.46D, 0.76D, 0.25D, 0.76D, 0.18D, 0.64D),
            OfficePathCommand.Close(),
            OfficePathCommand.MoveTo(0.45D, 0.68D),
            OfficePathCommand.LineTo(0.5D, 1D),
            OfficePathCommand.LineTo(0.6D, 0.67D),
            OfficePathCommand.Close());
    }

    private static OfficeShape? Bracket(double width, double height, bool horizontalFlip, bool verticalFlip, bool left) {
        bool flip = left ? horizontalFlip : !horizontalFlip;
        return Path(width, height, flip, verticalFlip,
            OfficePathCommand.MoveTo(1D, 0D),
            OfficePathCommand.LineTo(0D, 0D),
            OfficePathCommand.LineTo(0D, 1D),
            OfficePathCommand.LineTo(1D, 1D),
            OfficePathCommand.LineTo(1D, 0.82D),
            OfficePathCommand.LineTo(0.22D, 0.82D),
            OfficePathCommand.LineTo(0.22D, 0.18D),
            OfficePathCommand.LineTo(1D, 0.18D),
            OfficePathCommand.Close());
    }

    private static OfficeShape? BracketPair(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(0.42D, 0D),
            OfficePathCommand.LineTo(0D, 0D),
            OfficePathCommand.LineTo(0D, 1D),
            OfficePathCommand.LineTo(0.42D, 1D),
            OfficePathCommand.LineTo(0.42D, 0.82D),
            OfficePathCommand.LineTo(0.13D, 0.82D),
            OfficePathCommand.LineTo(0.13D, 0.18D),
            OfficePathCommand.LineTo(0.42D, 0.18D),
            OfficePathCommand.Close(),
            OfficePathCommand.MoveTo(0.58D, 0D),
            OfficePathCommand.LineTo(1D, 0D),
            OfficePathCommand.LineTo(1D, 1D),
            OfficePathCommand.LineTo(0.58D, 1D),
            OfficePathCommand.LineTo(0.58D, 0.82D),
            OfficePathCommand.LineTo(0.87D, 0.82D),
            OfficePathCommand.LineTo(0.87D, 0.18D),
            OfficePathCommand.LineTo(0.58D, 0.18D),
            OfficePathCommand.Close());

    private static OfficeShape? Brace(double width, double height, bool horizontalFlip, bool verticalFlip, bool left) {
        bool flip = left ? horizontalFlip : !horizontalFlip;
        return Path(width, height, flip, verticalFlip,
            OfficePathCommand.MoveTo(1D, 0D),
            OfficePathCommand.CubicBezierTo(0.25D, 0D, 0.25D, 0.16D, 0.34D, 0.32D),
            OfficePathCommand.CubicBezierTo(0.4D, 0.43D, 0.16D, 0.47D, 0D, 0.5D),
            OfficePathCommand.CubicBezierTo(0.16D, 0.53D, 0.4D, 0.57D, 0.34D, 0.68D),
            OfficePathCommand.CubicBezierTo(0.25D, 0.84D, 0.25D, 1D, 1D, 1D),
            OfficePathCommand.LineTo(1D, 0.82D),
            OfficePathCommand.CubicBezierTo(0.58D, 0.82D, 0.56D, 0.72D, 0.62D, 0.62D),
            OfficePathCommand.CubicBezierTo(0.68D, 0.53D, 0.48D, 0.5D, 0.28D, 0.5D),
            OfficePathCommand.CubicBezierTo(0.48D, 0.5D, 0.68D, 0.47D, 0.62D, 0.38D),
            OfficePathCommand.CubicBezierTo(0.56D, 0.28D, 0.58D, 0.18D, 1D, 0.18D),
            OfficePathCommand.Close());
    }

    private static OfficeShape? BracePair(double width, double height, bool horizontalFlip, bool verticalFlip) =>
        Path(width, height, horizontalFlip, verticalFlip,
            OfficePathCommand.MoveTo(0.46D, 0D),
            OfficePathCommand.CubicBezierTo(0.11D, 0D, 0.11D, 0.16D, 0.16D, 0.32D),
            OfficePathCommand.CubicBezierTo(0.19D, 0.43D, 0.08D, 0.47D, 0D, 0.5D),
            OfficePathCommand.CubicBezierTo(0.08D, 0.53D, 0.19D, 0.57D, 0.16D, 0.68D),
            OfficePathCommand.CubicBezierTo(0.11D, 0.84D, 0.11D, 1D, 0.46D, 1D),
            OfficePathCommand.LineTo(0.46D, 0.82D),
            OfficePathCommand.CubicBezierTo(0.28D, 0.82D, 0.27D, 0.72D, 0.3D, 0.62D),
            OfficePathCommand.CubicBezierTo(0.33D, 0.53D, 0.23D, 0.5D, 0.13D, 0.5D),
            OfficePathCommand.CubicBezierTo(0.23D, 0.5D, 0.33D, 0.47D, 0.3D, 0.38D),
            OfficePathCommand.CubicBezierTo(0.27D, 0.28D, 0.28D, 0.18D, 0.46D, 0.18D),
            OfficePathCommand.Close(),
            OfficePathCommand.MoveTo(0.54D, 0D),
            OfficePathCommand.CubicBezierTo(0.89D, 0D, 0.89D, 0.16D, 0.84D, 0.32D),
            OfficePathCommand.CubicBezierTo(0.81D, 0.43D, 0.92D, 0.47D, 1D, 0.5D),
            OfficePathCommand.CubicBezierTo(0.92D, 0.53D, 0.81D, 0.57D, 0.84D, 0.68D),
            OfficePathCommand.CubicBezierTo(0.89D, 0.84D, 0.89D, 1D, 0.54D, 1D),
            OfficePathCommand.LineTo(0.54D, 0.82D),
            OfficePathCommand.CubicBezierTo(0.72D, 0.82D, 0.73D, 0.72D, 0.7D, 0.62D),
            OfficePathCommand.CubicBezierTo(0.67D, 0.53D, 0.77D, 0.5D, 0.87D, 0.5D),
            OfficePathCommand.CubicBezierTo(0.77D, 0.5D, 0.67D, 0.47D, 0.7D, 0.38D),
            OfficePathCommand.CubicBezierTo(0.73D, 0.28D, 0.72D, 0.18D, 0.54D, 0.18D),
            OfficePathCommand.Close());

    private static OfficeShape? Path(double width, double height, bool horizontalFlip, bool verticalFlip, params OfficePathCommand[] commands) =>
        Path(width, height, horizontalFlip, verticalFlip, (IReadOnlyList<OfficePathCommand>)commands);

    private static OfficeShape? Path(double width, double height, bool horizontalFlip, bool verticalFlip, IReadOnlyList<OfficePathCommand> commands) {
        return HasArea(width, height) ? OfficeShape.Path(TransformCommands(width, height, horizontalFlip, verticalFlip, commands)) : null;
    }

    private static List<OfficePathCommand> TransformCommands(double width, double height, bool horizontalFlip, bool verticalFlip, IReadOnlyList<OfficePathCommand> commands) {
        var transformed = new List<OfficePathCommand>(commands.Count);
        for (int i = 0; i < commands.Count; i++) {
            OfficePathCommand command = commands[i];
            switch (command.Kind) {
                case OfficePathCommandKind.MoveTo:
                    transformed.Add(OfficePathCommand.MoveTo(TransformPoint(command.Point, width, height, horizontalFlip, verticalFlip)));
                    break;
                case OfficePathCommandKind.LineTo:
                    transformed.Add(OfficePathCommand.LineTo(TransformPoint(command.Point, width, height, horizontalFlip, verticalFlip)));
                    break;
                case OfficePathCommandKind.QuadraticBezierTo:
                    transformed.Add(OfficePathCommand.QuadraticBezierTo(
                        TransformPoint(command.ControlPoint1, width, height, horizontalFlip, verticalFlip),
                        TransformPoint(command.Point, width, height, horizontalFlip, verticalFlip)));
                    break;
                case OfficePathCommandKind.CubicBezierTo:
                    transformed.Add(OfficePathCommand.CubicBezierTo(
                        TransformPoint(command.ControlPoint1, width, height, horizontalFlip, verticalFlip),
                        TransformPoint(command.ControlPoint2, width, height, horizontalFlip, verticalFlip),
                        TransformPoint(command.Point, width, height, horizontalFlip, verticalFlip)));
                    break;
                case OfficePathCommandKind.Close:
                    transformed.Add(OfficePathCommand.Close());
                    break;
            }
        }

        return transformed;
    }

    internal static List<OfficePathCommand> CreateEllipsePath(double centerX, double centerY, double radiusX, double radiusY, bool clockwise) {
        const double k = 0.5522847498307936D;
        if (clockwise) {
            return new List<OfficePathCommand> {
                OfficePathCommand.MoveTo(centerX + radiusX, centerY),
                OfficePathCommand.CubicBezierTo(centerX + radiusX, centerY + radiusY * k, centerX + radiusX * k, centerY + radiusY, centerX, centerY + radiusY),
                OfficePathCommand.CubicBezierTo(centerX - radiusX * k, centerY + radiusY, centerX - radiusX, centerY + radiusY * k, centerX - radiusX, centerY),
                OfficePathCommand.CubicBezierTo(centerX - radiusX, centerY - radiusY * k, centerX - radiusX * k, centerY - radiusY, centerX, centerY - radiusY),
                OfficePathCommand.CubicBezierTo(centerX + radiusX * k, centerY - radiusY, centerX + radiusX, centerY - radiusY * k, centerX + radiusX, centerY),
                OfficePathCommand.Close()
            };
        }

        return new List<OfficePathCommand> {
            OfficePathCommand.MoveTo(centerX + radiusX, centerY),
            OfficePathCommand.CubicBezierTo(centerX + radiusX, centerY - radiusY * k, centerX + radiusX * k, centerY - radiusY, centerX, centerY - radiusY),
            OfficePathCommand.CubicBezierTo(centerX - radiusX * k, centerY - radiusY, centerX - radiusX, centerY - radiusY * k, centerX - radiusX, centerY),
            OfficePathCommand.CubicBezierTo(centerX - radiusX, centerY + radiusY * k, centerX - radiusX * k, centerY + radiusY, centerX, centerY + radiusY),
            OfficePathCommand.CubicBezierTo(centerX + radiusX * k, centerY + radiusY, centerX + radiusX, centerY + radiusY * k, centerX + radiusX, centerY),
            OfficePathCommand.Close()
        };
    }

    private static IReadOnlyList<(double X, double Y)> NormalizePoints(IReadOnlyList<(double X, double Y)> points) {
        double minX = double.MaxValue;
        double minY = double.MaxValue;
        double maxX = double.MinValue;
        double maxY = double.MinValue;
        for (int i = 0; i < points.Count; i++) {
            minX = Math.Min(minX, points[i].X);
            minY = Math.Min(minY, points[i].Y);
            maxX = Math.Max(maxX, points[i].X);
            maxY = Math.Max(maxY, points[i].Y);
        }

        double spanX = maxX - minX;
        double spanY = maxY - minY;
        if (spanX <= 0D || spanY <= 0D) {
            return points;
        }

        var normalized = new List<(double X, double Y)>(points.Count);
        for (int i = 0; i < points.Count; i++) {
            normalized.Add(((points[i].X - minX) / spanX, (points[i].Y - minY) / spanY));
        }

        return normalized;
    }

    private static IReadOnlyList<OfficePoint> ToPoints(double width, double height, bool horizontalFlip, bool verticalFlip, IReadOnlyList<(double X, double Y)> points) {
        var result = new List<OfficePoint>(points.Count);
        for (int i = 0; i < points.Count; i++) {
            double x = horizontalFlip ? 1D - points[i].X : points[i].X;
            double y = verticalFlip ? 1D - points[i].Y : points[i].Y;
            result.Add(new OfficePoint(x * width, y * height));
        }

        return result;
    }

    private static OfficePoint TransformPoint(OfficePoint point, double width, double height, bool horizontalFlip, bool verticalFlip) {
        double x = horizontalFlip ? 1D - point.X : point.X;
        double y = verticalFlip ? 1D - point.Y : point.Y;
        return new OfficePoint(x * width, y * height);
    }

    private static string NormalizePresetName(string? presetName) {
        if (string.IsNullOrWhiteSpace(presetName)) {
            return string.Empty;
        }

        var chars = new char[presetName!.Length];
        int count = 0;
        for (int i = 0; i < presetName.Length; i++) {
            char value = presetName[i];
            if (char.IsLetterOrDigit(value)) {
                chars[count++] = char.ToLowerInvariant(value);
            }
        }

        if (count == 0) {
            return string.Empty;
        }

        string normalized = new string(chars, 0, count);
        const string openXmlEnumPrefix = "shapetypevaluesinnertext";
        if (normalized.StartsWith(openXmlEnumPrefix, StringComparison.Ordinal)) {
            return normalized.Substring(openXmlEnumPrefix.Length);
        }

        return normalized;
    }

    private static bool HasArea(double width, double height) => width > 0D && height > 0D;

    private static bool IsFiniteNonNegative(double value) => !double.IsNaN(value) && !double.IsInfinity(value) && value >= 0D;
}
