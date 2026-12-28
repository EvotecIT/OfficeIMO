namespace OfficeIMO.Drawing;

// Curved and circular arrows, ribbons, scrolls and gears. Their proportions are the ones the preset shape definitions of ECMA-376 Part 1 give.
internal static partial class OfficeShapePresets {
    private static bool DrawCurved(string name, OfficePresetPen p) {
        double w = p.W, h = p.H, s = p.Side;
        switch (name) {
            case "circulararrow": return CircularArrow(p, forward: true, bothEnds: false, 180D);
            case "leftcirculararrow": return CircularArrow(p, forward: false, bothEnds: false, 180D);
            case "leftrightcirculararrow": return CircularArrow(p, forward: true, bothEnds: true, 11942319D / 60000D);
            case "curvedrightarrow": return CurvedArrow(p, pointsRight: true, turned: false);
            case "curvedleftarrow": return CurvedArrow(p, pointsRight: false, turned: false);
            case "curveddownarrow": return CurvedArrow(p, pointsRight: true, turned: true);
            case "curveduparrow": return CurvedArrow(p, pointsRight: false, turned: true);
            case "swoosharrow": {
                double shaft = h * p.Share("adj1", 0.25D, 0.75D, 0.00001D), slope = Math.Tan(Math.PI / 28D), band = s / 8D;
                double x = w - s * p.Share("adj2", 0.16667D, 0.7D * w / s), lowerX = x + shaft * slope, lower = band + shaft, end = lower + band;
                p.Move(0D, h);
                Quad(p, 0D, h, w / 6D, h / 3D, x, band);
                p.Line(x - band * slope, 0D).Line(w, end / 2D - h / 20D).Line(lowerX + band * slope, end).Line(lowerX, lower);
                Quad(p, lowerX, lower, w / 4D, lower + h / 12D, 0D, h);
                p.Close();
                return true;
            }
            case "ribbon" or "ribbon2": return Ribbon(p, up: name == "ribbon2");
            case "ellipseribbon" or "ellipseribbon2": return CurvedRibbon(p, up: name == "ellipseribbon2");
            case "leftrightribbon": return LeftRightRibbon(p);
            case "verticalscroll" or "horizontalscroll": return Scroll(p, turned: name == "horizontalscroll");
            case "gear6": return Gear(p, 6, p.Share("adj1", 0.15D, 0.2D), p.Share("adj2", 0.03526D, 0.05358D));
            case "gear9": return Gear(p, 9, p.Share("adj1", 0.1D, 0.2D), p.Share("adj2", 0.01763D, 0.02679D));
            case "funnel": {
                double rim = s / 20D;
                (double x, double y) = OnEllipse(w / 2D, h / 4D, w / 2D, h / 4D, 172D);
                (double endX, double endY) = OnEllipse(w / 2D, h - h / 16D, w / 8D, h / 16D, 8D);
                p.Move(x, y).Arc(w / 2D, h / 4D, 172D, 196D).Line(endX, endY).Arc(w / 8D, h / 16D, 8D, 164D).Close();
                p.Move(rim, h / 4D).Arc(w / 2D - rim, h / 4D - rim, 180D, -360D).Close();
                return true;
            }
            case "cornertabs" or "squaretabs" or "plaquetabs": {
                double d = Math.Min(s / 2D, Math.Sqrt(w * w + h * h) / 20D);
                foreach (bool right in new[] { false, true })
                    foreach (bool bottom in new[] { false, true }) {
                        double x = right ? w : 0D, y = bottom ? h : 0D, inX = right ? w - d : d, inY = bottom ? h - d : d;
                        if (name == "squaretabs") p.Box(Math.Min(x, inX), Math.Min(y, inY), Math.Max(x, inX), Math.Max(y, inY));
                        else if (name == "cornertabs") p.Polygon((x, y), (inX, y), (x, inY));
                        else {
                            double start = right ? bottom ? 180D : 90D : bottom ? 270D : 0D;
                            (double fromX, double fromY) = OnEllipse(x, y, d, d, start);
                            p.Move(x, y).Line(fromX, fromY).Arc(d, d, start, 90D).Close();
                        }
                    }
                return p.Text(d, d, w - d, h - d);
            }
            case "chartx" or "chartstar" or "chartplus":
                p.Part(stroked: false).Box(0D, 0D, w, h);
                p.Part(OfficePresetPartFill.None);
                if (name != "chartplus") p.Move(0D, 0D).Line(w, h).Move(0D, h).Line(w, 0D);
                if (name != "chartx") p.Move(w / 2D, 0D).Line(w / 2D, h);
                if (name == "chartplus") p.Move(0D, h / 2D).Line(w, h / 2D);
                return true;
            default: return false;
        }
    }

    private static (double X, double Y) OnEllipse(double centerX, double centerY, double radiusX, double radiusY, double angle) =>
        (centerX + radiusX * Math.Cos(angle * Math.PI / 180D), centerY + radiusY * Math.Sin(angle * Math.PI / 180D));

    /// <summary>An arc from the current point whose angles are the ones seen from the center of the ellipse.</summary>
    private static void SeenArc(OfficePresetPen p, double radiusX, double radiusY, double start, double sweep) {
        double Drawn(double angle) {
            double drawn = OnCircle(angle, radiusX, radiusY);
            return drawn + 360D * Math.Round((angle - drawn) / 360D);
        }
        p.Arc(radiusX, radiusY, Drawn(start), Drawn(start + sweep) - Drawn(start));
    }

    /// <summary>An angle from 0 to 360 degrees.</summary>
    private static double Turn(double angle) => (angle % 360D + 360D) % 360D;

    private static bool CircularArrow(OfficePresetPen p, bool forward, bool bothEnds, double defaultStart) {
        double w = p.W, h = p.H, s = p.Side, x0 = w / 2D, y0 = h / 2D;
        double headShare = p.Share("adj5", 0.125D, 0.25D), shaft = s * p.Share("adj1", 0.125D, headShare * 2D), head = s * headShare;
        double outerX = x0 + shaft / 2D - head, outerY = y0 + shaft / 2D - head, innerX = outerX - shaft, innerY = outerY - shaft;
        double midX = innerX + shaft / 2D, midY = innerY + shaft / 2D;
        const double last = 21599999D / 60000D;
        double end = Math.Max(1D / 60000D, Math.Min(last, p.Angle("adj3", forward ? 20457681D / 60000D : 1142319D / 60000D)));
        double start = Math.Max(0D, Math.Min(last, p.Angle("adj4", defaultStart)));
        (double X, double Y) Middle(double angle) => OnEllipse(x0, y0, midX, midY, OnCircle(angle, midX, midY));
        (double X, double Y) From((double X, double Y) point, double distance, double angle) =>
            (point.X + distance * Math.Cos(angle * Math.PI / 180D), point.Y + distance * Math.Sin(angle * Math.PI / 180D));

        // The head may be as long as the line from its base that touches the inner side of the shaft allows.
        var headBase = Middle(end);
        double dx = headBase.X - x0, dy = headBase.Y - y0, radius = Math.Min(innerX, innerY), square = dx * dx - radius * radius;
        double tangent = Math.Atan((dx * dy + (dx * dy < 0D ? -1D : 1D) * radius * Math.Sqrt(Math.Max(0D, dx * dx + dy * dy - radius * radius))) / square) * 180D / Math.PI;
        double longest = double.IsNaN(tangent) ? 0D : Turn(tangent - end);
        if (longest > 180D) longest = 360D - longest;
        double length = p.Angle("adj2", forward ? 1142319D / 60000D : -1142319D / 60000D);
        length = Math.Min(longest, forward ? Math.Max(0D, length) : Math.Abs(length));
        double tip = forward ? end + length : end - length;

        // The base of the head runs through the shaft. A head narrower than the shaft is widened to it.
        (double X, double Y) outside = From(headBase, head, tip), inside = From(headBase, -head, tip);
        (double X, double Y) shaftOut = Crossing(outerX, outerY, inside, outside), shaftIn = Crossing(innerX, innerY, outside, inside);
        double gapX = shaftOut.X - shaftIn.X, gapY = shaftOut.Y - shaftIn.Y;
        bool narrow = Math.Sqrt(gapX * gapX + gapY * gapY) / 2D > head;
        double outEnd = Seen(shaftOut), inEnd = Seen(shaftIn), outStart = start, inStart = start;
        if (bothEnds) {
            outStart = start - (outEnd - end);
            inStart = start - (inEnd - end);
        }
        var tipPoint = Middle(tip);
        var outsideStart = OnEllipse(x0, y0, outerX, outerY, OnCircle(outStart, outerX, outerY));
        var insideStart = OnEllipse(x0, y0, innerX, innerY, OnCircle(inStart, innerX, innerY));
        double Sweep(double from, double to) => forward ? Turn(to - from) : -Turn(from - to);

        if (bothEnds) {
            var startBase = Middle(start);
            var startTip = Middle(start - length);
            var first = narrow ? outsideStart : From(startBase, head, start - length);
            p.Move(startTip.X, startTip.Y).Line(first.X, first.Y).Line(outsideStart.X, outsideStart.Y);
        } else p.Move(outsideStart.X, outsideStart.Y);
        SeenArc(p, outerX, outerY, outStart, Sweep(outStart, outEnd));
        if (!narrow) p.Line(outside.X, outside.Y);
        p.Line(tipPoint.X, tipPoint.Y);
        if (!narrow) p.Line(inside.X, inside.Y);
        p.Line(shaftIn.X, shaftIn.Y);
        SeenArc(p, innerX, innerY, inEnd, -Sweep(inStart, inEnd));
        if (bothEnds && !narrow) {
            var second = From(Middle(start), -head, start - length);
            p.Line(second.X, second.Y);
        }
        p.Close();
        double textX = outerX * Math.Sqrt(0.5D), textY = outerY * Math.Sqrt(0.5D);
        return p.Text(x0 - textX, y0 - textY, x0 + textX, y0 + textY);

        double Seen((double X, double Y) point) => Turn(Math.Atan2(point.Y - y0, point.X - x0) * 180D / Math.PI);

        // Where the line through both points crosses an ellipse, on the side of the second one.
        (double X, double Y) Crossing(double radiusX, double radiusY, (double X, double Y) from, (double X, double Y) to) {
            if (radiusX <= 0D || radiusY <= 0D) return (x0, y0);
            double x = (from.X - x0) / radiusX, y = (from.Y - y0) / radiusY, stepX = (to.X - x0) / radiusX - x, stepY = (to.Y - y0) / radiusY - y;
            double a = stepX * stepX + stepY * stepY, b = x * stepX + y * stepY, c = x * x + y * y - 1D;
            if (a <= 0D) return to;
            double root = Math.Sqrt(Math.Max(0D, b * b - a * c)), one = (-b + root) / a, other = (-b - root) / a;
            double at = Math.Abs(1D - one) <= Math.Abs(1D - other) ? one : other;
            return (from.X + (to.X - from.X) * at, from.Y + (to.Y - from.Y) * at);
        }
    }

    /// <summary>An arrow bent like a ribbon. The ones that point down and up are the ones that point right and left with both axes exchanged.</summary>
    private static bool CurvedArrow(OfficePresetPen p, bool pointsRight, bool turned) {
        double w = turned ? p.H : p.W, h = turned ? p.W : p.H, s = p.Side;
        double headShare = p.Share("adj2", 0.5D, 0.5D * h / s), shaft = s * p.Share("adj1", 0.25D, turned ? 1D : headShare), wide = s * headShare;
        double radius = h / 2D - (shaft + wide) / 4D;
        double depth = Math.Sqrt(Math.Max(0D, 4D * radius * radius - shaft * shaft)) * w / (2D * radius), head = Math.Min(depth, s * p.Share("adj3", 0.25D));
        double lower = radius + shaft, drop = Math.Sqrt(Math.Max(0D, w * w - head * head)) * radius / w;
        double near = radius + drop, far = lower + drop, half = (wide - shaft) / 2D, tip = h - wide / 2D;
        double sweep = Math.Atan2(drop, head) * 180D / Math.PI, cross = Math.Atan2(shaft / 2D, depth) * 180D / Math.PI;
        void Move(double x, double y) { if (turned) p.Move(y, x); else p.Move(x, y); }
        void Line(double x, double y) { if (turned) p.Line(y, x); else p.Line(x, y); }
        void Arc(double start, double turn) { if (turned) SeenArc(p, radius, w, 90D - start, -turn); else SeenArc(p, w, radius, start, turn); }

        if (pointsRight) {
            double neck = w - head;
            void Front() {
                Move(0D, radius); Arc(180D, -sweep); Line(neck, near - half); Line(w, tip); Line(neck, far + half); Line(neck, far); Arc(180D - sweep, sweep);
            }
            p.Part(stroked: false); Front(); p.Close();
            p.Part(OfficePresetPartFill.Dark, stroked: false);
            Move(w, shaft); Arc(270D, cross - 90D); Arc(180D - cross, 90D + cross); p.Close();
            p.Part(OfficePresetPartFill.None);
            Front(); Line(0D, radius); Arc(180D, 90D); Line(w, shaft); Arc(270D, cross - 90D);
            return true;
        }
        void Head() { Line(head, far + half); Line(0D, tip); Line(head, near - half); Line(head, near); }
        p.Part(stroked: false);
        Move(0D, tip); Line(head, near - half); Line(head, near); Arc(sweep, cross - sweep); Arc(-cross, sweep + cross); Line(head, far + half); p.Close();
        p.Part(OfficePresetPartFill.Dark, stroked: false);
        Move(w, lower); Arc(0D, -90D); Line(0D, 0D); Arc(270D, 90D); p.Close();
        p.Part(OfficePresetPartFill.None);
        Move(w, lower); Arc(0D, -90D); Line(0D, 0D); Arc(270D, 90D); Line(w, lower); Arc(0D, sweep); Head(); Arc(sweep, cross - sweep);
        return true;
    }

    /// <summary>A folded ribbon. The one that opens up is the other one upside down.</summary>
    private static bool Ribbon(OfficePresetPen p, bool up) {
        double w = p.W, h = p.H, fold = h * p.Share("adj1", 0.16667D, 0.33333D), half = w * p.Share("adj2", 0.5D, 0.75D, 0.25D) / 2D;
        double rx = w / 32D, ry = fold / 4D, left = w / 2D - half, right = w / 2D + half, foldLeft = left + w / 8D, foldRight = right - w / 8D, bottom = h - fold;
        double Y(double y) => up ? h - y : y;
        void Move(double x, double y) => p.Move(x, Y(y));
        void Line(double x, double y) => p.Line(x, Y(y));
        void Arc(double start, double sweep) => p.Arc(rx, ry, up ? -start : start, up ? -sweep : sweep);
        void Outline() {
            Move(0D, 0D); Line(foldLeft - rx, 0D); Arc(270D, 180D); Line(left + rx, fold / 2D); Arc(270D, -180D); Line(right - rx, fold); Arc(90D, -180D);
            Line(foldRight + rx, fold / 2D); Arc(90D, 180D); Line(w, 0D); Line(w * 7D / 8D, bottom / 2D); Line(w, bottom); Line(right, bottom); Line(right, h - ry);
            Arc(0D, 90D); Line(left + rx, h); Arc(90D, 90D); Line(left, bottom); Line(0D, bottom); Line(w / 8D, bottom / 2D); p.Close();
        }
        p.Part(stroked: false); Outline();
        p.Part(OfficePresetPartFill.Dark, stroked: false);
        Move(foldLeft, ry); Arc(0D, 90D); Line(left + rx, fold / 2D); Arc(270D, -180D); Line(foldLeft, fold); p.Close();
        Move(foldRight, ry); Arc(180D, -90D); Line(right - rx, fold / 2D); Arc(270D, 180D); Line(foldRight, fold); p.Close();
        p.Part(OfficePresetPartFill.None); Outline();
        Move(foldLeft, ry); Line(foldLeft, fold); Move(foldRight, fold); Line(foldRight, ry);
        Move(left, bottom); Line(left, fold - ry); Move(right, fold - ry); Line(right, bottom);
        return p.Text(left, Y(fold), right, Y(h));
    }

    /// <summary>A folded ribbon along a curve. The one that opens up is the other one upside down.</summary>
    private static bool CurvedRibbon(OfficePresetPen p, bool up) {
        double w = p.W, h = p.H, share = p.Share("adj1", 0.25D, 1D), half = w * p.Share("adj2", 0.5D, 0.75D, 0.25D) / 2D;
        double bend = h * p.Share("adj3", 0.125D, share, Math.Max(0D, share - (1D - share) / 2D)), fold = h * share, rise = fold - bend, slope = 4D * bend / w;
        double left = w / 2D - half, right = w - left, foldLeft = left + w / 8D, foldRight = w - foldLeft, middle = w / 2D, ends = h - fold;
        double outer = slope * (foldLeft - foldLeft * foldLeft / w), side = slope * (left - left * left / w), inner = side + rise;
        double innerControl = bend + rise - inner + bend + rise, notch = (bend * 14D / 16D + ends) / 2D;
        double Y(double y) => up ? h - y : y;
        void Move(double x, double y) => p.Move(x, Y(y));
        double fromX = 0D, fromY = 0D;
        void Line(double x, double y) => p.Line(fromX = x, Y(fromY = y));
        void Bend(double controlX, double controlY, double x, double y) { Quad(p, fromX, Y(fromY), controlX, Y(controlY), x, Y(y)); fromX = x; fromY = y; }
        void Outline() {
            Move(fromX = 0D, fromY = 0D); Bend(foldLeft / 2D, slope * foldLeft / 2D, foldLeft, outer); Line(left, inner); Bend(middle, innerControl, right, inner);
            Line(foldRight, outer); Bend(w - foldLeft / 2D, slope * foldLeft / 2D, w, 0D); Line(w * 7D / 8D, notch); Line(w, ends);
            Bend(w - left / 2D, slope * left / 2D + ends, right, side + ends); Line(right, inner + ends); Bend(middle, innerControl + ends, left, inner + ends);
            Line(left, side + ends); Bend(left / 2D, slope * left / 2D + ends, 0D, ends); Line(w / 8D, notch); p.Close();
        }
        p.Part(stroked: false); Outline();
        p.Part(OfficePresetPartFill.Dark, stroked: false);
        Move(foldLeft, outer + rise); Line(foldLeft, outer); Line(left, inner); Bend(middle, innerControl, right, inner); Line(foldRight, outer); Line(foldRight, outer + rise);
        Bend(middle, 2D * fold - outer - rise, foldLeft, outer + rise); p.Close();
        p.Part(OfficePresetPartFill.None); Outline();
        Move(left, side + ends); Line(left, inner); Move(right, inner); Line(right, side + ends);
        Move(foldLeft, outer); Line(foldLeft, outer + rise); Move(foldRight, outer + rise); Line(foldRight, outer);
        return p.Text(left, Y(fold), right, Y(inner + ends));
    }

    private static bool LeftRightRibbon(OfficePresetPen p) {
        double w = p.W, h = p.H, s = p.Side, step = p.Share("adj3", 0.16667D, 0.33333D), rx = w / 32D, ry = step * s / 4D, middle = w / 2D;
        double head = s * p.Share("adj2", 0.5D, (middle - rx) / s), half = h * p.Share("adj1", 0.5D, 1D - step) / 2D, shift = h * step / 2D;
        double top = h / 2D - shift - half, tip = top + half, bottom = 2D * tip - top, right = w - head;
        void Outline() {
            p.Move(0D, tip).Line(head, 0D).Line(head, top).Line(middle, top).Arc(rx, ry, 270D, 180D).Arc(rx, ry, 270D, -180D).Line(right, h - bottom)
                .Line(right, h - 2D * tip).Line(w, h - tip).Line(right, h).Line(right, h - top).Line(middle, h - top).Arc(rx, ry, 90D, 90D)
                .Line(middle - rx, bottom).Line(head, bottom).Line(head, 2D * tip).Close();
        }
        p.Part(stroked: false); Outline();
        p.Part(OfficePresetPartFill.Dark, stroked: false).Move(middle + rx, top + ry).Arc(rx, ry, 0D, 90D).Arc(rx, ry, 270D, -180D).Line(middle + rx, h - bottom).Close();
        p.Part(OfficePresetPartFill.None); Outline();
        p.Move(middle + rx, top + ry).Line(middle + rx, h - bottom).Move(middle - rx, h - bottom - ry).Line(middle - rx, bottom);
        return p.Text(head, top, right, h - top);
    }

    /// <summary>A sheet that is rolled up at both ends. The horizontal one is the vertical one with both axes exchanged.</summary>
    private static bool Scroll(OfficePresetPen p, bool turned) {
        double w = turned ? p.H : p.W, h = turned ? p.W : p.H, roll = p.Side * p.Share("adj", 0.125D, 0.25D), r = roll / 2D, small = roll / 4D, right = w - roll;
        void Move(double x, double y) { if (turned) p.Move(y, x); else p.Move(x, y); }
        void Line(double x, double y) { if (turned) p.Line(y, x); else p.Line(x, y); }
        void Arc(double radius, double start, double sweep) => p.Arc(radius, radius, turned ? 90D - start : start, turned ? -sweep : sweep);
        p.Part(stroked: false);
        Move(r, h); Arc(r, 90D, -90D); Line(r, h - r); Arc(small, 90D, -180D); Line(roll, h - roll); Line(roll, r); Arc(r, 180D, 90D); Line(w - r, 0D); Arc(r, 270D, 180D);
        Line(right, roll); Line(right, h - r); Arc(r, 0D, 90D); p.Close();
        Move(2D * roll, r); Arc(r, 0D, 90D); Arc(small, 90D, 180D); p.Close();
        p.Part(OfficePresetPartFill.Dark, stroked: false);
        Move(2D * roll, r); Arc(r, 0D, 90D); Arc(small, 90D, 180D); p.Close();
        Move(roll, h - r); Arc(r, 0D, 270D); Arc(small, 270D, 180D); p.Close();
        p.Part(OfficePresetPartFill.None);
        Move(roll, h - roll); Line(roll, r); Arc(r, 180D, 90D); Line(w - r, 0D); Arc(r, 270D, 180D); Line(right, roll); Line(right, h - r); Arc(r, 0D, 90D);
        Line(r, h); Arc(r, 90D, 180D); p.Close();
        Move(roll + r, 0D); Arc(r, 270D, 180D); Arc(small, 90D, 180D); Line(2D * roll, r);
        Move(right, roll); Line(roll + r, roll);
        Move(r, h - roll); Arc(small, 270D, 180D); Line(roll, h - r);
        Move(r, h); Arc(r, 90D, -90D); Line(roll, h - roll);
        return turned ? p.Text(roll, roll, h - r, right) : p.Text(roll, roll, right, h - r);
    }

    /// <summary>A wheel with a number of teeth, the first of them at the top.</summary>
    private static bool Gear(OfficePresetPen p, int teeth, double toothShare, double slantShare) {
        double w = p.W, h = p.H, tooth = p.Side * toothShare, slant = p.Side * slantShare, rx = w / 2D - tooth, ry = h / 2D - tooth;
        double half = Math.Atan2((tooth + slant) / 2D, Math.Min(rx, ry)) * 180D / Math.PI, step = 360D / teeth;
        for (int i = 0; i < teeth; i++) {
            double angle = 270D + i * step;
            (double fromX, double fromY) = OnEllipse(w / 2D, h / 2D, rx, ry, angle - half);
            (double toX, double toY) = OnEllipse(w / 2D, h / 2D, rx, ry, angle + half);
            double length = Math.Sqrt((toX - fromX) * (toX - fromX) + (toY - fromY) * (toY - fromY));
            double alongX = length > 0D ? (toX - fromX) / length : 0D, alongY = length > 0D ? (toY - fromY) / length : 0D;
            double outX = alongY * tooth, outY = -alongX * tooth;
            if (i == 0) p.Move(fromX, fromY); else p.Line(fromX, fromY);
            p.Line(fromX + alongX * slant + outX, fromY + alongY * slant + outY).Line(toX - alongX * slant + outX, toY - alongY * slant + outY).Line(toX, toY)
                .Arc(rx, ry, angle + half, step - 2D * half);
        }
        p.Close();
        // The text reaches the teeth beside the top one, on their upper side or on their lower one.
        (double textX, double textY) = teeth == 6 ? OnEllipse(w / 2D, h / 2D, rx, ry, 330D - half) : OnEllipse(w / 2D, h / 2D, rx, ry, 310D + half);
        double textBottom = teeth == 6 ? h - textY : OnEllipse(w / 2D, h / 2D, rx, ry, 30D + half).Y;
        return p.Text(w - textX, textY, textX, textBottom);
    }
}
