namespace OfficeIMO.Drawing;

internal static partial class OfficeShapePresets {
    /// <summary>How far from the tip the sides of the shaft meet the head. An arrow without a head has only a tip.</summary>
    private static double ShaftMeet(double head, double halfShaft, double halfHead) => halfHead > 0D ? head * halfShaft / halfHead : 0D;

    private static bool DrawArrow(string name, OfficePresetPen p) {
        double w = p.W, h = p.H, s = p.Side;
        switch (name) {
            case "homeplate": {
                double x = w - Math.Min(w, s * p.Share("adj", 0.5D));
                return p.Polygon((0D, 0D), (x, 0D), (w, h / 2D), (x, h), (0D, h)).Text(0D, 0D, (x + w) / 2D, h);
            }
            case "chevron": {
                double tip = Math.Min(w, s * p.Share("adj", 0.5D)), x = w - tip;
                return p.Polygon((0D, 0D), (x, 0D), (w, h / 2D), (x, h), (0D, h), (tip, h / 2D)).Text(x > tip ? tip : 0D, 0D, x > tip ? x : w, h);
            }
            case "rightarrow" or "leftarrow" or "uparrow" or "downarrow" or "notchedrightarrow" or "stripedrightarrow": {
                bool upright = name is "uparrow" or "downarrow", back = name is "leftarrow" or "uparrow";
                double length = upright ? h : w, across = upright ? w : h, stripes = name == "stripedrightarrow" ? s * 5D / 32D : 0D;
                double shaft = across * p.Share("adj1", 0.5D, 1D), head = Math.Min(length - stripes, s * p.Share("adj2", 0.5D)), inset = (across - shaft) / 2D, shoulder = length - head;
                // Where the sides of the shaft meet the head, up to which the text may run.
                double meet = head * shaft / across, notch = name == "notchedrightarrow" ? meet : 0D;
                (double, double) At(double along, double side) { if (back) along = length - along; return upright ? (side, along) : (along, side); }
                if (stripes > 0D) p.Box(0D, inset, s / 32D, h - inset).Box(s / 16D, inset, s / 8D, h - inset);
                if (notch > 0D) p.Polygon(At(0D, inset), At(shoulder, inset), At(shoulder, 0D), At(length, across / 2D), At(shoulder, across), At(shoulder, across - inset), At(0D, across - inset), At(notch, across / 2D));
                else p.Polygon(At(stripes, inset), At(shoulder, inset), At(shoulder, 0D), At(length, across / 2D), At(shoulder, across), At(shoulder, across - inset), At(stripes, across - inset));
                (double X, double Y) first = At(stripes + notch, inset), second = At(shoulder + meet, across - inset);
                return p.Text(first.X, first.Y, second.X, second.Y);
            }
            case "leftrightarrow" or "updownarrow": {
                bool upright = name == "updownarrow";
                double length = upright ? h : w, across = upright ? w : h;
                double shaft = across * p.Share("adj1", 0.5D, 1D), head = Math.Min(length / 2D, s * p.Share("adj2", 0.5D)), inset = (across - shaft) / 2D, start = head - head * shaft / across;
                (double, double) At(double along, double side) => upright ? (side, along) : (along, side);
                p.Polygon(At(0D, across / 2D), At(head, 0D), At(head, inset), At(length - head, inset), At(length - head, 0D), At(length, across / 2D), At(length - head, across),
                    At(length - head, across - inset), At(head, across - inset), At(head, across));
                (double X, double Y) first = At(start, inset), second = At(length - start, across - inset);
                return p.Text(first.X, first.Y, second.X, second.Y);
            }
            case "bentuparrow": {
                double half = s * p.Share("adj2", 0.25D, 0.5D), shaft = Math.Min(s * p.Share("adj1", 0.25D, 0.5D), 2D * half), head = s * p.Share("adj3", 0.25D, 0.5D), x = w - half;
                return p.Polygon((0D, h - shaft), (x - shaft / 2D, h - shaft), (x - shaft / 2D, head), (w - 2D * half, head), (x, 0D), (w, head), (x + shaft / 2D, head), (x + shaft / 2D, h), (0D, h))
                    .Text(0D, h - shaft, x + shaft / 2D, h);
            }
            case "leftuparrow": {
                double half = s * p.Share("adj2", 0.25D, 0.5D), t = Math.Min(s * p.Share("adj1", 0.25D, 1D) / 2D, half), head = Math.Min(s * p.Share("adj3", 0.25D), s - 2D * half), x = w - half, y = h - half;
                return p.Polygon((0D, y), (head, y - half), (head, y - t), (x - t, y - t), (x - t, head), (x - half, head), (x, 0D), (w, head), (x + t, head), (x + t, y + t), (head, y + t), (head, h))
                    .Text(ShaftMeet(head, t, half), y - t, x + t, y + t);
            }
            case "leftrightuparrow": {
                double half = s * p.Share("adj2", 0.25D, 0.5D), t = Math.Min(s * p.Share("adj1", 0.25D, 1D) / 2D, half), head = s * p.Share("adj3", 0.25D, 0.5D), x = w / 2D, y = h - half;
                return p.Polygon((x, 0D), (x + half, head), (x + t, head), (x + t, y - t), (w - head, y - t), (w - head, y - half), (w, y), (w - head, h), (w - head, y + t), (head, y + t), (head, h),
                    (0D, y), (head, y - half), (head, y - t), (x - t, y - t), (x - t, head), (x - half, head)).Text(ShaftMeet(head, t, half), y - t, w - ShaftMeet(head, t, half), y + t);
            }
            case "quadarrow": {
                double half = s * p.Share("adj2", 0.225D, 0.5D), t = Math.Min(s * p.Share("adj1", 0.225D, 1D) / 2D, half), head = Math.Min(s * p.Share("adj3", 0.225D), s / 2D - t);
                Cross(p, half, t, head, t, t);
                return p.Text(ShaftMeet(head, t, half), h / 2D - t, w - ShaftMeet(head, t, half), h / 2D + t);
            }
            case "quadarrowcallout": {
                double half = s * p.Share("adj2", 0.18515D, 0.5D), t = Math.Min(s * p.Share("adj1", 0.18515D, 1D) / 2D, half), head = Math.Min(s * p.Share("adj3", 0.18515D), s / 2D - t);
                double box = p.Share("adj4", 0.48123D, 1D), x = Math.Min(w / 2D - head, Math.Max(t, w * box / 2D)), y = Math.Min(h / 2D - head, Math.Max(t, h * box / 2D));
                Cross(p, half, t, head, x, y);
                return p.Text(w / 2D - x, h / 2D - y, w / 2D + x, h / 2D + y);
            }
            case "rightarrowcallout" or "leftarrowcallout" or "uparrowcallout" or "downarrowcallout" or "leftrightarrowcallout" or "updownarrowcallout": {
                bool upright = name is "uparrowcallout" or "downarrowcallout" or "updownarrowcallout", both = name is "leftrightarrowcallout" or "updownarrowcallout", back = name is "leftarrowcallout" or "uparrowcallout";
                double length = upright ? h : w, across = upright ? w : h, half = Math.Min(across / 2D, s * p.Share("adj2", 0.25D)), t = Math.Min(s * p.Share("adj1", 0.25D) / 2D, half);
                double head = Math.Min(both ? length / 2D : length, s * p.Share("adj3", 0.25D)), box = Math.Min(length - (both ? 2D : 1D) * head, length * p.Share("adj4", both ? 0.48123D : 0.64977D, 1D));
                double start = both ? (length - box) / 2D : 0D, end = start + box, c = across / 2D;
                (double, double) At(double along, double side) { if (back) along = length - along; return upright ? (side, along) : (along, side); }
                var points = new List<(double, double)> { At(start, 0D), At(end, 0D), At(end, c - t), At(length - head, c - t), At(length - head, c - half), At(length, c), At(length - head, c + half),
                    At(length - head, c + t), At(end, c + t), At(end, across), At(start, across) };
                if (both) points.AddRange(new[] { At(start, c + t), At(head, c + t), At(head, c + half), At(0D, c), At(head, c - half), At(head, c - t), At(start, c - t) });
                p.Polygon(points.ToArray());
                (double X, double Y) first = At(start, 0D), second = At(end, across);
                return p.Text(first.X, first.Y, second.X, second.Y);
            }
            case "bentarrow": {
                double half = s * p.Share("adj2", 0.25D, 0.5D), shaft = Math.Min(s * p.Share("adj1", 0.25D), 2D * half), head = s * p.Share("adj3", 0.25D, 0.5D), top = half - shaft / 2D;
                double r = Math.Min(Math.Min(w - head, h - top), s * p.Share("adj4", 0.4375D)), inner = Math.Max(0D, r - shaft), x = w - head;
                p.Move(0D, h).Line(0D, top + r).Arc(r, r, 180D, 90D).Line(x, top).Line(x, 0D).Line(w, half).Line(x, 2D * half).Line(x, top + shaft).Line(shaft + inner, top + shaft);
                p.Arc(inner, inner, 270D, -90D).Line(shaft, h).Close();
                return true;
            }
            case "uturnarrow": {
                double half = s * p.Share("adj2", 0.25D, 0.25D), shaft = Math.Min(s * p.Share("adj1", 0.25D), 2D * half), tip = h * p.Share("adj5", 0.75D, 1D), head = Math.Min(tip, s * p.Share("adj3", 0.25D));
                double x = w - half, right = x + shaft / 2D, y = tip - head, r = Math.Min(Math.Min(right / 2D, y), s * p.Share("adj4", 0.4375D)), inner = Math.Max(0D, r - shaft);
                p.Move(0D, h).Line(0D, r).Arc(r, r, 180D, 90D).Line(right - r, 0D).Arc(r, r, 270D, 90D).Line(right, y).Line(w, y).Line(x, tip).Line(w - 2D * half, y).Line(right - shaft, y);
                p.Line(right - shaft, shaft + inner).Arc(inner, inner, 0D, -90D).Line(shaft + inner, shaft).Arc(inner, inner, 270D, -90D).Line(shaft, h).Close();
                return true;
            }
            default:
                return false;
        }
    }

    /// <summary>Four arrows from a box around the middle, which reaches as far as given across and down.</summary>
    private static void Cross(OfficePresetPen p, double half, double t, double head, double boxX, double boxY) {
        double w = p.W, h = p.H, x = w / 2D, y = h / 2D;
        var points = new List<(double, double)>();
        void Add(params (double, double)[] more) { foreach (var point in more) if (points.Count == 0 || !points[points.Count - 1].Equals(point)) points.Add(point); }
        Add((x, 0D), (x + half, head), (x + t, head), (x + t, y - boxY), (x + boxX, y - boxY), (x + boxX, y - t), (w - head, y - t), (w - head, y - half));
        Add((w, y), (w - head, y + half), (w - head, y + t), (x + boxX, y + t), (x + boxX, y + boxY), (x + t, y + boxY), (x + t, h - head), (x + half, h - head));
        Add((x, h), (x - half, h - head), (x - t, h - head), (x - t, y + boxY), (x - boxX, y + boxY), (x - boxX, y + t), (head, y + t), (head, y + half));
        Add((0D, y), (head, y - half), (head, y - t), (x - boxX, y - t), (x - boxX, y - boxY), (x - t, y - boxY), (x - t, head), (x - half, head));
        p.Polygon(points.ToArray());
    }
}
