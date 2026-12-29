namespace OfficeIMO.Drawing;

internal static partial class OfficeShapePresets {
    /// <summary>Connector routes, as open lines from the upper left to the lower right of the frame. Their middle may lie outside it.</summary>
    private static bool DrawConnector(string name, OfficePresetPen p) {
        double w = p.W, h = p.H;
        if (!name.StartsWith("bentconnector", StringComparison.Ordinal) && !name.StartsWith("curvedconnector", StringComparison.Ordinal)) return false;
        // The number of a connector is two more than that of its adjustments.
        double Bend(int index) => index < name[name.Length - 1] - '1' ? p.Share("adj" + index, 0.5D, minimum: double.MinValue) : 0.5D;
        double x1 = w * Bend(1), y = h * Bend(2), x3 = w * Bend(3);
        p.Part(OfficePresetPartFill.None).Move(0D, 0D);
        switch (name) {
            case "bentconnector2": p.Line(w, 0D).Line(w, h); return true;
            case "bentconnector3": p.Line(x1, 0D).Line(x1, h).Line(w, h); return true;
            case "bentconnector4": p.Line(x1, 0D).Line(x1, y).Line(w, y).Line(w, h); return true;
            case "bentconnector5": p.Line(x1, 0D).Line(x1, y).Line(x3, y).Line(x3, h).Line(w, h); return true;
            case "curvedconnector2": p.Curve(w / 2D, 0D, w, h / 2D, w, h); return true;
            case "curvedconnector3": p.Curve(x1 / 2D, 0D, x1, h / 4D, x1, h / 2D).Curve(x1, h * 0.75D, (w + x1) / 2D, h, w, h); return true;
            case "curvedconnector4": {
                double middle = (x1 + w) / 2D;
                p.Curve(x1 / 2D, 0D, x1, y / 4D, x1, y / 2D).Curve(x1, y * 0.75D, (x1 + middle) / 2D, y, middle, y).Curve((middle + w) / 2D, y, w, (y + h) / 2D, w, h);
                return true;
            }
            case "curvedconnector5": {
                double middle = (x1 + x3) / 2D, low = (y + h) / 2D;
                p.Curve(x1 / 2D, 0D, x1, y / 4D, x1, y / 2D).Curve(x1, y * 0.75D, (x1 + middle) / 2D, y, middle, y);
                p.Curve((middle + x3) / 2D, y, x3, (y + low) / 2D, x3, low).Curve(x3, (low + h) / 2D, (x3 + w) / 2D, h, w, h);
                return true;
            }
            default: return false;
        }
    }

    private static bool DrawCallout(string name, OfficePresetPen p) {
        double w = p.W, h = p.H, s = p.Side;
        bool isPointed = name.StartsWith("wedge", StringComparison.Ordinal) || name == "cloudcallout";
        double tipX = !isPointed ? 0D : w * (0.5D + p.Share("adj1", -0.20833D, minimum: double.MinValue)), tipY = !isPointed ? 0D : h * (0.5D + p.Share("adj2", 0.625D, minimum: double.MinValue));
        switch (name) {
            case "wedgerectcallout" or "wedgerectanglecallout":
                WedgeBox(p, 0D, tipX, tipY);
                return true;
            case "wedgeroundrectcallout" or "wedgeroundrectanglecallout": {
                double r = s * p.Share("adj3", 0.16667D, 0.5D), inset = r * RoundInset;
                WedgeBox(p, r, tipX, tipY);
                return p.Text(inset, inset, w - inset, h - inset);
            }
            case "wedgeellipsecallout": {
                double x = (tipX - w / 2D) / (w / 2D), y = (tipY - h / 2D) / (h / 2D);
                if (x * x + y * y <= 1D) return p.WholeOval().TextInOval();
                double toward = Math.Atan2(y, x) * 180D / Math.PI;
                return OnOval(p, toward + 11D, w / 2D, h / 2D, move: true).Arc(w / 2D, h / 2D, toward + 11D, 338D).Line(tipX, tipY).Close().TextInOval();
            }
            case "cloudcallout": {
                Cloud(p);
                // Three bubbles, the smallest at the tip, share the way to the cloud with even gaps.
                double toward = Math.Atan2((tipY - h / 2D) / h, (tipX - w / 2D) / w), dx = w / 2D * (1D + Math.Cos(toward)) - tipX, dy = h / 2D * (1D + Math.Sin(toward)) - tipY;
                double distance = Math.Sqrt(dx * dx + dy * dy), small = s / 36D, medium = s / 18D, large = s / 12D, gap = (distance - small - 2D * medium - 2D * large) / 3D;
                double middle = small + gap + medium, last = middle + medium + gap + large;
                if (distance <= 0D) { distance = 1D; middle = last = 0D; }
                p.Part().Oval(tipX, tipY, small, small).Oval(tipX + dx / distance * middle, tipY + dy / distance * middle, medium, medium).Oval(tipX + dx / distance * last, tipY + dy / distance * last, large, large);
                return p.TextShares(0.14D, 0.15D, 0.79D, 0.8D);
            }
        }
        bool bordered = name.StartsWith("bordercallout", StringComparison.Ordinal) || name.StartsWith("accentbordercallout", StringComparison.Ordinal);
        if (!bordered && !name.StartsWith("callout", StringComparison.Ordinal) && !name.StartsWith("accentcallout", StringComparison.Ordinal)) return false;
        double[] defaults;
        switch (name[name.Length - 1]) {
            case '1': defaults = new[] { 0.1875D, -0.08333D, 1.125D, -0.38333D }; break;
            case '2': defaults = new[] { 0.1875D, -0.08333D, 0.1875D, -0.16667D, 1.125D, -0.46667D }; break;
            case '3': defaults = new[] { 0.1875D, -0.08333D, 0.1875D, -0.16667D, 1D, -0.16667D, 1.12963D, -0.08333D }; break;
            default: return false;
        }
        p.Part(stroked: bordered).Box(0D, 0D, w, h);
        p.Part(OfficePresetPartFill.None);
        for (int i = 0; i < defaults.Length; i += 2) {
            double y = h * p.Share("adj" + (i + 1), defaults[i], minimum: double.MinValue), x = w * p.Share("adj" + (i + 2), defaults[i + 1], minimum: double.MinValue);
            if (i > 0) { p.Line(x, y); continue; }
            if (name.StartsWith("accent", StringComparison.Ordinal)) p.Move(x, 0D).Line(x, h);
            p.Move(x, y);
        }
        return true;
    }

    /// <summary>A box with corners rounded by a radius and a wedge from the side that the tip lies at, in the half that is nearer to it.</summary>
    private static void WedgeBox(OfficePresetPen p, double r, double tipX, double tipY) {
        double w = p.W, h = p.H, dx = tipX - w / 2D, dy = tipY - h / 2D;
        bool upright = Math.Abs(dy) * w > Math.Abs(dx) * h, far = upright ? dx > 0D : dy > 0D;
        double length = upright ? w : h, first = length * (far ? 7D : 2D) / 12D, second = length * (far ? 10D : 5D) / 12D;
        bool inside = tipX >= 0D && tipX <= w && tipY >= 0D && tipY <= h;
        p.Move(r, 0D);
        if (!inside && upright && dy < 0D) p.Line(first, 0D).Line(tipX, tipY).Line(second, 0D);
        p.Line(w - r, 0D).Arc(r, r, 270D, 90D);
        if (!inside && !upright && dx > 0D) p.Line(w, first).Line(tipX, tipY).Line(w, second);
        p.Line(w, h - r).Arc(r, r, 0D, 90D);
        if (!inside && upright && dy > 0D) p.Line(second, h).Line(tipX, tipY).Line(first, h);
        p.Line(r, h).Arc(r, r, 90D, 90D);
        if (!inside && !upright && dx <= 0D) p.Line(0D, second).Line(tipX, tipY).Line(0D, first);
        p.Line(0D, r).Arc(r, r, 180D, 90D).Close();
    }
}
