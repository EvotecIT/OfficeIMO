namespace OfficeIMO.Drawing;

internal static partial class OfficeShapePresets {
    /// <summary>How far the text of a rounded corner stays away from the side, as a share of the radius.</summary>
    private const double RoundInset = 0.29289321881345254D;

    private static bool DrawBasic(string name, OfficePresetPen p) {
        double w = p.W, h = p.H, s = p.Side;
        switch (name) {
            case "rect" or "rectangle" or "flowchartprocess" or "actionbuttonblank":
                p.WholeBox();
                return true;
            case "ellipse" or "oval" or "flowchartconnector":
                return p.WholeOval().TextInOval();
            case "roundrect" or "roundrectangle" or "flowchartalternateprocess": {
                double r = s * p.Share("adj", 0.16667D, 0.5D), inset = r * RoundInset;
                return Corners(p.WholeRounded(r), r, r, r, r).Text(inset, inset, w - inset, h - inset);
            }
            case "round1rect": {
                double r = s * p.Share("adj", 0.16667D, 0.5D);
                return Corners(p, 0D, r, 0D, 0D).Text(0D, 0D, w - r * RoundInset, h);
            }
            case "round2samerect": {
                double top = s * p.Share("adj1", 0.16667D, 0.5D), bottom = s * p.Share("adj2", 0D, 0.5D), inset = Math.Max(top, bottom) * RoundInset;
                return Corners(p, top, top, bottom, bottom).Text(inset, top * RoundInset, w - inset, h - bottom * RoundInset);
            }
            case "round2diagrect": {
                double first = s * p.Share("adj1", 0.16667D, 0.5D), second = s * p.Share("adj2", 0D, 0.5D), inset = Math.Max(first, second) * RoundInset;
                return Corners(p, first, second, first, second).Text(inset, inset, w - inset, h - inset);
            }
            case "snip1rect": {
                double cut = s * p.Share("adj", 0.16667D, 0.5D);
                return Corners(p, 0D, -cut, 0D, 0D).Text(0D, cut / 2D, w - cut / 2D, h);
            }
            case "snip2samerect": {
                double top = s * p.Share("adj1", 0.16667D, 0.5D), bottom = s * p.Share("adj2", 0D, 0.5D), inset = Math.Max(top, bottom) / 2D;
                return Corners(p, -top, -top, -bottom, -bottom).Text(inset, top / 2D, w - inset, h - bottom / 2D);
            }
            case "snip2diagrect": {
                double first = s * p.Share("adj1", 0D, 0.5D), second = s * p.Share("adj2", 0.16667D, 0.5D), inset = Math.Max(first, second) / 2D;
                return Corners(p, -first, -second, -first, -second).Text(inset, inset, w - inset, h - inset);
            }
            case "sniproundrect": {
                double round = s * p.Share("adj1", 0.16667D, 0.5D), cut = s * p.Share("adj2", 0.16667D, 0.5D);
                return Corners(p, round, -cut, 0D, 0D).Text(round * RoundInset, round * RoundInset, w - cut / 2D, h);
            }
            case "plaque": {
                double r = s * p.Share("adj", 0.16667D, 0.5D), inset = r * 0.7071D;
                p.Move(0D, r).Arc(r, r, 90D, -90D).Line(w - r, 0D).Arc(r, r, 180D, -90D).Line(w, h - r).Arc(r, r, 270D, -90D).Line(r, h).Arc(r, r, 0D, -90D).Close();
                return p.Text(inset, inset, w - inset, h - inset);
            }
            case "triangle" or "flowchartextract": {
                double tip = w * p.Share("adj", 0.5D, 1D);
                return p.Polygon((tip, 0D), (w, h), (0D, h)).Text(tip / 2D, h / 2D, tip / 2D + w / 2D, h);
            }
            case "rttriangle" or "righttriangle":
                return p.Shares((0D, 0D), (1D, 1D), (0D, 1D)).TextShares(1D / 12D, 7D / 12D, 7D / 12D, 11D / 12D);
            case "diamond" or "flowchartdecision":
                return p.Shares((0.5D, 0D), (1D, 0.5D), (0.5D, 1D), (0D, 0.5D)).TextShares(0.25D, 0.25D, 0.75D, 0.75D);
            case "parallelogram": {
                double lean = Math.Min(w, s * p.Share("adj", 0.25D)), inset = (1D + 5D * lean / w) / 12D;
                return p.Polygon((lean, 0D), (w, 0D), (w - lean, h), (0D, h)).TextShares(inset, inset, 1D - inset, 1D - inset);
            }
            case "trapezoid" or "nonisoscelestrapezoid": {
                bool even = name == "trapezoid";
                double left = Math.Min(w / 2D, s * p.Share(even ? "adj" : "adj1", 0.25D)), right = even ? left : Math.Min(w / 2D, s * p.Share("adj2", 0.25D));
                return p.Polygon((left, 0D), (w - right, 0D), (w, h), (0D, h)).Text(left * 2D / 3D, h * 2D * Math.Max(left, right) / (3D * w), w - right * 2D / 3D, h);
            }
            case "hexagon": {
                double tip = Math.Min(w / 2D, s * p.Share("adj", 0.25D)), lean = tip / w, inset = lean > 0.25D ? (1D + 12D * lean) / 24D : (1D + 4D * lean) / 12D;
                double top = h / 2D * (1D - p.Share("vf", 2D / Math.Sqrt(3D)) * Math.Sqrt(3D) / 2D);
                return p.Polygon((tip, top), (w - tip, top), (w, h / 2D), (w - tip, h - top), (tip, h - top), (0D, h / 2D)).TextShares(inset, inset, 1D - inset, 1D - inset);
            }
            case "octagon": {
                double cut = s * p.Share("adj", 0.29289D, 0.5D);
                return Corners(p, -cut, -cut, -cut, -cut).Text(cut / 2D, cut / 2D, w - cut / 2D, h - cut / 2D);
            }
            case "pentagon": return Regular(p, 5, -90D, "hf", "vf").TextShares(0.2D, 0.23D, 0.8D, 1D);
            case "heptagon": return Regular(p, 7, -90D, "hf", "vf").TextShares(0.1D, 0.2D, 0.9D, 0.8D);
            case "decagon": return Regular(p, 10, 0D, null, "vf").TextShares(0.1D, 0.19D, 0.9D, 0.81D);
            case "dodecagon": return Regular(p, 12, 15D).TextShares(0.134D, 0.134D, 0.866D, 0.866D);
            case "star4": return Star(p, 4, 0.125D);
            case "star5": return Star(p, 5, 0.19098D, "hf", "vf");
            case "star6": return Star(p, 6, 0.28868D, "hf");
            case "star7": return Star(p, 7, 0.34601D, "hf", "vf");
            case "star8": return Star(p, 8, 0.375D);
            case "star10": return Star(p, 10, 0.42533D, "hf");
            case "star12": return Star(p, 12, 0.375D);
            case "star16": return Star(p, 16, 0.375D);
            case "star24": return Star(p, 24, 0.375D);
            case "star32": return Star(p, 32, 0.375D);
            case "irregularseal1":
                return p.Shares((0.5D, 0.268D), (0.673D, 0D), (0.6555D, 0.2465D), (0.852D, 0.205D), (0.773D, 0.338D), (0.977D, 0.378D), (0.815D, 0.4855D), (1D, 0.615D),
                    (0.778D, 0.599D), (0.841D, 0.838D), (0.649D, 0.669D), (0.6135D, 0.9155D), (0.4875D, 0.6925D), (0.394D, 1D), (0.357D, 0.725D), (0.2205D, 0.8165D),
                    (0.2625D, 0.6455D), (0.006D, 0.676D), (0.1727D, 0.545D), (0D, 0.397D), (0.215D, 0.3525D), (0.017D, 0.108D), (0.3386D, 0.293D), (0.386D, 0.108D))
                    .TextShares(0.215D, 0.293D, 0.773D, 0.645D);
            case "irregularseal2":
                return p.Shares((0.5307D, 0.2014D), (0.684D, 0D), (0.6727D, 0.27D), (0.834D, 0.1475D), (0.758D, 0.304D), (1D, 0.309D), (0.786D, 0.439D), (0.8466D, 0.525D),
                    (0.757D, 0.572D), (0.875D, 0.7266D), (0.678D, 0.667D), (0.692D, 0.8058D), (0.5636D, 0.741D), (0.5386D, 0.874D), (0.457D, 0.8058D), (0.4034D, 0.9155D),
                    (0.349D, 0.842D), (0.2273D, 1D), (0.2227D, 0.8453D), (0.059D, 0.827D), (0.1557D, 0.714D), (0D, 0.599D), (0.184D, 0.538D), (0.0545D, 0.385D),
                    (0.249D, 0.363D), (0.208D, 0.169D), (0.3955D, 0.2968D), (0.45D, 0.088D)).TextShares(0.249D, 0.3D, 0.678D, 0.741D);
            case "plus": {
                double arm = s * p.Share("adj", 0.25D, 0.5D);
                p.Polygon((arm, 0D), (w - arm, 0D), (w - arm, arm), (w, arm), (w, h - arm), (w - arm, h - arm), (w - arm, h), (arm, h), (arm, h - arm), (0D, h - arm), (0D, arm), (arm, arm));
                return w > h ? p.Text(0D, arm, w, h - arm) : p.Text(arm, 0D, w - arm, h);
            }
            case "teardrop": {
                double reach = p.Share("adj", 1D, 2D), x = w / 2D * (1D + reach), y = h / 2D * (1D - reach), midX = (w / 2D + x) / 2D, midY = (h / 2D + y) / 2D;
                p.Move(0D, h / 2D).Arc(w / 2D, h / 2D, 180D, 90D);
                Quad(p, w / 2D, 0D, midX, 0D, x, y);
                Quad(p, x, y, w, midY, w, h / 2D);
                return p.Arc(w / 2D, h / 2D, 0D, 180D).Close().TextInOval();
            }
            case "pie": {
                double start = OnCircle(p.Angle("adj1", 0D), w, h), sweep = Sweep(start, OnCircle(p.Angle("adj2", 270D), w, h));
                OnOval(p, start, w / 2D, h / 2D, move: true).Arc(w / 2D, h / 2D, start, sweep).Line(w / 2D, h / 2D).Close();
                return p.TextInOval();
            }
            case "chord": {
                double start = OnCircle(p.Angle("adj1", 45D), w, h), sweep = Sweep(start, OnCircle(p.Angle("adj2", 270D), w, h));
                OnOval(p, start, w / 2D, h / 2D, move: true).Arc(w / 2D, h / 2D, start, sweep).Close();
                return p.TextInOval();
            }
            case "arc": {
                double start = OnCircle(p.Angle("adj1", 270D), w, h), sweep = Sweep(start, OnCircle(p.Angle("adj2", 0D), w, h));
                OnOval(p.Part(stroked: false), start, w / 2D, h / 2D, move: true).Arc(w / 2D, h / 2D, start, sweep).Line(w / 2D, h / 2D).Close();
                OnOval(p.Part(OfficePresetPartFill.None), start, w / 2D, h / 2D, move: true).Arc(w / 2D, h / 2D, start, sweep);
                return true;
            }
            case "blockarc": {
                double band = s * p.Share("adj3", 0.25D, 0.5D), rx = w / 2D - band, ry = h / 2D - band;
                double first = p.Angle("adj1", 180D), last = p.Angle("adj2", 0D), start = OnCircle(first, w, h), sweep = Sweep(start, OnCircle(last, w, h));
                OnOval(p, start, w / 2D, h / 2D, move: true).Arc(w / 2D, h / 2D, start, sweep);
                double back = OnCircle(last, rx, ry), turn = Sweep(OnCircle(first, rx, ry), back);
                OnOval(p, back, rx, ry, move: false).Arc(rx, ry, back, -turn).Close();
                return true;
            }
            case "piewedge":
                return p.Move(0D, h).Arc(w, h, 180D, 90D).Line(w, h).Close().TextShares(0.29289D, 0.29289D, 1D, 1D);
            case "donut": {
                double band = s * p.Share("adj", 0.25D, 0.5D);
                p.Oval(w / 2D, h / 2D, w / 2D, h / 2D);
                if (band < w / 2D && band < h / 2D) p.Oval(w / 2D, h / 2D, w / 2D - band, h / 2D - band, reverse: true);
                return p.TextInOval();
            }
            case "nosmoking": {
                double band = s * p.Share("adj", 0.1875D, 0.5D), rx = w / 2D - band, ry = h / 2D - band;
                p.Oval(w / 2D, h / 2D, w / 2D, h / 2D);
                if (rx <= 0D || ry <= 0D) return p.TextInOval();
                // The bar runs along the diagonal and leaves two openings, each cut off by one of its edges.
                double length = Math.Sqrt(w * w + h * h), ux = w / length, uy = h / length;
                foreach (int side in new[] { -1, 1 }) {
                    double px = -uy * side * band / 2D, py = ux * side * band / 2D;
                    double a = ux * ux / (rx * rx) + uy * uy / (ry * ry), b = 2D * (px * ux / (rx * rx) + py * uy / (ry * ry)), c = px * px / (rx * rx) + py * py / (ry * ry) - 1D;
                    double root = b * b - 4D * a * c;
                    if (root <= 0D) continue;
                    double from = (-b + side * Math.Sqrt(root)) / (2D * a), to = (-b - side * Math.Sqrt(root)) / (2D * a);
                    double start = Math.Atan2((py + uy * to) / ry, (px + ux * to) / rx) * 180D / Math.PI, end = Math.Atan2((py + uy * from) / ry, (px + ux * from) / rx) * 180D / Math.PI;
                    p.Move(w / 2D + px + ux * to, h / 2D + py + uy * to).Arc(rx, ry, start, -Sweep(end, start)).Close();
                }
                return p.TextInOval();
            }
            case "frame": {
                double band = s * p.Share("adj1", 0.125D, 0.5D);
                p.Box(0D, 0D, w, h);
                if (band < w / 2D && band < h / 2D) p.Box(band, band, w - band, h - band, reverse: true);
                return p.Text(band, band, w - band, h - band);
            }
            case "halfframe": {
                double left = Math.Min(w, s * p.Share("adj2", 0.33333D)), top = Math.Min(h * (w - left) / w, s * p.Share("adj1", 0.33333D));
                return p.Polygon((0D, 0D), (w, 0D), (w - top * w / h, top), (left, top), (left, h - left * h / w), (0D, h)).Text(0D, 0D, w - top * w / h, h - left * h / w);
            }
            case "corner": {
                double bottom = Math.Min(h, s * p.Share("adj1", 0.5D)), left = Math.Min(w, s * p.Share("adj2", 0.5D));
                return p.Polygon((0D, 0D), (left, 0D), (left, h - bottom), (w, h - bottom), (w, h), (0D, h)).Text(0D, h - bottom, w, h);
            }
            case "diagstripe": {
                double share = p.Share("adj", 0.5D, 1D);
                return p.Shares((0D, share), (share, 0D), (1D, 0D), (0D, 1D)).TextShares(0D, 0D, (1D + share) / 2D, (1D + share) / 2D);
            }
            case "cube": {
                double depth = s * p.Share("adj", 0.25D, 1D);
                p.Part().Box(0D, depth, w - depth, h);
                p.Part(OfficePresetPartFill.Light).Polygon((0D, depth), (depth, 0D), (w, 0D), (w - depth, depth));
                p.Part(OfficePresetPartFill.Dark).Polygon((w - depth, depth), (w, 0D), (w, h - depth), (w - depth, h));
                return p.Text(0D, depth, w - depth, h);
            }
            case "bevel": {
                double band = s * p.Share("adj", 0.125D, 0.5D), r = w - band, b = h - band;
                p.Part().Box(band, band, r, b);
                p.Part(OfficePresetPartFill.Light).Polygon((0D, 0D), (w, 0D), (r, band), (band, band));
                p.Part(OfficePresetPartFill.Dark).Polygon((0D, h), (band, b), (r, b), (w, h));
                p.Part(OfficePresetPartFill.Lighter).Polygon((0D, 0D), (band, band), (band, b), (0D, h));
                p.Part(OfficePresetPartFill.Darker).Polygon((w, 0D), (w, h), (r, b), (r, band));
                return p.Text(band, band, r, b);
            }
            case "can": {
                double lid = Math.Min(h, s * p.Share("adj", 0.25D)) / 2D;
                Drum(p.Part(), lid);
                p.Part(OfficePresetPartFill.Lighter).Oval(w / 2D, lid, w / 2D, lid);
                return p.Text(0D, lid * 2D, w, h - lid);
            }
            case "foldedcorner": {
                double fold = s * p.Share("adj", 0.16667D, 0.5D), x = w - fold, y = h - fold;
                p.Part().Polygon((0D, 0D), (w, 0D), (w, y), (x, h), (0D, h));
                p.Part(OfficePresetPartFill.Dark).Polygon((x, h), (x + fold / 5D, y + fold / 5D), (w, y));
                return p.Text(0D, 0D, w, y);
            }
            case "smileyface": {
                double bend = p.Share("adj", 0.04653D, 0.04653D, -0.04653D), corner = 0.7656D - bend;
                p.WholeOval();
                p.Part(OfficePresetPartFill.Dark).Oval(w * 0.336D, h * 0.345D, w * 0.0521D, h * 0.0521D).Oval(w * 0.664D, h * 0.345D, w * 0.0521D, h * 0.0521D);
                p.Part(OfficePresetPartFill.None).Move(w * 0.23D, h * corner);
                Quad(p, w * 0.23D, h * corner, w * 0.5D, h * (corner + 4D * bend), w * 0.77D, h * corner);
                return p.TextInOval();
            }
            case "heart":
                p.Move(w / 2D, h / 4D).Curve(w * 0.84D, h * -0.42D, w * 1.42D, h * 0.39D, w / 2D, h).Curve(w * -0.42D, h * 0.39D, w * 0.16D, h * -0.42D, w / 2D, h / 4D).Close();
                return p.TextShares(1D / 6D, 0.25D, 5D / 6D, 2D / 3D);
            case "lightningbolt":
                return p.Shares((0D, 0.18D), (0.392D, 0D), (0.597D, 0.282D), (0.511D, 0.315D), (0.769D, 0.556D), (0.683D, 0.595D), (1D, 1D), (0.4625D, 0.69D), (0.567D, 0.6475D),
                    (0.232D, 0.45D), (0.353D, 0.387D)).TextShares(0.4D, 0.38D, 0.6D, 0.6D);
            case "sun": {
                double r = 0.5D - p.Share("adj", 0.25D, 0.46875D, 0.125D), rim = r * 1.228D;
                p.Oval(w / 2D, h / 2D, r * w, r * h);
                for (int i = 0; i < 8; i++) {
                    (double X, double Y) On(double angle, double radius) => (w * (0.5D + radius * Math.Cos(angle * Math.PI / 180D)), h * (0.5D + radius * Math.Sin(angle * Math.PI / 180D)));
                    p.Polygon(On(i * 45D - 13.5D, rim), On(i * 45D, 0.5D), On(i * 45D + 13.5D, rim));
                }
                return p.TextShares(0.5D - r * 0.7071D, 0.5D - r * 0.7071D, 0.5D + r * 0.7071D, 0.5D + r * 0.7071D);
            }
            case "moon": {
                // The inner edge is the arc of an ellipse through both horns and the point the adjustment names.
                const double stretch = 2.38D;
                double depth = 1D - p.Share("adj", 0.5D, 0.875D), r = (stretch * stretch / 4D + depth * depth) / (2D * depth);
                double half = Math.Asin(Math.Min(1D, stretch / 2D / r)) * 180D / Math.PI;
                p.Move(w, h).Arc(w, h / 2D, 90D, 180D).Arc(r * w, r / stretch * h, 180D + half, -2D * half).Close();
                return p.TextShares(0.15D, 0.2D, 1D - depth, 0.8D);
            }
            case "cloud":
                Cloud(p);
                return p.TextShares(0.14D, 0.15D, 0.79D, 0.8D);
            case "leftbracket" or "rightbracket": {
                bool left = name == "leftbracket";
                double ry = Math.Min(h / 2D, s * p.Share("adj", 0.08333D)), mid = left ? 0D : w, outer = w - mid;
                p.Move(outer, h).Arc(w, ry, 90D, left ? 90D : -90D).Line(mid, ry).Arc(w, ry, left ? 180D : 0D, left ? 90D : -90D);
                return left ? p.Text(w * RoundInset, ry * RoundInset, w, h - ry * RoundInset) : p.Text(0D, ry * RoundInset, w * (1D - RoundInset), h - ry * RoundInset);
            }
            case "leftbrace" or "rightbrace": {
                bool left = name == "leftbrace";
                double tip = h * p.Share("adj2", 0.5D, 1D), ry = Math.Min(Math.Min(tip, h - tip) / 2D, s * p.Share("adj1", 0.08333D));
                Brace(p, left ? w : 0D, left ? 0D : w, tip, ry);
                return left ? p.Text(w / 2D, ry * RoundInset, w, h - ry * RoundInset) : p.Text(0D, ry * RoundInset, w / 2D, h - ry * RoundInset);
            }
            case "bracketpair": {
                double r = s * p.Share("adj", 0.16667D, 0.5D), inset = r * RoundInset;
                Corners(p.Part(stroked: false), r, r, r, r);
                p.Part(OfficePresetPartFill.None).Move(r, h).Arc(r, r, 90D, 90D).Line(0D, r).Arc(r, r, 180D, 90D).Move(w - r, 0D).Arc(r, r, 270D, 90D).Line(w, h - r).Arc(r, r, 0D, 90D);
                return p.Text(inset, inset, w - inset, h - inset);
            }
            case "bracepair": {
                double r = s * p.Share("adj", 0.08333D, 0.25D), inset = r * (1D + RoundInset);
                Brace(p.Part(stroked: false), 2D * r, 0D, h / 2D, r).Line(w - 2D * r, 0D).Arc(r, r, 270D, 90D).Line(w - r, h / 2D - r).Arc(r, r, 180D, -90D).Arc(r, r, 270D, -90D)
                    .Line(w - r, h - r).Arc(r, r, 0D, 90D).Close();
                Brace(p.Part(OfficePresetPartFill.None), 2D * r, 0D, h / 2D, r);
                Brace(p, w - 2D * r, w, h / 2D, r);
                return p.Text(inset, r * RoundInset, w - inset, h - r * RoundInset);
            }
            case "wave" or "doublewave": {
                bool twice = name == "doublewave";
                double height = h * p.Share("adj1", twice ? 0.0625D : 0.125D, twice ? 0.125D : 0.2D), swing = height * 2D * Math.Sqrt(3D);
                int waves = twice ? 2 : 1;
                // The second adjustment moves the upper edge to one side and the lower one to the other.
                double shift = w * 2D * p.Share("adj2", 0D, 0.1D, -0.1D), step = (w - Math.Abs(shift)) / waves, upper = Math.Max(0D, -shift), lower = Math.Max(0D, shift);
                p.Move(upper, height);
                for (int i = 0; i < waves; i++) p.Curve(upper + (i + 1D / 3D) * step, height - swing, upper + (i + 2D / 3D) * step, height + swing, upper + (i + 1D) * step, height);
                p.Line(lower + waves * step, h - height);
                for (int i = waves - 1; i >= 0; i--) p.Curve(lower + (i + 2D / 3D) * step, h - height + swing, lower + (i + 1D / 3D) * step, h - height - swing, lower + i * step, h - height);
                return p.Close().Text(Math.Abs(shift), height * 2D, w - Math.Abs(shift), h - height * 2D);
            }
            case "mathplus" or "mathminus" or "mathmultiply" or "mathdivide" or "mathequal" or "mathnotequal":
                return DrawMath(name, p);
            default:
                return false;
        }
    }

    private static bool DrawMath(string name, OfficePresetPen p) {
        double w = p.W, h = p.H, s = p.Side, reach = 0.36745D * w, x1 = w / 2D - reach, x2 = w / 2D + reach, middle = h / 2D;
        switch (name) {
            case "mathplus": {
                double t = s * p.Share("adj1", 0.2352D, 0.7349D) / 2D, y1 = h * 0.13255D, y2 = h - y1, cx = w / 2D;
                return p.Polygon((x1, middle - t), (cx - t, middle - t), (cx - t, y1), (cx + t, y1), (cx + t, middle - t), (x2, middle - t), (x2, middle + t), (cx + t, middle + t),
                    (cx + t, y2), (cx - t, y2), (cx - t, middle + t), (x1, middle + t)).Text(x1, middle - t, x2, middle + t);
            }
            case "mathminus": {
                double t = h * p.Share("adj1", 0.2352D, 1D) / 2D;
                return p.Box(x1, middle - t, x2, middle + t).Text(x1, middle - t, x2, middle + t);
            }
            case "mathmultiply": {
                double t = s * p.Share("adj1", 0.2352D, 0.51965D) / 2D, length = Math.Sqrt(w * w + h * h), ux = w / length, uy = h / length, half = length * 0.51965D / 2D;
                double cx = w / 2D, inX = t / uy, inY = t / ux;
                (double, double) End(int sx, int sy, int side) => (cx + sx * (half * ux + side * t * uy), middle + sy * (half * uy - side * t * ux));
                return p.Polygon(End(-1, -1, 1), End(-1, -1, -1), (cx, middle - inY), End(1, -1, -1), End(1, -1, 1), (cx + inX, middle), End(1, 1, 1), End(1, 1, -1), (cx, middle + inY),
                    End(-1, 1, -1), End(-1, 1, 1), (cx - inX, middle)).Text(cx - half * ux, middle - half * uy, cx + half * ux, middle + half * uy);
            }
            case "mathdivide": {
                double t = h * p.Share("adj1", 0.2352D, 0.36745D) / 2D, gap = h * p.Share("adj2", 0.0588D), r = Math.Min(h * p.Share("adj3", 0.1176D), reach);
                return p.Box(x1, middle - t, x2, middle + t).Oval(w / 2D, middle - t - gap - r, r, r).Oval(w / 2D, middle + t + gap + r, r, r).Text(x1, middle - t, x2, middle + t);
            }
            default: {
                double t = h * p.Share("adj1", 0.2352D, 0.36745D), gap = h * p.Share(name == "mathequal" ? "adj2" : "adj3", 0.1176D) / 2D;
                if (name == "mathequal") return p.Box(x1, middle - gap - t, x2, middle - gap).Box(x1, middle + gap, x2, middle + gap + t).Text(x1, middle - gap - t, x2, middle + gap + t);
                double angle = (Math.Max(70D, Math.Min(110D, p.Angle("adj2", 110D))) - 90D) * Math.PI / 180D, slope = Math.Tan(angle), cos = Math.Cos(angle), sin = Math.Sin(angle), cx = w / 2D;
                double half = t / 2D / cos, end = (middle - t / 2D * Math.Abs(sin)) / cos;
                // The slash crosses both bars; its sides meet the edges of the bars at these widths.
                (double, double) On(double y, int side) => (cx + side * half - (y - middle) * slope, y);
                (double, double) Cut(int up, int side) => (cx + up * end * sin + side * t / 2D * cos, middle - up * end * cos + side * t / 2D * sin);
                double a = middle - gap - t, b = middle - gap, c = middle + gap, d = middle + gap + t;
                return p.Polygon((x1, a), On(a, -1), Cut(1, -1), Cut(1, 1), On(a, 1), (x2, a), (x2, b), On(b, 1), On(c, 1), (x2, c), (x2, d), On(d, 1), Cut(-1, 1), Cut(-1, -1), On(d, -1),
                    (x1, d), (x1, c), On(c, -1), On(b, -1), (x1, b)).Text(x1, a, x2, d);
            }
        }
    }

    /// <summary>A rectangle with four corners from the upper left, clockwise: rounded by a positive radius, cut off by a negative one.</summary>
    private static OfficePresetPen Corners(OfficePresetPen p, double upperLeft, double upperRight, double lowerRight, double lowerLeft) {
        double w = p.W, h = p.H, a = Math.Abs(upperLeft), b = Math.Abs(upperRight), c = Math.Abs(lowerRight), d = Math.Abs(lowerLeft);
        void Corner(double size, double x, double y, double start) {
            if (size > 0D) p.Arc(size, size, start, 90D); else if (size < 0D) p.Line(x, y);
        }
        p.Move(a, 0D);
        if (b < w - a) p.Line(w - b, 0D);
        Corner(upperRight, w, b, 270D);
        if (b + c < h) p.Line(w, h - c);
        Corner(lowerRight, w - c, h, 0D);
        if (c + d < w) p.Line(d, h);
        Corner(lowerLeft, 0D, h - d, 90D);
        if (a > 0D && a + d < h) p.Line(0D, a);
        if (upperLeft > 0D) Corner(upperLeft, a, 0D, 180D);
        return p.Close();
    }

    /// <summary>A regular polygon stretched to touch all sides of the frame.</summary>
    private static OfficePresetPen Regular(OfficePresetPen p, int sides, double start, string? width = null, string? height = null) =>
        p.Polygon(Stretch(p, Enumerable.Range(0, sides).Select(i => (start + 360D * i / sides, 1D)).ToArray(), 1, width, height));

    private static bool Star(OfficePresetPen p, int tips, double inner, string? width = null, string? height = null) {
        inner = p.Share("adj", inner, 0.5D) * 2D;
        (double X, double Y)[] points = Stretch(p, Enumerable.Range(0, tips * 2).Select(i => (-90D + 180D * i / tips, i % 2 == 0 ? 1D : inner)).ToArray(), 2, width, height);
        p.Polygon(points);
        if (tips == 5) return p.Text(points[7].X, points[9].Y, points[3].X, points[5].Y);
        return p.TextShares(0.5D - inner * 0.35355D, 0.5D - inner * 0.35355D, 0.5D + inner * 0.35355D, 0.5D + inner * 0.35355D);
    }

    /// <summary>
    /// Points on circles around the middle, stretched so that every <paramref name="every"/>-th one, the outer ones, fill the frame, unless
    /// the adjustments called <paramref name="width"/> and <paramref name="height"/> stretch them by another factor.
    /// </summary>
    private static (double X, double Y)[] Stretch(OfficePresetPen p, (double Angle, double Radius)[] polar, int every, string? width, string? height) {
        var points = polar.Select(point => (X: point.Radius * Math.Cos(point.Angle * Math.PI / 180D), Y: point.Radius * Math.Sin(point.Angle * Math.PI / 180D))).ToArray();
        var outer = points.Where((_, i) => i % every == 0).ToArray();
        double right = outer.Max(point => point.X), top = -outer.Min(point => point.Y), bottom = outer.Max(point => point.Y);
        double wide = 1D / right, tall = 2D / (top + bottom);
        if (width != null) wide = p.Share(width, wide);
        if (height != null) tall = p.Share(height, tall);
        // Shapes with a tip at the top only are measured from there, the others from the middle.
        double middle = top - bottom > 1e-9D ? tall * top : 1D;
        return points.Select(point => (p.W / 2D * (1D + wide * point.X), p.H / 2D * (middle + tall * point.Y))).ToArray();
    }

    private static void Quad(OfficePresetPen p, double fromX, double fromY, double x1, double y1, double x, double y) =>
        p.Curve(fromX + (x1 - fromX) * 2D / 3D, fromY + (y1 - fromY) * 2D / 3D, x + (x1 - x) * 2D / 3D, y + (y1 - y) * 2D / 3D, x, y);

    /// <summary>The angle on the circle an ellipse is stretched from that lies in the direction of an angle seen on the ellipse.</summary>
    private static double OnCircle(double angle, double width, double height) {
        double radians = angle * Math.PI / 180D;
        return Math.Atan2(Math.Sin(radians) * width, Math.Cos(radians) * height) * 180D / Math.PI;
    }

    private static double Sweep(double start, double end) {
        double sweep = (end - start) % 360D;
        return sweep <= 1e-9D ? sweep + 360D : sweep;
    }

    private static OfficePresetPen OnOval(OfficePresetPen p, double angle, double radiusX, double radiusY, bool move) {
        double x = p.W / 2D + radiusX * Math.Cos(angle * Math.PI / 180D), y = p.H / 2D + radiusY * Math.Sin(angle * Math.PI / 180D);
        return move ? p.Move(x, y) : p.Line(x, y);
    }

    /// <summary>The side of a drum: an upper edge bulging up and a lower one bulging down.</summary>
    private static void Drum(OfficePresetPen p, double lid) =>
        p.Move(0D, lid).Arc(p.W / 2D, lid, 180D, 180D).Line(p.W, p.H - lid).Arc(p.W / 2D, lid, 0D, 180D).Close();

    /// <summary>A brace from its lower open end to its upper one, with the tip at the given side and height.</summary>
    private static OfficePresetPen Brace(OfficePresetPen p, double open, double tip, double middle, double ry) {
        double rx = Math.Abs(open - tip) / 2D, turn = tip < open ? 90D : -90D, toward = tip < open ? 0D : 180D;
        return p.Move(open, p.H).Arc(rx, ry, 90D, turn).Line((open + tip) / 2D, middle + ry).Arc(rx, ry, toward, -turn).Arc(rx, ry, 90D, -turn)
            .Line((open + tip) / 2D, ry).Arc(rx, ry, toward + 180D, turn);
    }

    /// <summary>The bulges of a cloud, clockwise from the upper left: centre, radii, and where the outline passes to the next one, all as shares of the frame.</summary>
    private static readonly double[][] CloudBulges = {
        new[] { 0.244D, 0.31D, 0.155D, 0.22D, 0.327D, 0.115D }, new[] { 0.434D, 0.186D, 0.12D, 0.155D, 0.517D, 0.079D }, new[] { 0.61D, 0.135D, 0.1D, 0.135D, 0.69D, 0.052D },
        new[] { 0.775D, 0.155D, 0.114D, 0.155D, 0.8886D, 0.124D }, new[] { 0.847D, 0.291D, 0.131D, 0.175D, 0.966D, 0.349D }, new[] { 0.8735D, 0.489D, 0.1265D, 0.212D, 0.865D, 0.7D },
        new[] { 0.731D, 0.7D, 0.134D, 0.18D, 0.665D, 0.8525D }, new[] { 0.514D, 0.8D, 0.1535D, 0.2D, 0.381D, 0.91D }, new[] { 0.2875D, 0.734D, 0.171D, 0.21D, 0.136D, 0.8255D },
        new[] { 0.123D, 0.687D, 0.1014D, 0.137D, 0.051D, 0.588D }, new[] { 0.1045D, 0.475D, 0.1045D, 0.137D, 0.0886D, 0.3345D }
    };

    /// <summary>The short lines a cloud draws into itself: the bulge that continues, from where and up to which point.</summary>
    private static readonly double[][] CloudCreases = {
        new[] { 0D, 0.0886D, 0.3345D, 0.097D, 0.367D }, new[] { 0D, 0.327D, 0.115D, 0.353D, 0.151D }, new[] { 2D, 0.517D, 0.079D, 0.5125D, 0.1115D }, new[] { 3D, 0.69D, 0.052D, 0.673D, 0.092D },
        new[] { 4D, 0.966D, 0.349D, 0.934D, 0.419D }, new[] { 6D, 0.865D, 0.7D, 0.79D, 0.5306D }, new[] { 7D, 0.665D, 0.8525D, 0.667D, 0.806D }, new[] { 7D, 0.381D, 0.91D, 0.367D, 0.865D },
        new[] { 9D, 0.136D, 0.8255D, 0.16D, 0.809D }, new[] { 10D, 0.051D, 0.588D, 0.108D, 0.606D }
    };

    private static void Cloud(OfficePresetPen p) {
        void Bulge(double[] b, double fromX, double fromY, double toX, double toY, bool move, bool nearest) {
            double start = Math.Atan2((fromY - b[1]) / b[3], (fromX - b[0]) / b[2]) * 180D / Math.PI, sweep = Sweep(start, Math.Atan2((toY - b[1]) / b[3], (toX - b[0]) / b[2]) * 180D / Math.PI);
            if (nearest && sweep > 180D) sweep -= 360D;
            double x = p.W * (b[0] + b[2] * Math.Cos(start * Math.PI / 180D)), y = p.H * (b[1] + b[3] * Math.Sin(start * Math.PI / 180D));
            (move ? p.Move(x, y) : p.Line(x, y)).Arc(b[2] * p.W, b[3] * p.H, start, sweep);
        }
        p.Part();
        for (int i = 0; i < CloudBulges.Length; i++) {
            double[] previous = CloudBulges[(i + CloudBulges.Length - 1) % CloudBulges.Length], bulge = CloudBulges[i];
            Bulge(bulge, previous[4], previous[5], bulge[4], bulge[5], move: i == 0, nearest: false);
        }
        p.Close().Part(OfficePresetPartFill.None);
        foreach (double[] crease in CloudCreases) Bulge(CloudBulges[(int)crease[0]], crease[1], crease[2], crease[3], crease[4], move: true, nearest: true);
    }
}
