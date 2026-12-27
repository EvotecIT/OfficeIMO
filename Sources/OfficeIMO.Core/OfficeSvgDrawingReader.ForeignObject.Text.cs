using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private const string SvgHtmlNamespace = "http://www.w3.org/1999/xhtml";

    /// <summary>
    /// Draws the HTML labels that diagram tools put into foreignObject when the caller has no HTML renderer.
    /// It covers blocks, centring flex boxes, wrapped lines, fonts, colours and backgrounds. Content it has no layout for is reported.
    /// </summary>
    private static void AddForeignObjectText(
        XElement element,
        OfficeDrawing drawing,
        SvgPaintContext style,
        SvgElementReferenceRegistry references,
        OfficeTransform transform,
        double viewX,
        double viewY,
        int maximumElements,
        ref int visited,
        ref int unsupported) {
        if (!TryViewportLength(element, "width", drawing.Width, out double width) || width <= 0D ||
            !TryViewportLength(element, "height", drawing.Height, out double height) || height <= 0D) return;
        style.SetStroke(default);
        style.SetFill(new SvgResolvedPaint(style.Color));
        // The opacity of SVG paint does not reach HTML text.
        style.FillOpacity = 1D;
        style.TextDecoration = SvgTextDecorationLine.None;
        style.WritingMode = SvgWritingMode.HorizontalTb;
        style.TextAnchor = "start";
        var layout = new SvgHtmlLayout(references, drawing.Fonts, maximumElements - visited);
        SvgHtmlBox box = layout.CreateRoot(element, style, width);
        visited += layout.Elements;
        unsupported += layout.Unsupported;
        double x = ReadViewportCoordinate(element, "x", viewX, drawing.Width), y = ReadViewportCoordinate(element, "y", viewY, drawing.Height);
        layout.Place(box, 0D, 0D, width);
        OfficeDrawing target = drawing;
        OfficeTransform placement = OfficeTransform.Translate(x, y).Then(transform);
        bool leaves = layout.Paints.Any(paint => paint.Leaves(width, height)), visible = IsSvgOverflowVisible(element);
        bool clipped = !visible && leaves;
        if (clipped) {
            if (!references.TryChargeEffectSurfaces(drawing.Width, drawing.Height, hasSoftMask: false)) {
                unsupported++;
                return;
            }
            target = new OfficeDrawing(width, height);
            target.Fonts.AddRange(drawing.Fonts);
            transform = OfficeTransform.Identity;
            x = y = 0D;
        }
        OfficeDrawing area = target;
        OfficeTransform areaTransform = transform;
        double areaX = x, areaY = y;
        (double Left, double Top, double Right, double Bottom)? clip = null;
        void EndClip() {
            if (clip is not { } box) return;
            OfficeClipPath edge = OfficeClipPath.Rectangle(target.Width, target.Height);
            OfficeTransform position = OfficeTransform.Translate(areaX + box.Left, areaY + box.Top).Then(areaTransform);
            if (position == OfficeTransform.Translate(position.OffsetX, position.OffsetY)) {
                area.AddClippedDrawingForRendering(target, position.OffsetX, position.OffsetY, edge, 0D, 0D);
            } else {
                var cut = new OfficeDrawing(target.Width, target.Height);
                cut.AddClippedDrawing(target, 0D, 0D, edge);
                area.AddEffectDrawing(cut, position);
            }
            clip = null;
        }
        foreach (SvgHtmlPaint paint in layout.Paints) {
            if (clip != paint.Clip) {
                EndClip();
                (target, transform, x, y) = (area, areaTransform, areaX, areaY);
                if (paint.Clip is { } inside) {
                    // Nothing is left of the paint.
                    if (inside.Right <= inside.Left || inside.Bottom <= inside.Top) continue;
                    if (!references.TryChargeEffectSurfaces(inside.Right - inside.Left, inside.Bottom - inside.Top, hasSoftMask: false)) {
                        unsupported++;
                        return;
                    }
                    clip = inside;
                    target = new OfficeDrawing(inside.Right - inside.Left, inside.Bottom - inside.Top);
                    target.Fonts.AddRange(drawing.Fonts);
                    (transform, x, y) = (OfficeTransform.Identity, -inside.Left, -inside.Top);
                }
            }
            if (paint.Text == null) {
                OfficeShape shape = OfficeShape.Rectangle(paint.Width, paint.Height);
                shape.FillColor = paint.Fill;
                shape.StrokeColor = paint.Border;
                shape.StrokeWidth = paint.BorderWidth;
                shape.FillOpacity = style.Opacity;
                shape.StrokeOpacity = style.Opacity;
                var positioned = new OfficeDrawingShape(shape, x + paint.X, y + paint.Y);
                ApplyTransform(positioned, transform);
                target.AddShapeForClippedRendering(positioned.Shape, positioned.X, positioned.Y);
                continue;
            }
            SvgPaintContext text = paint.Style;
            references.FontTextUsageObserver?.Invoke(paint.Text, text.FontFamily, text.FontFace);
            var run = new SvgTextRun(paint.Text, x + paint.X, y + paint.Y, paint.Width, text.FontSize, 0, "start", text, transform, fontProgram: null);
            int commands = 0;
            bool limit = false;
            AddTextRun(target, run, null!, references, viewX, viewY, maximumElements, OfficeSvgDrawingReaderOptions.MaxAllowedViewportDimension,
                OfficeSvgDrawingReaderOptions.MaxAllowedViewportPixels, 0, ref visited, ref commands, ref limit, ref unsupported);
        }
        EndClip();
        if (!clipped) return;
        var layer = new OfficeDrawing(width, height);
        layer.AddClippedDrawing(area, 0D, 0D, OfficeClipPath.Rectangle(width, height));
        drawing.AddEffectDrawing(layer, placement);
    }

    /// <summary>Writes the winning style sheet declarations of an HTML element into its style attribute, unless that needs more work than is left.</summary>
    private static bool ApplySvgHtmlRules(XElement element, XElement selectorElement, IReadOnlyList<SvgCssRule> rules, XNamespace svgNamespace,
        ref long remainingMatchWork, ref long remainingCharacters) {
        if (rules.Count == 0) return true;
        bool exceeded = remainingMatchWork <= 0L;
        if (exceeded) return false;
        var winners = new Dictionary<string, SvgCssWinner>(StringComparer.Ordinal);
        foreach (SvgCssRule rule in rules) {
            if (!MatchesSvgSelector(selectorElement, rule.Parts, svgNamespace, ref remainingMatchWork, ref exceeded)) {
                if (exceeded) return false;
                continue;
            }
            foreach (SvgCssDeclaration declaration in rule.Declarations) SetSvgCssWinner(winners, declaration, rule.Specificity, rule.Order);
        }
        if (winners.Count == 0) return true;
        int order = rules.Count + 1;
        foreach (SvgCssDeclaration declaration in ParseSvgCssDeclarations(element.Attribute("style")?.Value)) {
            SetSvgCssWinner(winners, declaration, SvgCssSpecificity.Inline, order++);
        }
        var css = new StringBuilder();
        foreach (KeyValuePair<string, SvgCssWinner> winner in winners.OrderBy(item => item.Value.Order)) {
            if (!TryConsumeSvgComputedCssCharacters(winner.Key, winner.Value.Value, ref remainingCharacters)) return false;
            if (css.Length > 0) css.Append(';');
            css.Append(winner.Key).Append(':').Append(winner.Value.Value);
        }
        element.SetAttributeValue("style", css.ToString());
        return true;
    }

    private struct SvgHtmlStyle {
        internal SvgPaintContext Paint;
        internal double Align;
        /// <summary>A factor of the font size, a negative number for a length, or zero for the font's own height.</summary>
        internal double LineHeight;
        internal bool NoWrap;
        internal bool Preserve;
        /// <summary>An opacity of zero, which descendants cannot undo.</summary>
        internal bool Transparent;
        /// <summary>A visibility other than visible, which descendants can undo.</summary>
        internal bool Invisible;
        /// <summary>Whether the content only keeps its place.</summary>
        internal readonly bool Hidden => Transparent || Invisible;
        internal double Shift;
    }

    private sealed class SvgHtmlPaint {
        internal string? Text;
        internal SvgPaintContext Style;
        internal double X, Y, Width, Height, BorderWidth;
        internal OfficeColor? Fill, Border;
        /// <summary>The area of the boxes around the paint that hide what leaves them, if it does.</summary>
        internal (double Left, double Top, double Right, double Bottom)? Clip;

        internal bool Leaves(double width, double height) => Leaves(0D, 0D, width, height);

        internal bool Leaves(double left, double upper, double right, double lower) {
            const double Tolerance = 0.5D;
            double top = Text == null ? Y : Y - Style.FontSize * 0.75D, bottom = Text == null ? Y + Height : Y + Style.FontSize * 0.25D;
            return X < left - Tolerance || top < upper - Tolerance || X + Width > right + Tolerance || bottom > lower + Tolerance;
        }
    }

    private sealed class SvgHtmlBox {
        internal double Width, Height, NaturalWidth;
        internal double MarginLeft, MarginTop, MarginRight, MarginBottom;
        internal double PadLeft, PadTop, PadRight, PadBottom;
        internal bool Fill, AutoMargins, Flex, FlexColumn, Stretch, Clips, Hidden;
        internal double Align, Justify, Cross;
        internal double Baseline;
        internal OfficeColor? Background, Border;
        internal double BorderWidth;
        internal readonly List<(double Y, SvgHtmlBox? Box, SvgHtmlLine? Line)> Items = new List<(double Y, SvgHtmlBox? Box, SvgHtmlLine? Line)>();
    }

    private sealed class SvgHtmlLine {
        internal double Width, Height, Baseline;
        internal readonly List<SvgHtmlFragment> Fragments = new List<SvgHtmlFragment>();
    }

    private sealed class SvgHtmlFragment {
        internal double X, Width, Ascent, Descent;
        internal bool SpaceBefore, BreakBefore;
        internal string Text = string.Empty;
        internal SvgHtmlStyle Style;
        internal SvgHtmlBox? Box;
        internal bool LineBreak;
    }

    private sealed class SvgHtmlLayout {
        private const int MaximumDepth = 48;
        private const int MaximumFragments = 16384;
        private readonly SvgElementReferenceRegistry _references;
        private readonly OfficeFontFaceCollection _fonts;
        private readonly int _maximumElements;
        private readonly Dictionary<(string Family, OfficeFontFaceDescriptor Face, double Size), (double Ascent, double Height, double Space)> _metrics =
            new Dictionary<(string Family, OfficeFontFaceDescriptor Face, double Size), (double Ascent, double Height, double Space)>();
        private int _fragments;
        /// <summary>The area of the boxes around the current one that hide what leaves them.</summary>
        private (double Left, double Top, double Right, double Bottom)? _clip;

        internal SvgHtmlLayout(SvgElementReferenceRegistry references, OfficeFontFaceCollection fonts, int maximumElements) {
            _references = references;
            _fonts = fonts;
            _maximumElements = maximumElements;
        }

        internal int Elements { get; private set; }
        internal int Unsupported { get; private set; }
        internal List<SvgHtmlPaint> Paints { get; } = new List<SvgHtmlPaint>();

        internal SvgHtmlBox CreateRoot(XElement foreignObject, SvgPaintContext paint, double width) {
            var style = new SvgHtmlStyle { Paint = paint };
            var declarations = ReadDeclarations(foreignObject);
            // The paint already has the size, and a relative one must not count twice.
            declarations.Remove("font-size");
            ApplyTextStyle(declarations, ref style);
            var box = new SvgHtmlBox { Fill = true };
            FillBlock(box, foreignObject, style, width, 0);
            return box;
        }

        private static Dictionary<string, string> ReadDeclarations(XElement element) {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            HashSet<string>? important = null;
            foreach (SvgCssDeclaration declaration in ParseSvgCssDeclarations(element.Attribute("style")?.Value)) {
                if (declaration.Important) (important ??= new HashSet<string>(StringComparer.OrdinalIgnoreCase)).Add(declaration.Name);
                else if (important?.Contains(declaration.Name) == true) continue;
                result[declaration.Name] = declaration.Value;
            }
            return result;
        }

        private void ApplyTextStyle(Dictionary<string, string> css, ref SvgHtmlStyle style) {
            int ignored = 0;
            SvgPaintContext paint = style.Paint;
            paint.InheritedFontSize = paint.FontSize;
            foreach (string name in new[] { "color", "font-family", "font-style", "font-weight", "font-stretch", "letter-spacing" }) {
                if (css.TryGetValue(name, out string? value)) ApplyProperty(name, value, null!, ref paint, ref ignored);
            }
            if (css.TryGetValue("font-size", out string? size)) {
                if (TryHtmlLength(size, paint.InheritedFontSize, paint.InheritedFontSize, out double zero) && zero == 0D) paint.FontSize = 0D;
                else ApplyProperty("font-size", size, null!, ref paint, ref ignored);
            }
            // Lines are measured and drawn without the extra space.
            paint.LetterSpacing = paint.LetterSpacing.Resolve(paint.FontSize);
            if (paint.LetterSpacing.Value != 0D && css.ContainsKey("letter-spacing")) Unsupported++;
            if (css.TryGetValue("text-decoration", out string? decoration)) {
                paint.InheritedTextDecoration = paint.TextDecoration;
                TryApplySvgTextDecoration(decoration, ref paint);
            }
            paint.SetFill(new SvgResolvedPaint(paint.Color));
            style.Paint = paint;
            if (css.TryGetValue("opacity", out string? opacity) && TryTextPositionLength(opacity, 1D, 1D, out double alpha, out _)) {
                if (alpha <= 0D) style.Transparent = true;
                else if (alpha < 1D && !style.Hidden) Unsupported++;
            }
            string visibility = Read(css, "visibility");
            if (visibility is "hidden" or "collapse") style.Invisible = true;
            else if (visibility is "visible" or "initial") style.Invisible = false;
            if (css.TryGetValue("text-align", out string? align)) {
                style.Align = align.Trim().ToLowerInvariant() switch { "center" or "-webkit-center" => 0.5D, "right" or "end" => 1D, "inherit" => style.Align, _ => 0D };
            }
            if (css.TryGetValue("line-height", out string? lineHeight)) {
                string value = lineHeight.Trim();
                if (value.Equals("normal", StringComparison.OrdinalIgnoreCase)) style.LineHeight = 0D;
                else if (OfficeCssNumber.TryParse(value, out double factor)) style.LineHeight = Math.Max(0.0001D, factor);
                else if (TryHtmlLength(value, paint.FontSize, paint.FontSize, out double length)) style.LineHeight = -Math.Max(0.0001D, length);
            }
            if (css.TryGetValue("white-space", out string? space)) {
                string value = space.Trim().ToLowerInvariant();
                if (value != "inherit") {
                    style.NoWrap = value is "nowrap" or "pre";
                    style.Preserve = value is "pre" or "pre-wrap" or "break-spaces";
                }
            }
        }

        internal static bool TryHtmlLength(string? value, double fontSize, double reference, out double result) {
            result = 0D;
            if (string.IsNullOrWhiteSpace(value)) return false;
            string text = value!.Trim();
            if (text.EndsWith("rem", StringComparison.OrdinalIgnoreCase)) return OfficeCssNumber.TryParse(text.Substring(0, text.Length - 3), out result) && Finite(result *= 16D);
            return TryTextPositionLength(text, reference, fontSize, out result, out _) && Finite(result);
        }

        private static bool Finite(double value) => !double.IsNaN(value) && Math.Abs(value) < 1_000_000D;

        private static bool IsNotDrawn(XElement element) => element.Name.LocalName.ToLowerInvariant() is "style" or "script" or "head" or "title" or "meta" or "link" or
            "template" or "noscript" or "datalist" or "param";

        private static bool IsInline(string name) => name is "span" or "b" or "strong" or "i" or "em" or "font" or "a" or "u" or "s" or "strike" or "del" or
            "code" or "kbd" or "samp" or "tt" or "sub" or "sup" or "small" or "big" or "label" or "mark" or "cite" or "abbr" or "q" or "var" or "ins" or "time";

        private void ApplyElementDefaults(XElement element, string name, ref SvgHtmlStyle style, Dictionary<string, string> css) {
            void Default(string property, string value) {
                if (!css.ContainsKey(property)) css[property] = value;
            }
            switch (name) {
                case "b": case "strong": case "th": Default("font-weight", "bold"); if (name == "th") Default("text-align", "center"); break;
                case "i": case "em": case "cite": case "var": Default("font-style", "italic"); break;
                case "u": case "ins": Default("text-decoration", "underline"); break;
                case "s": case "strike": case "del": Default("text-decoration", "line-through"); break;
                case "code": case "kbd": case "samp": case "tt": Default("font-family", "monospace"); Default("font-size", "0.8125em"); break;
                case "pre": Default("font-family", "monospace"); Default("font-size", "0.8125em"); Default("white-space", "pre"); Default("margin", "1em 0"); break;
                case "small": Default("font-size", "smaller"); break;
                case "big": Default("font-size", "larger"); break;
                case "sub": Default("font-size", "smaller"); style.Shift += style.Paint.FontSize * 0.2D; break;
                case "sup": Default("font-size", "smaller"); style.Shift -= style.Paint.FontSize * 0.35D; break;
                case "p": Default("margin", "1em 0"); break;
                case "ul": case "ol": Default("margin", "1em 0"); Default("padding-left", "40px"); break;
                case "h1": Default("font-size", "2em"); Default("font-weight", "bold"); Default("margin", "0.67em 0"); break;
                case "h2": Default("font-size", "1.5em"); Default("font-weight", "bold"); Default("margin", "0.83em 0"); break;
                case "h3": Default("font-size", "1.17em"); Default("font-weight", "bold"); Default("margin", "1em 0"); break;
                case "h4": case "h5": case "h6": Default("font-weight", "bold"); Default("margin", "1.33em 0"); break;
                case "center": Default("text-align", "center"); break;
                case "tr": Default("display", "flex"); break;
                case "td": Default("padding", "1px"); break;
                case "hr": Default("height", "1px"); Default("margin", "0.5em 0"); Default("background-color", "gray"); break;
                case "a": if (element.Attribute("href") != null) { Default("color", "#0000ee"); Default("text-decoration", "underline"); } break;
                case "font":
                    if (element.Attribute("color")?.Value is string color) Default("color", color);
                    if (element.Attribute("face")?.Value is string face) Default("font-family", face);
                    if (element.Attribute("size")?.Value is string size) Default("font-size", size.Trim() switch {
                        "1" => "10px", "2" => "13px", "4" => "18px", "5" => "24px", "6" => "32px", "7" => "48px", _ => "16px" });
                    break;
            }
            if (element.Attribute("align")?.Value is string align) Default("text-align", align);
        }

        /// <summary>Lays out the box content for the width it may use. The final width and alignment follow in <see cref="Place"/>.</summary>
        private SvgHtmlBox? CreateBox(XElement element, SvgHtmlStyle inherited, double available, bool shrink, int depth) {
            string name = element.Name.LocalName.ToLowerInvariant();
            Dictionary<string, string> css = ReadDeclarations(element);
            SvgHtmlStyle style = inherited;
            ApplyElementDefaults(element, name, ref style, css);
            string display = Read(css, "display");
            if (display == "none") return null;
            if (HasUnknownLayout(name, display, css)) Unsupported++;
            if (Read(css, "position") is "absolute" or "fixed") return null;
            ApplyTextStyle(css, ref style);
            if (HasUndrawnPaint(element, css, style)) Unsupported++;
            double fontSize = style.Paint.FontSize;
            var box = new SvgHtmlBox { Hidden = style.Hidden };
            ReadEdges(css, "margin", fontSize, available, ref box.MarginTop, ref box.MarginRight, ref box.MarginBottom, ref box.MarginLeft, out box.AutoMargins);
            ReadEdges(css, "padding", fontSize, available, ref box.PadTop, ref box.PadRight, ref box.PadBottom, ref box.PadLeft, out _);
            if (TryReadBackground(css, style, out OfficeColor fill)) box.Background = fill;
            if (css.TryGetValue("border", out string? border)) ReadBorder(border, box);
            box.PadLeft += box.BorderWidth; box.PadRight += box.BorderWidth; box.PadTop += box.BorderWidth; box.PadBottom += box.BorderWidth;
            bool borderBox = Read(css, "box-sizing") == "border-box";
            double padding = box.PadLeft + box.PadRight;
            shrink |= display is "inline-block" or "inline-flex" or "table-cell" or "inline-table" or "table" or "inline";
            double limit = available - box.MarginLeft - box.MarginRight;
            string authoredWidth = Read(css, "width");
            bool hasWidth = TryHtmlLength(authoredWidth, fontSize, available, out double width) && width >= 0D;
            if (authoredWidth is "max-content" or "fit-content") shrink = true;
            if (TryHtmlLength(Read(css, "max-width"), fontSize, available, out double maximum) && maximum >= 0D) {
                limit = Math.Min(limit, maximum + (borderBox ? 0D : padding));
                if (hasWidth) width = Math.Min(width, maximum);
                else if (!shrink && limit < available) { hasWidth = true; width = borderBox ? limit : limit - padding; }
            }
            if (!TryHtmlLength(Read(css, "min-width"), fontSize, available, out double least)) least = 0D;
            if (hasWidth) width = Math.Max(width, least);
            double inner = Math.Max(0D, hasWidth ? (borderBox ? width - padding : width) : limit - padding);
            box.Flex = display is "flex" or "inline-flex";
            box.FlexColumn = box.Flex && Read(css, "flex-direction").StartsWith("column", StringComparison.Ordinal);
            box.Stretch = box.FlexColumn && Read(css, "align-items") is "" or "normal" or "stretch";
            box.Clips = Read(css, "overflow") is not ("" or "visible") || Read(css, "overflow-x") is not ("" or "visible") || Read(css, "overflow-y") is not ("" or "visible");
            box.Cross = Position(Read(css, "align-items"));
            box.Justify = Position(Read(css, "justify-content"));
            if (box.Flex) FillFlex(box, element, style, inner, depth);
            else FillBlock(box, element, style, inner, depth, name == "li" ? "\u2022" : null);
            box.NaturalWidth = hasWidth ? inner + padding : Math.Max(box.NaturalWidth + padding, least + (borderBox ? 0D : padding));
            box.Fill = !shrink && !hasWidth;
            box.Width = box.NaturalWidth;
            double contentHeight = box.Height;
            if (TryHtmlLength(Read(css, "height"), fontSize, 0D, out double height) && !Read(css, "height").EndsWith("%", StringComparison.Ordinal)) {
                box.Height = Math.Max(0D, borderBox ? height - box.PadTop - box.PadBottom : height);
            }
            double edges = borderBox ? box.PadTop + box.PadBottom : 0D;
            if (TryHtmlLength(Read(css, "max-height"), fontSize, 0D, out double most) && most >= 0D && !Read(css, "max-height").EndsWith("%", StringComparison.Ordinal)) {
                box.Height = Math.Min(box.Height, Math.Max(0D, most - edges));
            }
            if (TryHtmlLength(Read(css, "min-height"), fontSize, 0D, out double minimum)) box.Height = Math.Max(box.Height, minimum - edges);
            if (box.Flex) AlignFlex(box, contentHeight);
            box.Height += box.PadTop + box.PadBottom;
            box.Baseline += box.PadTop;
            return box;
        }

        /// <summary>Whether a box needs content or a layout that is not drawn here.</summary>
        private static bool HasUnknownLayout(string name, string display, Dictionary<string, string> css) =>
            name is "table" or "img" or "picture" or "svg" or "canvas" or "video" or "audio" or "iframe" or "object" or "embed" or
                "input" or "textarea" or "select" or "button" or "progress" or "meter" or "math" or "details" or "fieldset" ||
            display.EndsWith("grid", StringComparison.Ordinal) || Read(css, "position") is "absolute" or "fixed" ||
            Read(css, "float") is "left" or "right" || HasAny(css, UnknownLayoutStyles);

        /// <summary>Whether a box looks different in a way that is not drawn here. Content that stays hidden does not.</summary>
        private static bool HasUndrawnPaint(XElement element, Dictionary<string, string> css, SvgHtmlStyle style) {
            if (style.Transparent) return false;
            if (!style.Invisible && (HasPicture(Read(css, "background")) || HasPicture(Read(css, "background-image")) ||
                HasAny(css, "box-shadow") ||
                Read(css, "border").Split(' ').Any(part => part is "dashed" or "dotted" or "double" or "groove" or "ridge" or "inset" or "outset") ||
                Read(css, "border-radius") is not ("" or "0" or "0px") && (css.ContainsKey("background-color") || css.ContainsKey("border")))) return true;
            // These also change the content, which can be visible inside a hidden box.
            return HasAny(css, "transform", "text-shadow", "filter", "clip-path", "mask") && (!style.Invisible || element.Descendants().Any(child =>
                (child.Attribute("style")?.Value ?? string.Empty).IndexOf("visibility", StringComparison.OrdinalIgnoreCase) >= 0));
        }

        private static readonly string[] UnknownLayoutStyles = {
            "text-transform", "text-indent", "word-spacing", "border-top", "border-right", "border-bottom", "border-left", "gap", "column-count"
        };

        private static bool HasAny(Dictionary<string, string> css, params string[] properties) =>
            properties.Any(property => Read(css, property) is not ("" or "0" or "0px" or "none" or "normal" or "initial" or "inherit" or "unset"));

        private static bool TryReadBackground(Dictionary<string, string> css, SvgHtmlStyle style, out OfficeColor fill) {
            fill = style.Paint.Color;
            string value = Read(css, "background-color");
            return value.Length > 0 && (value == "currentcolor" || OfficeColor.TryParse(value, OfficeColorSyntax.Css, out fill)) && fill.A > 0;
        }

        private static bool HasPicture(string background) =>
            background.IndexOf("url(", StringComparison.Ordinal) >= 0 || background.IndexOf("gradient(", StringComparison.Ordinal) >= 0;

        private static string Read(Dictionary<string, string> css, string name) => css.TryGetValue(name, out string? value) ? value.Trim().ToLowerInvariant() : string.Empty;

        private static double Position(string value) =>
            value.EndsWith("center", StringComparison.Ordinal) || value.StartsWith("space-around", StringComparison.Ordinal) ? 0.5D
            : value.EndsWith("end", StringComparison.Ordinal) || value.EndsWith("right", StringComparison.Ordinal) ? 1D : 0D;

        private static void ReadBorder(string value, SvgHtmlBox box) {
            OfficeColor color = OfficeColor.Black;
            double width = 0D;
            foreach (string token in SplitSvgCssTopLevel(value, ' ')) {
                string part = token.Trim();
                if (part is "none" or "hidden") return;
                if (TryHtmlLength(part, 16D, 0D, out double length)) width = length;
                else if (OfficeColor.TryParse(part, OfficeColorSyntax.Css, out OfficeColor parsed)) color = parsed;
            }
            if (width <= 0D || color.A == 0) return;
            box.Border = color;
            box.BorderWidth = width;
        }

        private static void ReadEdges(Dictionary<string, string> css, string name, double fontSize, double reference,
            ref double top, ref double right, ref double bottom, ref double left, out bool auto) {
            auto = false;
            if (css.TryGetValue(name, out string? shorthand)) {
                string[] parts = shorthand.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                double Edge(int index) => index < parts.Length && TryHtmlLength(parts[index], fontSize, reference, out double length) ? length : 0D;
                if (parts.Length is >= 1 and <= 4) {
                    top = Edge(0);
                    right = Edge(parts.Length > 1 ? 1 : 0);
                    bottom = Edge(parts.Length > 2 ? 2 : 0);
                    left = Edge(parts.Length > 3 ? 3 : parts.Length > 1 ? 1 : 0);
                    auto = parts.Length > 1 && parts[1].Equals("auto", StringComparison.OrdinalIgnoreCase);
                }
            }
            if (TryHtmlLength(Read(css, name + "-top"), fontSize, reference, out double value)) top = value;
            if (TryHtmlLength(Read(css, name + "-right"), fontSize, reference, out value)) right = value;
            if (TryHtmlLength(Read(css, name + "-bottom"), fontSize, reference, out value)) bottom = value;
            if (TryHtmlLength(Read(css, name + "-left"), fontSize, reference, out value)) left = value;
        }

        private bool Enter(int depth) {
            _references.CancellationToken.ThrowIfCancellationRequested();
            if (depth <= MaximumDepth && Elements < _maximumElements) {
                Elements++;
                return true;
            }
            Unsupported++;
            return false;
        }

        private void FillFlex(SvgHtmlBox box, XElement element, SvgHtmlStyle style, double available, int depth) {
            double main = 0D, cross = 0D;
            foreach (XNode node in element.Nodes()) {
                SvgHtmlBox? item = null;
                if (node is XElement child && child.Name.NamespaceName == SvgHtmlNamespace) {
                    if (!IsNotDrawn(child) && Enter(depth + 1)) item = CreateBox(child, style, available, shrink: !box.Stretch, depth + 1);
                } else if (node is XText text && !string.IsNullOrWhiteSpace(text.Value)) {
                    item = new SvgHtmlBox { Fill = box.Stretch };
                    FillBlock(item, new XElement(element.Name, new XText(text)), style, available, depth);
                    item.Width = item.NaturalWidth;
                }
                if (item == null) continue;
                box.Items.Add((main, item, null));
                double outerWidth = item.Width + item.MarginLeft + item.MarginRight, outerHeight = item.Height + item.MarginTop + item.MarginBottom;
                main += box.FlexColumn ? outerHeight : outerWidth;
                cross = Math.Max(cross, box.FlexColumn ? outerWidth : outerHeight);
            }
            box.NaturalWidth = box.FlexColumn ? cross : main;
            box.Height = box.FlexColumn ? main : cross;
            if (box.Items.Count > 0) box.Baseline = box.Items[0].Box!.Baseline;
        }

        /// <summary>Moves flex items along the vertical axis. They may leave a box that is lower than they are.</summary>
        private static void AlignFlex(SvgHtmlBox box, double contentHeight) {
            if (!box.FlexColumn) return;
            double offset = (box.Height - contentHeight) * box.Justify;
            for (int index = 0; index < box.Items.Count; index++) box.Items[index] = (box.Items[index].Y + offset, box.Items[index].Box, null);
        }

        private void FillBlock(SvgHtmlBox box, XElement element, SvgHtmlStyle style, double available, int depth, string? marker = null) {
            box.Align = style.Align;
            var inline = new List<SvgHtmlFragment>();
            double y = 0D, previousMargin = 0D;
            bool pendingSpace = false;
            if (marker != null) AddText(marker + " ", style, inline, ref pendingSpace);
            void Flush() {
                if (inline.Count > 0) {
                    y += previousMargin;
                    previousMargin = 0D;
                    foreach (SvgHtmlLine line in BreakLines(inline, style, available)) {
                        box.Items.Add((y, null, line));
                        box.Baseline = y + line.Baseline;
                        y += line.Height;
                        box.NaturalWidth = Math.Max(box.NaturalWidth, line.Width);
                    }
                    inline.Clear();
                }
                pendingSpace = false;
            }
            foreach (XNode node in element.Nodes()) {
                if (node is XText text) {
                    AddText(text.Value, style, inline, ref pendingSpace);
                    continue;
                }
                if (node is not XElement child) continue;
                if (child.Name.NamespaceName != SvgHtmlNamespace) {
                    Unsupported++;
                    continue;
                }
                if (IsNotDrawn(child)) continue;
                if (IsInlineLevel(child)) {
                    AddInline(child, style, inline, available, depth + 1, ref pendingSpace);
                    continue;
                }
                if (!Enter(depth + 1)) break;
                SvgHtmlBox? block = CreateBox(child, style, available, shrink: false, depth + 1);
                if (block == null) continue;
                Flush();
                y += Math.Max(previousMargin, block.MarginTop);
                previousMargin = block.MarginBottom;
                box.Items.Add((y, block, null));
                box.Baseline = y + block.Baseline;
                y += block.Height;
                box.NaturalWidth = Math.Max(box.NaturalWidth, block.NaturalWidth + block.MarginLeft + block.MarginRight);
            }
            double lastMargin = previousMargin;
            Flush();
            box.Height = y + (inline.Count == 0 ? previousMargin : lastMargin);
        }

        private static bool IsInlineLevel(XElement element) {
            string name = element.Name.LocalName.ToLowerInvariant();
            string display = Read(ReadDeclarations(element), "display");
            if (name == "br" || display.StartsWith("inline", StringComparison.Ordinal)) return true;
            if (!IsInline(name) || display is not ("" or "contents" or "none" or "inherit" or "initial")) return display == "none";
            // Blocks inside an inline element put it on lines of its own.
            return !element.HasElements || !element.Descendants().Any(child => child.Name.NamespaceName == SvgHtmlNamespace &&
                child.Name.LocalName.ToLowerInvariant() is "div" or "p" or "ul" or "ol" or "li" or "table" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6" or "pre" or "hr" &&
                (child.Attribute("style")?.Value ?? string.Empty).IndexOf("inline", StringComparison.OrdinalIgnoreCase) < 0);
        }

        private void AddInline(XElement element, SvgHtmlStyle inherited, List<SvgHtmlFragment> inline, double available, int depth, ref bool pendingSpace) {
            if (IsNotDrawn(element) || !Enter(depth)) return;
            string name = element.Name.LocalName.ToLowerInvariant();
            Dictionary<string, string> css = ReadDeclarations(element);
            string display = Read(css, "display");
            if (display == "none") return;
            if (name == "br") {
                inline.Add(new SvgHtmlFragment { LineBreak = true, Style = inherited });
                pendingSpace = false;
                return;
            }
            if (!display.StartsWith("inline-", StringComparison.Ordinal) && HasUnknownLayout(name, display, css)) Unsupported++;
            if (display is "inline-block" or "inline-flex" or "inline-table") {
                SvgHtmlBox? box = CreateBox(element, inherited, available, shrink: true, depth);
                if (box == null) return;
                inline.Add(new SvgHtmlFragment {
                    Box = box, Style = inherited, SpaceBefore = pendingSpace, BreakBefore = true,
                    Width = box.Width + box.MarginLeft + box.MarginRight,
                    Ascent = box.Baseline + box.MarginTop, Descent = box.Height - box.Baseline + box.MarginBottom
                });
                pendingSpace = false;
                return;
            }
            SvgHtmlStyle style = inherited;
            ApplyElementDefaults(element, name, ref style, css);
            ApplyTextStyle(css, ref style);
            if (HasUndrawnPaint(element, css, style)) Unsupported++;
            if (css.TryGetValue("border", out string? border)) {
                // Borders are drawn around boxes, not around parts of a line.
                var edge = new SvgHtmlBox();
                ReadBorder(border, edge);
                if (edge.Border.HasValue) Unsupported++;
            }
            int first = inline.Count;
            foreach (XNode node in element.Nodes()) {
                if (node is XText text) AddText(text.Value, style, inline, ref pendingSpace);
                else if (node is XElement child && child.Name.NamespaceName == SvgHtmlNamespace) AddInline(child, style, inline, available, depth + 1, ref pendingSpace);
                else if (node is XElement) Unsupported++;
            }
            if (TryReadBackground(css, style, out OfficeColor fill)) {
                for (int index = first; index < inline.Count; index++) {
                    if (inline[index].Box != null || inline[index].LineBreak) continue;
                    inline[index].Box = new SvgHtmlBox { Background = fill };
                }
            }
        }

        private void AddText(string text, SvgHtmlStyle style, List<SvgHtmlFragment> inline, ref bool pendingSpace) {
            if (!_references.TryChargeTextCharacters(text.Length)) {
                Unsupported++;
                return;
            }
            if (style.Paint.FontSize <= 0D) return;
            int start = 0;
            void Word(int end, ref bool space, bool breakBefore) {
                if (end <= start) return;
                if (++_fragments > MaximumFragments) {
                    if (_fragments == MaximumFragments + 1) Unsupported++;
                    return;
                }
                string word = text.Substring(start, end - start);
                bool first = true;
                foreach (SvgCoveredText covered in SplitSvgTextByFontCoverage(word, style.Paint, _fonts, _references)) {
                    SvgHtmlStyle wordStyle = style;
                    wordStyle.Paint.FontFamily = covered.FontFamily;
                    double width = MeasureSvgText(covered.Text, style.Paint.FontSize, wordStyle.Paint, _fonts, out _, _references.CancellationToken);
                    var (ascent, height, _) = Metrics(wordStyle);
                    inline.Add(new SvgHtmlFragment {
                        Text = covered.Text, Style = wordStyle, Width = width, SpaceBefore = first && space, BreakBefore = first && (space || breakBefore),
                        Ascent = ascent - style.Shift, Descent = height - ascent + style.Shift
                    });
                    first = false;
                }
                space = false;
            }
            bool breakable = false;
            for (int index = 0; index < text.Length; index++) {
                char character = text[index];
                if (character == '\n' && style.Preserve) {
                    Word(index, ref pendingSpace, breakable);
                    inline.Add(new SvgHtmlFragment { LineBreak = true, Style = style });
                    start = index + 1;
                } else if (IsSvgCssWhitespace(character) && !(style.Preserve && character == ' ')) {
                    Word(index, ref pendingSpace, breakable);
                    pendingSpace |= inline.Count > 0 && !inline[inline.Count - 1].LineBreak;
                    start = index + 1;
                    breakable = false;
                } else if (character == ' ' && !style.NoWrap && index + 1 < text.Length && text[index + 1] != ' ' ||
                    character == '-' && index > start && char.IsLetterOrDigit(text[index - 1]) && index + 1 < text.Length && char.IsLetter(text[index + 1])) {
                    // Lines may break after preserved spaces and after the hyphen of a compound.
                    Word(index + 1, ref pendingSpace, breakable);
                    start = index + 1;
                    breakable = true;
                } else if (character is >= '\u2e80' and <= '\u9fff' or >= '\uac00' and <= '\ud7af') {
                    // Lines may break before and after an ideograph.
                    if (index > start) {
                        Word(index, ref pendingSpace, breakable);
                        start = index;
                    }
                    breakable = character is < '\u3001' or > '\u3002';
                }
            }
            Word(text.Length, ref pendingSpace, breakable);
        }

        private (double Ascent, double Height, double Space) Metrics(in SvgHtmlStyle style) {
            SvgPaintContext paint = style.Paint;
            double size = paint.FontSize;
            if (size <= 0D) return default;
            var key = (paint.FontFamily, paint.FontFace, size);
            if (!_metrics.TryGetValue(key, out var metrics)) {
                double space = MeasureSvgText("x x", size, paint, _fonts, out IOfficeFontProgram? program, _references.CancellationToken)
                    - MeasureSvgText("xx", size, paint, _fonts, out _, _references.CancellationToken);
                double height = program?.LineHeight(size) ?? size * 1.15D;
                double ascent = program is IOfficeFontBaselineMetrics baseline ? baseline.BaselineOffset(size) : height * 0.8D;
                metrics = (ascent, height, Math.Max(0D, space));
                _metrics[key] = metrics;
            }
            double lineHeight = style.LineHeight == 0D ? metrics.Height : style.LineHeight < 0D ? -style.LineHeight : style.LineHeight * size;
            return (metrics.Ascent + (lineHeight - metrics.Height) / 2D, lineHeight, metrics.Space);
        }

        private List<SvgHtmlLine> BreakLines(List<SvgHtmlFragment> inline, SvgHtmlStyle style, double available) {
            var lines = new List<SvgHtmlLine>();
            var (strutAscent, strutHeight, _) = Metrics(style);
            var line = new SvgHtmlLine();
            double ascent = strutAscent, descent = strutHeight - strutAscent;
            void End() {
                line.Baseline = ascent;
                line.Height = ascent + descent;
                lines.Add(line);
                line = new SvgHtmlLine();
                ascent = strutAscent;
                descent = strutHeight - strutAscent;
            }
            for (int index = 0; index < inline.Count; index++) {
                SvgHtmlFragment item = inline[index];
                if (item.LineBreak) {
                    End();
                    continue;
                }
                double space = item.SpaceBefore && line.Fragments.Count > 0 ? Metrics(item.Style).Space : 0D;
                if (item.BreakBefore && line.Fragments.Count > 0 && !item.Style.NoWrap) {
                    // Fragments without a break opportunity belong to the same word.
                    double word = item.Width;
                    for (int next = index + 1; next < inline.Count && next < index + 64 && !inline[next].BreakBefore && !inline[next].LineBreak; next++) word += inline[next].Width;
                    if (line.Width + space + word > available + 0.5D) {
                        End();
                        space = 0D;
                    }
                }
                ascent = Math.Max(ascent, item.Ascent);
                descent = Math.Max(descent, item.Descent);
                SvgHtmlFragment? last = line.Fragments.Count > 0 ? line.Fragments[line.Fragments.Count - 1] : null;
                if (last != null && item.Text.Length > 0 && last.Text.Length > 0 && SameStyle(last, item)) {
                    // One run per style and line keeps the text whole for search and copying.
                    last.Text = string.Concat(last.Text, space > 0D ? " " : string.Empty, item.Text);
                    last.Width += space + item.Width;
                } else {
                    item.X = line.Width + space;
                    line.Fragments.Add(item);
                }
                line.Width += space + item.Width;
            }
            // A final line break ends its line without starting an empty one.
            if (line.Fragments.Count > 0) End();
            return lines;
        }

        private static bool SameStyle(SvgHtmlFragment left, SvgHtmlFragment right) {
            SvgPaintContext a = left.Style.Paint, b = right.Style.Paint;
            return left.Box?.Background == right.Box?.Background && a.FontFamily == b.FontFamily && a.FontSize == b.FontSize && a.FontFace.Equals(b.FontFace) &&
                a.FontStyle == b.FontStyle && a.Color == b.Color && a.TextDecoration == b.TextDecoration && left.Style.Shift == right.Style.Shift && left.Style.Hidden == right.Style.Hidden &&
                left.Text.Length < 2048;
        }

        internal void Place(SvgHtmlBox box, double x, double y, double width) {
            if (!box.Hidden && (box.Background.HasValue || box.Border.HasValue)) {
                double inset = box.BorderWidth / 2D;
                double paintWidth = width - box.BorderWidth, paintHeight = box.Height - box.BorderWidth;
                if (paintWidth > 0D && paintHeight > 0D) {
                    AddPaint(new SvgHtmlPaint { X = x + inset, Y = y + inset, Width = paintWidth, Height = paintHeight, Fill = box.Background, Border = box.Border, BorderWidth = box.BorderWidth });
                }
            }
            double left = x + box.PadLeft, top = y + box.PadTop, inner = Math.Max(0D, width - box.PadLeft - box.PadRight);
            double innerHeight = box.Height - box.PadTop - box.PadBottom;
            double main = 0D;
            var outer = _clip;
            if (box.Clips) {
                var area = (Left: x + box.BorderWidth, Top: y + box.BorderWidth, Right: x + width - box.BorderWidth, Bottom: y + box.Height - box.BorderWidth);
                _clip = outer is { } around
                    ? (Math.Max(around.Left, area.Left), Math.Max(around.Top, area.Top), Math.Min(around.Right, area.Right), Math.Min(around.Bottom, area.Bottom))
                    : area;
            }
            if (box.Flex && !box.FlexColumn) main = (inner - FlexWidth(box)) * box.Justify;
            foreach (var (offset, child, line) in box.Items) {
                if (line != null) {
                    PlaceLine(line, left + Math.Max(0D, inner - line.Width) * box.Align, top + offset);
                    continue;
                }
                SvgHtmlBox item = child!;
                if (box.Flex) {
                    double outerWidth = item.Width + item.MarginLeft + item.MarginRight, outerHeight = item.Height + item.MarginTop + item.MarginBottom;
                    if (box.FlexColumn && item.Fill && !item.AutoMargins) Place(item, left + item.MarginLeft, top + offset + item.MarginTop, Math.Max(0D, inner - item.MarginLeft - item.MarginRight));
                    else if (box.FlexColumn) Place(item, left + (inner - outerWidth) * (item.AutoMargins ? 0.5D : box.Cross) + item.MarginLeft, top + offset + item.MarginTop, item.Width);
                    else Place(item, left + main + offset + item.MarginLeft, top + (innerHeight - outerHeight) * box.Cross + item.MarginTop, item.Width);
                    continue;
                }
                double itemWidth = item.Fill ? Math.Max(0D, inner - item.MarginLeft - item.MarginRight) : item.Width;
                double itemX = item.AutoMargins ? left + Math.Max(0D, inner - itemWidth) / 2D : left + item.MarginLeft;
                Place(item, itemX, top + offset, itemWidth);
            }
            _clip = outer;
        }

        private void AddPaint(SvgHtmlPaint paint) {
            if (_clip is { } clip && paint.Leaves(clip.Left, clip.Top, clip.Right, clip.Bottom)) paint.Clip = clip;
            Paints.Add(paint);
        }

        private static double FlexWidth(SvgHtmlBox box) => box.Items.Sum(item => item.Box!.Width + item.Box.MarginLeft + item.Box.MarginRight);

        private void PlaceLine(SvgHtmlLine line, double x, double y) {
            foreach (SvgHtmlFragment item in line.Fragments) {
                double left = x + item.X, baseline = y + line.Baseline;
                if (item.Text.Length == 0) {
                    Place(item.Box!, left + item.Box!.MarginLeft, baseline - item.Box.Baseline, item.Box.Width);
                    continue;
                }
                if (item.Style.Hidden) continue;
                if (item.Box?.Background is OfficeColor background) {
                    var (ascent, height, _) = Metrics(item.Style);
                    AddPaint(new SvgHtmlPaint { X = left, Y = baseline - ascent, Width = item.Width, Height = height, Fill = background });
                }
                AddPaint(new SvgHtmlPaint { Text = item.Text, Style = item.Style.Paint, X = left, Y = baseline + item.Style.Shift, Width = item.Width });
            }
        }
    }
}
