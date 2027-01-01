namespace OfficeIMO.Drawing;

/// <summary>Measured bounds and baseline of a mathematical expression.</summary>
public readonly struct OfficeMathLayoutMetrics {
    internal OfficeMathLayoutMetrics(double width, double height, double baseline, double overhangTop = 0D, double overhangBottom = 0D) {
        Width = width;
        Height = height;
        Baseline = baseline;
        OverhangTop = overhangTop;
        OverhangBottom = overhangBottom;
    }

    /// <summary>Expression width excluding caller-owned padding.</summary>
    public double Width { get; }

    /// <summary>Expression height excluding caller-owned padding.</summary>
    public double Height { get; }

    /// <summary>Distance from the top edge to the mathematical baseline.</summary>
    public double Baseline { get; }

    /// <summary>The part of <see cref="Height"/> at the top that is drawn but takes no space in a line, as in a smash.</summary>
    internal double OverhangTop { get; }

    /// <summary>The part of <see cref="Height"/> at the bottom that is drawn but takes no space in a line.</summary>
    internal double OverhangBottom { get; }
}

/// <summary>Renders the shared mathematical expression tree into the shared drawing scene.</summary>
public static partial class OfficeMathRenderer {
    /// <summary>Measures an expression using deterministic, dependency-free font metrics.</summary>
    public static OfficeMathLayoutMetrics Measure(OfficeMathExpression expression, OfficeMathRenderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(expression);
        OfficeMathRenderOptions effective = options?.Clone() ?? new OfficeMathRenderOptions();
        effective.Validate();
        LayoutBox box = new LayoutEngine(effective, !effective.DisplayStyle, cancellationToken).LayoutRoot(expression, 1D);
        return new OfficeMathLayoutMetrics(box.Width, box.Height, box.Baseline, box.OverhangTop, box.OverhangBottom);
    }

    /// <summary>Creates a tightly sized drawing containing an expression.</summary>
    public static OfficeDrawing Render(OfficeMathExpression expression, OfficeMathRenderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(expression);
        OfficeMathRenderOptions effective = options?.Clone() ?? new OfficeMathRenderOptions();
        effective.Validate();
        LayoutBox box = new LayoutEngine(effective, !effective.DisplayStyle, cancellationToken).LayoutRoot(expression, 1D);
        double width = Math.Max(1D, box.Width + effective.Padding * 2D);
        double height = Math.Max(1D, box.Height + effective.Padding * 2D);
        var drawing = new OfficeDrawing(width, height);
        if (effective.BackgroundColor.HasValue) {
            OfficeShape background = OfficeShape.Rectangle(width, height);
            background.FillColor = effective.BackgroundColor.Value;
            background.StrokeWidth = 0D;
            drawing.AddShape(background, 0D, 0D);
        }
        Paint(drawing, box, effective.Padding, effective.Padding, effective);
        return drawing;
    }

    /// <summary>Adds a laid-out expression to an existing drawing.</summary>
    public static OfficeMathLayoutMetrics AddToDrawing(
        OfficeDrawing drawing,
        OfficeMathExpression expression,
        double x,
        double y,
        OfficeMathRenderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(drawing);
        ArgumentNullException.ThrowIfNull(expression);
        OfficeMathRenderOptions effective = options?.Clone() ?? new OfficeMathRenderOptions();
        effective.Validate();
        LayoutBox box = new LayoutEngine(effective, !effective.DisplayStyle, cancellationToken).LayoutRoot(expression, 1D);
        if (x < 0D || y < 0D || x + box.Width > drawing.Width || y + box.Height > drawing.Height) {
            throw new ArgumentOutOfRangeException(nameof(expression), "The mathematical expression must fit inside the drawing bounds.");
        }
        Paint(drawing, box, x, y, effective);
        return new OfficeMathLayoutMetrics(box.Width, box.Height, box.Baseline);
    }

    /// <summary>
    /// Makes the glyphs the layout measured, such as math italic letters, the text of a rendered equation, for outputs that
    /// paint a text's own characters. The readable equation text then travels with the output's own alternative text.
    /// </summary>
    internal static void UsePaintedGlyphs(OfficeDrawing drawing) {
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (element is OfficeDrawingText text) {
                // The box is the ink of the glyph as measured; the output rounds sizes and positions and would cut its edges.
                text.ClipToFrame = false;
                if (!string.Equals(text.Text, text.RasterText, StringComparison.Ordinal) && text.RasterText.Length > 0)
                    text.SetPaintedText(text.RasterText, text.RasterText);
            } else if (element is OfficeDrawingGroup group) {
                UsePaintedGlyphs(group.Drawing);
            }
        }
    }

    private static void Paint(OfficeDrawing drawing, LayoutBox box, double x, double y, OfficeMathRenderOptions options) {
        drawing.Fonts.AddRange(options.Fonts);
        for (int index = 0; index < box.Commands.Count; index++) {
            LayoutCommand command = box.Commands[index];
            OfficeColor color = command.Color ?? options.Color;
            if (command.Kind == LayoutCommandKind.Text) {
                if (string.IsNullOrEmpty(command.Text)) continue;
                double textWidth = Math.Max(0.01D, command.Width);
                drawing.AddPositionedText(command.Text!, x + command.X, y + command.Y, textWidth,
                    Math.Max(0.01D, command.Height), options.Font.WithSize(command.FontSize), color,
                    OfficeAlignment.Center, command.Height, Math.Max(0.01D, command.Advance),
                    OfficeTextDecorationStyle.None, OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal,
                    0, 1D, command.Baseline - command.FontSize);
                ((OfficeDrawingText)drawing.Elements[drawing.Elements.Count - 1]).FontMetricScale = options.Scale;
                if (command.LogicalText != null)
                    ((OfficeDrawingText)drawing.Elements[drawing.Elements.Count - 1])
                        .SetPaintedText(command.LogicalText, command.Text!);
            } else if (command.Kind == LayoutCommandKind.Outline) {
                OfficeShape outline = OfficeShape.Path(command.Width, command.Height, command.Path!);
                outline.FillColor = color;
                outline.FillRule = OfficeFillRule.NonZero;
                outline.StrokeWidth = 0D;
                drawing.AddShape(outline, x + command.X, y + command.Y);
                // One transparent logical run accompanies the outline, regardless of how many
                // assembly pieces paint it. It preserves editable/extraction text without a second glyph.
                // The outline already sits on its letter, so a combining accent has no text to attach to here.
                drawing.AddPositionedText(OfficeMathMarkup.SpacingAccent(command.Text!), x + command.X, y + command.Y,
                    command.Width, command.Height, options.Font.WithSize(command.FontSize), OfficeColor.Transparent,
                    OfficeAlignment.Left, command.Height, command.Width);
                ((OfficeDrawingText)drawing.Elements[drawing.Elements.Count - 1]).FontMetricScale = options.Scale;
            } else if (command.Kind == LayoutCommandKind.Line) {
                var start = new OfficePoint(x + command.X, y + command.Y);
                var end = new OfficePoint(x + command.X2, y + command.Y2);
                // A strike or a bar on something without a size has nothing to draw.
                if (start.Equals(end)) continue;
                OfficeShape line = OfficeShape.Line(start, end);
                line.StrokeColor = color;
                line.StrokeWidth = command.RuleThickness ?? options.RuleThickness;
                drawing.AddShape(line, Math.Min(x + command.X, x + command.X2), Math.Min(y + command.Y, y + command.Y2));
            } else {
                OfficeShape rectangle = OfficeShape.Rectangle(command.Width, command.Height);
                rectangle.FillColor = OfficeColor.Transparent;
                rectangle.StrokeColor = color;
                rectangle.StrokeWidth = options.RuleThickness;
                drawing.AddShape(rectangle, x + command.X, y + command.Y);
            }
        }
    }

    private sealed partial class LayoutEngine {
        private readonly OfficeMathRenderOptions _options;
        private readonly OfficeTextMeasurer _measurer;
        private readonly bool _compact;
        private readonly bool _cramped;
        private readonly int _scriptLevel;
        private readonly OfficeMathFontConstants? _mathConstants;
        private readonly CancellationToken _cancellationToken;
        private readonly Dictionary<int, LayoutEngine> _childEngines = new Dictionary<int, LayoutEngine>();
        private readonly Func<string, OfficeFontInfo, (double Advance, double Left, double Top, double Right, double Bottom, bool HasInk)> _measureScopedText;

        internal LayoutEngine(OfficeMathRenderOptions options, bool compact, CancellationToken cancellationToken,
            Func<string, OfficeFontInfo, (double Advance, double Left, double Top, double Right, double Bottom, bool HasInk)>? measureScopedText = null,
            int scriptLevel = 0, bool cramped = false) {
            cancellationToken.ThrowIfCancellationRequested();
            _options = options;
            _compact = compact;
            _scriptLevel = scriptLevel;
            _cramped = cramped;
            _cancellationToken = cancellationToken;
            _measurer = OfficeTextMeasurer.Create(options.Font);
            _measureScopedText = measureScopedText ?? OfficeRasterCanvas.CreateScopedPositionedTextMeasurement(options.Fonts, cancellationToken, options.Scale);
            if (options.PreferFontMathMetrics && options.Fonts.TryResolveFaceForText("x", options.Font.FamilyName, out OfficeFontFace? face,
                    options.Font.Face, AuthoredFontSize(1D)))
                _mathConstants = (face!.Program as IOfficeMathFontProgram)?.MathConstants;
        }

        private LayoutBox CompactLayout(OfficeMathExpression expression, double scale, bool script = false, bool cramped = false) {
            bool effectiveCramped = _cramped || cramped;
            if (_compact && !script && effectiveCramped == _cramped) return Layout(expression, scale);
            int key = (script ? 1 : 0) | (effectiveCramped ? 2 : 0);
            if (!_childEngines.TryGetValue(key, out LayoutEngine? engine)) {
                engine = new LayoutEngine(_options, true, _cancellationToken, _measureScopedText,
                    _scriptLevel + (script ? 1 : 0), effectiveCramped);
                _childEngines.Add(key, engine);
            }
            return engine.Layout(expression, scale);
        }

        private double AuthoredFontSize(double scale) => FontSize(scale) / (_options.Scale);

        private double FontSize(double scale) => Math.Max(0.1D, _options.Font.Size * _options.Scale * scale);

        private LayoutBox CrampedLayout(OfficeMathExpression expression, double scale) {
            if (_cramped) return Layout(expression, scale);
            if (!_childEngines.TryGetValue(4, out LayoutEngine? engine)) {
                engine = new LayoutEngine(_options, _compact, _cancellationToken, _measureScopedText, _scriptLevel, cramped: true);
                _childEngines.Add(4, engine);
            }
            return engine.Layout(expression, scale);
        }

        internal LayoutBox Layout(OfficeMathExpression expression, double scale) {
            return Paint(LayoutNode(expression, scale), expression);
        }

        private static LayoutBox Paint(LayoutBox box, OfficeMathExpression expression) {
            if (expression.Color is { } color) box.Commands.ForEach(command => command.Color ??= color);
            return box;
        }

        private LayoutBox LayoutNode(OfficeMathExpression expression, double scale) {
            _cancellationToken.ThrowIfCancellationRequested();
            switch (expression.Kind) {
                case OfficeMathKind.Text:
                case OfficeMathKind.Identifier:
                case OfficeMathKind.Number:
                    return Token(expression, scale);
                case OfficeMathKind.Operator:
                    string operatorPaint = _options.TokenPaintText?.Invoke(expression) ?? expression.PaintText ?? expression.Text!;
                    if (expression.LargeOperator == false || operatorPaint != expression.Text)
                        return Text(operatorPaint, scale, expression.Text);
                    return expression.LargeOperator == true || OfficeMathSymbols.IsLargeOperator(expression.Text)
                        ? LargeOperator(expression.Text, scale) : Text(operatorPaint, scale, expression.Text);
                case OfficeMathKind.Row: return Row(expression.Children, scale);
                case OfficeMathKind.Fraction: return Fraction(expression, scale);
                case OfficeMathKind.Radical: return Radical(expression, scale);
                case OfficeMathKind.Superscript:
                case OfficeMathKind.Subscript:
                case OfficeMathKind.SubSuperscript:
                    return Scripts(expression, scale, Layout(expression.Children[0], scale), ScriptBoxes(expression, scale));
                case OfficeMathKind.LeftSubSuperscript: return LeftScripts(expression, scale);
                case OfficeMathKind.LowerLimit: return Limit(expression, scale, over: false);
                case OfficeMathKind.UpperLimit: return Limit(expression, scale, over: true);
                case OfficeMathKind.SlashedFraction: return SlashedFraction(expression, scale);
                case OfficeMathKind.Nary: return Nary(expression, scale);
                case OfficeMathKind.Delimited: return Delimited(expression, scale);
                case OfficeMathKind.DelimiterList: return DelimiterList(expression, scale);
                case OfficeMathKind.Function:
                    LayoutBox name = Token(expression, scale);
                    LayoutBox argument = Layout(OfficeMath.Delimited(expression.Children[0]), scale);
                    double baseline = Math.Max(name.Baseline, argument.Baseline);
                    var function = new LayoutBox(name.Width + argument.Width,
                        baseline + Math.Max(name.Height - name.Baseline, argument.Height - argument.Baseline), baseline);
                    function.Add(name, 0D, baseline - name.Baseline);
                    function.Add(argument, name.Width, baseline - argument.Baseline);
                    return function;
                case OfficeMathKind.Matrix:
                case OfficeMathKind.EquationArray:
                    return Matrix(expression, scale);
                case OfficeMathKind.Accent: return Accent(expression, scale);
                case OfficeMathKind.Overbar: return Bar(expression.Children[0], scale, true);
                case OfficeMathKind.Underbar: return Bar(expression.Children[0], scale, false);
                case OfficeMathKind.Box: return Box(expression, scale);
                case OfficeMathKind.Phantom: return Phantom(expression, scale);
                case OfficeMathKind.Stack:
                case OfficeMathKind.StretchStack:
                    return Stack(expression.Children, scale);
                default: return Text(expression.ToPlainText(), scale);
            }
        }

        private LayoutBox Row(IReadOnlyList<OfficeMathExpression> children, double scale) {
            if (children.Count == 0) return Text(string.Empty, scale);
            var boxes = new List<LayoutBox>(children.Count);
            // A fence grows with its row when it carries scripts too, which then keep their boxes.
            var scriptedFences = new Dictionary<int, (LayoutBox Basis, (LayoutBox? Sub, LayoutBox? Sup) Scripts)>();
            double baseline = 0D;
            double descent = 0D;
            for (int index = 0; index < children.Count; index++) {
                LayoutBox child;
                if (_mathConstants != null && !WordLayout && children[index].Kind is OfficeMathKind.Subscript or OfficeMathKind.Superscript or OfficeMathKind.SubSuperscript &&
                    IsStretchyFence(children[index].Children[0])) {
                    var parts = (Basis: Layout(children[index].Children[0], scale), Scripts: ScriptBoxes(children[index], scale));
                    scriptedFences.Add(index, parts);
                    child = Paint(Scripts(children[index], scale, parts.Basis, parts.Scripts), children[index]);
                } else {
                    child = Layout(children[index], scale);
                }
                boxes.Add(child);
                baseline = Math.Max(baseline, child.Baseline);
                descent = Math.Max(descent, child.Height - child.Baseline);
            }
            if (_mathConstants != null) {
                double axis = MathAxis(scale);
                double target = 2D * Math.Max(baseline - axis, descent + axis);
                for (int i = 0; i < children.Count; i++) {
                    bool scripted = scriptedFences.TryGetValue(i, out var parts);
                    OfficeMathExpression fence = scripted ? children[i].Children[0] : children[i];
                    if (!IsStretchyFence(fence)) continue;
                    LayoutBox plain = scripted ? parts.Basis : boxes[i];
                    // Layout already applied the caller's token presentation callback.
                    // Reuse that result so a second pass does not invoke the callback twice.
                    string? painted = plain.Commands.Count == 1 ? plain.Commands[0].Text : null;
                    if (painted == null || painted != fence.Text) continue;
                    LayoutBox? stretched = StretchGlyph(painted, scale, target);
                    if (stretched == null) continue;
                    var aligned = new LayoutBox(stretched.Width, stretched.Height, stretched.Height / 2D + axis);
                    aligned.Add(stretched, 0D, 0D);
                    aligned.ItalicCorrection = stretched.ItalicCorrection;
                    OfficeColor? fenceColor = plain.Commands[0].Color;
                    aligned.Commands.ForEach(command => command.Color = fenceColor);
                    boxes[i] = scripted ? Paint(Scripts(children[i], scale, aligned, parts.Scripts), children[i]) : aligned;
                }
                baseline = boxes.Max(b => b.Baseline);
                descent = Math.Max(0D, boxes.Max(b => b.Height - b.Baseline));
            }
            // Outside operator space is applied after stretching so a designed fence
            // replacement cannot discard authored lspace/rspace or duplicate its paint.
            string[] forms = OfficeMathOperatorSpacing.RowForms(children);
            double width = 0D;
            for (int index = 0; index < boxes.Count; index++) {
                boxes[index] = AddOperatorSpace(boxes[index], children[index], forms[index], scale);
                if (WordLayout && index < boxes.Count - 1 && IsWordLargeOperator(children[index]))
                    boxes[index] = CombineOnBaseline(boxes[index], new LayoutBox(0D, boxes[index].Height, boxes[index].Baseline), WordOperatorSpace(scale));
                width += boxes[index].Width;
            }
            var result = new LayoutBox(width, baseline + descent, baseline);
            double x = 0D;
            for (int index = 0; index < boxes.Count; index++) {
                result.Add(boxes[index], x, baseline - boxes[index].Baseline);
                x += boxes[index].Width;
            }
            return result;
        }

        private static bool IsStretchyFence(OfficeMathExpression expression) =>
            expression.Kind == OfficeMathKind.Operator && expression.Stretchy != false && expression.Text is "(" or ")" or "[" or "]" or "{" or "}" or "|" or "‖" or "⟨" or "⟩";

        private double MathAxis(double scale) => _mathConstants != null ? MathValue(OfficeMathConstant.AxisHeight, scale) :
            _options.Fonts.TryResolveFaceForText("x", _options.Font.FamilyName, out _, _options.Font.Face,
                FontSize(scale))
                ? Text("x", scale).Baseline / 2D : FontSize(scale) * 0.25D;

        private LayoutBox Fraction(OfficeMathExpression expression, double scale) {
            // Word sets every fraction of a display equation at full size; MathML and TeX shrink the nested ones.
            bool script = _compact && !(WordLayout && _options.DisplayStyle);
            double childScale = script ? ScriptScale(scale) : scale;
            LayoutBox numerator = CompactLayout(expression.Children[0], childScale, script);
            LayoutBox denominator = CompactLayout(expression.Children[1], childScale, script, cramped: true);
            if (expression.LayoutHint == OfficeMathLayoutHint.NoBar && _mathConstants != null) return FontStack(numerator, denominator, scale);
            if (expression.LayoutHint == OfficeMathLayoutHint.NoBar) return UnruledFraction(numerator, denominator, scale);
            if (_mathConstants != null) return FontFraction(numerator, denominator, scale);
            // Without font MATH constants, compact fractions use the caller's minimum
            // rule gap; display fractions use three times that gap (MathML Core fallback).
            double gap = _options.RuleGap * scale * (_compact ? 1D : 3D);
            double inset = Math.Max(1D * scale, _options.RuleThickness / 2D);
            double width = Math.Max(numerator.Width, denominator.Width) + inset * 2D;
            double ruleY = numerator.Height + gap + _options.RuleThickness / 2D;
            double denominatorY = ruleY + _options.RuleThickness / 2D + gap;
            // A stacked fraction shares the parent math axis, rather than the denominator baseline.
            double baseline = ruleY + MathAxis(scale);
            var box = new LayoutBox(width, Math.Max(denominatorY + denominator.Height, baseline), baseline);
            box.Add(numerator, (width - numerator.Width) / 2D, 0D);
            box.Commands.Add(LayoutCommand.Line(inset / 2D, ruleY, width - inset / 2D, ruleY));
            box.Add(denominator, (width - denominator.Width) / 2D, denominatorY);
            return box;
        }

        /// <summary>Two expressions one above the other around the math axis, as in a binomial coefficient.</summary>
        private LayoutBox UnruledFraction(LayoutBox above, LayoutBox below, double scale) {
            double gap = FontSize(scale) * (_compact ? 0.15D : 0.3D), axis = MathAxis(scale);
            double width = Math.Max(above.Width, below.Width), belowY = above.Height + gap;
            double baseline = above.Height + gap / 2D + axis;
            var box = new LayoutBox(width, Math.Max(belowY + below.Height, baseline), baseline);
            box.Add(above, (width - above.Width) / 2D, 0D);
            box.Add(below, (width - below.Width) / 2D, belowY);
            return box;
        }

        private LayoutBox Radical(OfficeMathExpression expression, double scale) {
            LayoutBox? fontRadical = FontRadical(expression, scale);
            if (fontRadical != null) return fontRadical;
            LayoutBox content = Layout(expression.Children[0], scale);
            LayoutBox radical = Text("√", scale * 1.1D);
            double indexWidth = 0D;
            LayoutBox? index = null;
            if (expression.Children.Count == 2) {
                index = CompactLayout(expression.Children[1], scale * _options.ScriptScale);
                indexWidth = index.Width * 0.65D;
            }
            double gap = _options.RuleGap * scale;
            double top = gap + _options.RuleThickness;
            double width = indexWidth + radical.Width + content.Width + gap;
            double baseline = Math.Max(radical.Baseline, top + content.Baseline);
            double radicalY = baseline - radical.Baseline;
            double contentY = baseline - content.Baseline;
            double height = Math.Max(Math.Max(radicalY + radical.Height, contentY + content.Height), index?.Height ?? 0D);
            var box = new LayoutBox(width, height, baseline);
            if (index != null) box.Add(index, 0D, 0D);
            box.Add(radical, indexWidth, radicalY);
            double contentX = indexWidth + radical.Width;
            box.Add(content, contentX, contentY);
            box.Commands.Add(LayoutCommand.Line(contentX, Math.Max(gap, contentY - _options.RuleThickness), width, Math.Max(gap, contentY - _options.RuleThickness)));
            return box;
        }

        private (LayoutBox? Sub, LayoutBox? Sup) ScriptBoxes(OfficeMathExpression expression, double scale) => (
            expression.Kind == OfficeMathKind.Superscript ? null : CompactLayout(expression.Children[1], ScriptScale(scale), script: true, cramped: true),
            expression.Kind == OfficeMathKind.Subscript ? null : CompactLayout(expression.Children[expression.Children.Count - 1], ScriptScale(scale), script: true));

        private LayoutBox Scripts(OfficeMathExpression expression, double scale, LayoutBox basis, (LayoutBox? Sub, LayoutBox? Sup) scripts) {
            (LayoutBox? sub, LayoutBox? sup) = scripts;
            if (_mathConstants != null) return FontScripts(basis, sub, sup, scale, left: false, PrimeShift(sup == null ? null : expression.Children[expression.Children.Count - 1], scale));
            return PlainScripts(basis, sub, sup, scale);
        }

        // Without a math font the places of scripts follow from the font size.
        private LayoutBox PlainScripts(LayoutBox basis, LayoutBox? sub, LayoutBox? sup, double scale) {
            double scriptWidth = Math.Max(sub?.Width ?? 0D, sup?.Width ?? 0D);
            double supHeight = sup?.Height ?? 0D;
            double baseline = Math.Max(basis.Baseline, sup == null ? 0D : sup.Baseline + FontSize(scale) * 0.48D);
            double basisY = baseline - basis.Baseline;
            double subY = basisY + basis.Baseline + (basis.Height - basis.Baseline) * 0.35D;
            double height = Math.Max(Math.Max(basisY + basis.Height, supHeight), sub == null ? 0D : subY + sub.Height);
            var box = new LayoutBox(basis.Width + scriptWidth, height, baseline);
            box.Add(basis, 0D, basisY);
            if (sup != null) box.Add(sup, basis.Width, 0D);
            if (sub != null) box.Add(sub, basis.Width, subY);
            return box;
        }

        private LayoutBox LeftScripts(OfficeMathExpression expression, double scale) {
            LayoutBox basis = Layout(expression.Children[0], scale);
            LayoutBox sub = CompactLayout(expression.Children[1], ScriptScale(scale), script: true, cramped: true);
            LayoutBox sup = CompactLayout(expression.Children[2], ScriptScale(scale), script: true);
            if (_mathConstants != null) return FontScripts(basis, sub, sup, scale, left: true);
            double scriptWidth = Math.Max(sub.Width, sup.Width);
            double baseline = Math.Max(basis.Baseline, sup.Baseline + FontSize(scale) * 0.48D);
            double basisY = baseline - basis.Baseline;
            double subY = basisY + basis.Baseline + (basis.Height - basis.Baseline) * 0.35D;
            double height = Math.Max(Math.Max(basisY + basis.Height, sup.Height), subY + sub.Height);
            var box = new LayoutBox(scriptWidth + basis.Width, height, baseline);
            box.Add(sup, scriptWidth - sup.Width, 0D);
            box.Add(sub, scriptWidth - sub.Width, subY);
            box.Add(basis, scriptWidth, basisY);
            return box;
        }

        private LayoutBox Limit(OfficeMathExpression expression, double scale, bool over, double arrowWidth = 0D) {
            OfficeMathExpression basisExpression = expression.Children[0];
            LayoutBox limit = CompactLayout(expression.Children[1], ScriptScale(scale), script: true, cramped: !over);
            // An arrow grows to the text it carries, above as well as below. Word lets it reach no further than the text.
            arrowWidth = Math.Max(arrowWidth, limit.Width + (WordLayout ? 0D : FontSize(scale) * 0.4D));
            LayoutBox basis = over && basisExpression.Kind == OfficeMathKind.LowerLimit
                ? Paint(Limit(basisExpression, scale, over: false, arrowWidth), basisExpression) : Layout(basisExpression, scale);
            if (basisExpression.Kind == OfficeMathKind.Operator && basisExpression.Stretchy == true && arrowWidth > basis.Width &&
                StretchGlyph(basisExpression.Text!, scale, arrowWidth, horizontal: true) is { } stretched) {
                basis = Paint(stretched, basisExpression);
            }
            if (_mathConstants != null) return FontLimit(basis, limit, scale, over);
            double gap = _options.RuleGap * scale;
            double width = Math.Max(basis.Width, limit.Width);
            double basisY = over ? limit.Height + gap : 0D;
            double limitY = over ? 0D : basis.Height + gap;
            var box = new LayoutBox(width, basis.Height + gap + limit.Height, basisY + basis.Baseline);
            box.Add(basis, (width - basis.Width) / 2D, basisY);
            box.Add(limit, (width - limit.Width) / 2D, limitY);
            return box;
        }

        private LayoutBox SlashedFraction(OfficeMathExpression expression, double scale) {
            if (WordLayout) return WordSkewedFraction(expression, scale);
            LayoutBox numerator = Layout(expression.Children[0], scale * 0.92D);
            LayoutBox slash = Text("/", scale * 1.1D);
            LayoutBox denominator = Layout(expression.Children[1], scale * 0.92D);
            return CombineOnBaseline(CombineOnBaseline(numerator, slash, scale), denominator, scale);
        }

        private LayoutBox Nary(OfficeMathExpression expression, double scale) {
            LayoutBox symbol = _mathConstants == null ? Text(expression.Character ?? "∑", scale * 1.35D)
                : LargeOperator(expression.Character ?? "∑", scale);
            LayoutBox? lower = expression.NaryLowerLimit != null ? CompactLayout(expression.NaryLowerLimit, ScriptScale(scale), script: true, cramped: true) : null;
            LayoutBox? upper = expression.NaryUpperLimit != null ? CompactLayout(expression.NaryUpperLimit, ScriptScale(scale), script: true) : null;
            if (expression.LayoutHint == OfficeMathLayoutHint.SideLimits && (lower ?? upper) != null) {
                symbol = _mathConstants != null ? FontScripts(symbol, lower, upper, scale, left: false) : PlainScripts(symbol, lower, upper, scale);
                return CombineOnBaseline(symbol, Layout(expression.Children[0], scale), 2D * scale);
            }
            if (_mathConstants != null) {
                LayoutBox fontOperator = symbol;
                if (upper != null) fontOperator = FontLimit(fontOperator, upper, scale, over: true);
                if (lower != null) fontOperator = FontLimit(fontOperator, lower, scale, over: false);
                return CombineOnBaseline(fontOperator, Layout(expression.Children[0], scale),
                    WordLayout ? WordOperatorSpace(scale) : 2D * scale);
            }
            double operatorWidth = Math.Max(symbol.Width, Math.Max(lower?.Width ?? 0D, upper?.Width ?? 0D));
            double upperHeight = upper?.Height ?? 0D;
            double operatorHeight = upperHeight + symbol.Height + (lower?.Height ?? 0D);
            var op = new LayoutBox(operatorWidth, operatorHeight, upperHeight + symbol.Baseline);
            if (upper != null) op.Add(upper, (operatorWidth - upper.Width) / 2D, 0D);
            op.Add(symbol, (operatorWidth - symbol.Width) / 2D, upperHeight);
            if (lower != null) op.Add(lower, (operatorWidth - lower.Width) / 2D, upperHeight + symbol.Height);
            LayoutBox content = Layout(expression.Children[0], scale);
            return CombineOnBaseline(op, content, 2D * scale);
        }

        private LayoutBox Delimited(OfficeMathExpression expression, double scale) {
            LayoutBox content = Layout(expression.Children[0], scale);
            if (expression.LayoutHint == OfficeMathLayoutHint.FencePart && _mathConstants != null &&
                FontDelimited(content, expression.Character ?? "(", expression.SecondaryCharacter ?? ")", scale, 0D, keepsMissingSide: false) is { } part) return part;
            return Fence(content, expression.Character ?? "(", expression.SecondaryCharacter ?? ")", expression.Children[0].Kind == OfficeMathKind.Matrix, scale);
        }

        // A matrix stands as far from a fence around it as from its own brackets.
        private LayoutBox Fence(LayoutBox content, string leftText, string rightText, bool matrix, double scale) {
            double gap = matrix ? _options.MatrixGap * scale / 3D : scale;
            LayoutBox? fontDelimited = FontDelimited(content, leftText, rightText, scale, WordLayout ? 0D : gap);
            if (fontDelimited != null) return fontDelimited;
            double delimiterScale = Math.Max(scale, scale * content.Height / Math.Max(1D, Text("(", scale).Height));
            LayoutBox left = Text(leftText, delimiterScale);
            LayoutBox right = Text(rightText, delimiterScale);
            return CombineOnBaseline(CombineOnBaseline(left, content, gap), right, gap);
        }

        private LayoutBox DelimiterList(OfficeMathExpression expression, double scale) {
            if (WordLayout && !(_listsWithoutFence.TryGetValue(expression, out double tried) && tried == scale)) {
                if (WordBarList(expression, scale) is { } bars) return bars;
                // Laying the parts out again must not try the fences of the lists inside them again, which would double at every level.
                _listsWithoutFence[expression] = scale;
            }
            var content = new List<OfficeMathExpression>();
            for (int index = 0; index < expression.Children.Count; index++) {
                if (index > 0) content.Add(OfficeMath.Operator(expression.SeparatorCharacter ?? ","));
                content.Add(expression.Children[index]);
            }
            return Delimited(OfficeMath.Create(
                OfficeMathKind.Delimited,
                children: new[] { OfficeMath.Row(content.ToArray()) },
                character: expression.Character,
                secondaryCharacter: expression.SecondaryCharacter), scale);
        }

        private LayoutBox Stack(IReadOnlyList<OfficeMathExpression> rows, double scale) {
            if (WordLayout && rows.Count == 2) {
                bool script = _compact && !_options.DisplayStyle;
                double childScale = script ? ScriptScale(scale) : scale;
                return FontStack(CompactLayout(rows[0], childScale, script), CompactLayout(rows[1], childScale, script, cramped: true), scale);
            }
            var boxes = rows.Select(row => Layout(row, scale)).ToArray();
            double gap = _options.MatrixGap * scale;
            double width = boxes.Max(box => box.Width);
            double height = boxes.Sum(box => box.Height) + gap * Math.Max(0, boxes.Length - 1);
            double reference = height / 2D + Text("x", scale).Baseline / 2D;
            var result = new LayoutBox(width, height, reference);
            double y = 0D;
            for (int index = 0; index < boxes.Length; index++) {
                result.Add(boxes[index], (width - boxes[index].Width) / 2D, y);
                y += boxes[index].Height + gap;
            }
            return result;
        }

        private LayoutBox Matrix(OfficeMathExpression expression, double scale) {
            int rows = expression.RowCount;
            int columns = expression.ColumnCount;
            var cells = new LayoutBox[rows, columns];
            var widths = new double[columns];
            var heights = new double[rows];
            var baselines = new double[rows];
            var descents = new double[rows];
            for (int row = 0; row < rows; row++) {
                for (int column = 0; column < columns; column++) {
                    LayoutBox cell = Layout(expression.Children[row * columns + column], scale);
                    cells[row, column] = cell;
                    widths[column] = Math.Max(widths[column], cell.Width);
                    baselines[row] = Math.Max(baselines[row], cell.Baseline);
                    descents[row] = Math.Max(descents[row], cell.Height - cell.Baseline);
                }
                heights[row] = baselines[row] + descents[row];
            }
            bool aligned = expression.LayoutHint == OfficeMathLayoutHint.AlignedColumns;
            if (WordLayout && expression.Kind == OfficeMathKind.EquationArray) return WordGrid(expression.Children, cells, widths, baselines, descents, aligned, expression.ColumnAlignment, scale);
            double gap = _options.MatrixGap * scale;
            // Columns pair up around each alignment point; only the space between pairs is a column gap.
            double columnGap = aligned ? 0D : gap;
            double pairGap = aligned ? FontSize(scale) : 0D;
            double tableWidth = Sum(widths) + columnGap * Math.Max(0, columns - 1) + pairGap * ((columns - 1) / 2);
            double tableHeight = Sum(heights) + gap * Math.Max(0, rows - 1);
            var table = new LayoutBox(tableWidth, tableHeight, tableHeight / 2D + Text("x", scale).Baseline / 2D);
            double y = 0D;
            for (int row = 0; row < rows; row++) {
                double x = 0D;
                for (int column = 0; column < columns; column++) {
                    LayoutBox cell = cells[row, column];
                    double free = widths[column] - cell.Width;
                    char alignment = aligned ? column % 2 == 0 && columns > 1 ? 'r' : 'l' : expression.ColumnAlignment?[column] ?? 'c';
                    double offset = alignment == 'l' ? 0D : alignment == 'r' ? free : free / 2D;
                    table.Add(cell, x + offset, y + baselines[row] - cell.Baseline);
                    x += widths[column] + columnGap + (column % 2 == 1 ? pairGap : 0D);
                }
                y += heights[row] + gap;
            }
            if (expression.Kind == OfficeMathKind.EquationArray || expression.ColumnAlignment != null) return table;
            return Fence(table, "[", "]", matrix: true, scale);
        }

        private LayoutBox Accent(OfficeMathExpression expression, double scale) {
            if (_mathConstants != null) return FontAccent(expression, scale);
            LayoutBox content = Layout(expression.Children[0], scale);
            LayoutBox accent = Text(_options.TokenPaintText?.Invoke(expression) ?? expression.Character ?? "^",
                scale * _options.ScriptScale, expression.Character);
            double width = Math.Max(content.Width, accent.Width);
            if (expression.LayoutHint == OfficeMathLayoutHint.AccentBelow) {
                var below = new LayoutBox(width, content.Height + accent.Height, content.Baseline);
                below.Add(content, (width - content.Width) / 2D, 0D);
                below.Add(accent, (width - accent.Width) / 2D, content.Height);
                return below;
            }
            var box = new LayoutBox(width, accent.Height + content.Height, accent.Height + content.Baseline);
            box.Add(accent, (width - accent.Width) / 2D, 0D);
            box.Add(content, (width - content.Width) / 2D, accent.Height);
            return box;
        }

        private LayoutBox Bar(OfficeMathExpression contentExpression, double scale, bool over) {
            LayoutBox content = Layout(contentExpression, scale);
            if (_mathConstants != null) return FontBar(content, scale, over);
            double gap = _options.RuleGap * scale;
            double extra = gap + _options.RuleThickness;
            var box = new LayoutBox(content.Width, content.Height + extra, content.Baseline + (over ? extra : 0D));
            box.Add(content, 0D, over ? extra : 0D);
            double y = over ? _options.RuleThickness / 2D : content.Height + gap;
            box.Commands.Add(LayoutCommand.Line(0D, y, content.Width, y));
            return box;
        }

        private LayoutBox Phantom(OfficeMathExpression expression, double scale) {
            LayoutBox content = Layout(expression.Children[0], scale);
            OfficeMathPhantomForm form = OfficeMathForms.PhantomForm(expression);
            if (!form.Visible) content.Commands.Clear();
            if (expression.LayoutHint == OfficeMathLayoutHint.None) return content;
            double ascent = form.ZeroAscent ? 0D : content.Baseline, descent = form.ZeroDescent ? 0D : content.Height - content.Baseline;
            var box = new LayoutBox(form.ZeroWidth ? 0D : content.Width, ascent + descent, ascent);
            // What is drawn stands out of the box instead of making it larger.
            content.Commands.ForEach(command => command.StandsOut = true);
            box.Add(content, 0D, ascent - content.Baseline);
            return box;
        }

        private LayoutBox Box(OfficeMathExpression expression, double scale) {
            LayoutBox content = Layout(expression.Children[0], scale);
            (bool rising, bool falling) = OfficeMathForms.BoxStrikes(expression.LayoutHint);
            if (rising || falling) {
                if (rising) content.Commands.Add(LayoutCommand.Line(0D, content.Height, content.Width, 0D));
                if (falling) content.Commands.Add(LayoutCommand.Line(0D, 0D, content.Width, content.Height));
                return content;
            }
            double inset = Math.Max(2D, _options.RuleGap) * scale;
            var box = new LayoutBox(content.Width + inset * 2D, content.Height + inset * 2D, content.Baseline + inset);
            box.Add(content, inset, inset);
            box.Commands.Add(LayoutCommand.Rectangle(0D, 0D, box.Width, box.Height));
            return box;
        }

        private static LayoutBox CombineOnBaseline(LayoutBox left, LayoutBox right, double gap) {
            double baseline = Math.Max(left.Baseline, right.Baseline);
            double height = baseline + Math.Max(left.Height - left.Baseline, right.Height - right.Baseline);
            var box = new LayoutBox(left.Width + gap + right.Width, height, baseline);
            box.Add(left, 0D, baseline - left.Baseline);
            box.Add(right, left.Width + gap, baseline - right.Baseline);
            return box;
        }

        private static double Sum(double[] values) { double total = 0D; for (int index = 0; index < values.Length; index++) total += values[index]; return total; }
    }

    private enum LayoutCommandKind { Text, Line, Rectangle, Outline }

    private sealed class LayoutCommand {
        internal LayoutCommandKind Kind { get; private set; }
        internal string? Text { get; private set; }
        internal string? LogicalText { get; private set; }
        internal double X { get; private set; }
        internal double Y { get; private set; }
        internal double X2 { get; private set; }
        internal double Y2 { get; private set; }
        internal double Width { get; private set; }
        internal double Height { get; private set; }
        internal double FontSize { get; private set; }
        internal double Baseline { get; private set; }
        internal double Advance { get; private set; }
        internal double? RuleThickness { get; private set; }
        internal IReadOnlyList<OfficePathCommand>? Path { get; private set; }
        internal OfficeColor? Color { get; set; }
        /// <summary>Whether this is drawn past its box without making it larger, as in a smash.</summary>
        internal bool StandsOut { get; set; }
        internal double Top => Kind == LayoutCommandKind.Line ? Math.Min(Y, Y2) : Y;
        internal double Bottom => Kind == LayoutCommandKind.Line ? Math.Max(Y, Y2) : Y + Height;

        internal static LayoutCommand TextCommand(string text, double x, double y, double width, double height, double fontSize, double baseline, double advance, string? logicalText = null) =>
            new LayoutCommand { Kind = LayoutCommandKind.Text, Text = text, LogicalText = logicalText, X = x, Y = y, Width = width, Height = height, FontSize = fontSize, Baseline = baseline, Advance = advance };
        internal static LayoutCommand Line(double x1, double y1, double x2, double y2, double? thickness = null) =>
            new LayoutCommand { Kind = LayoutCommandKind.Line, X = x1, Y = y1, X2 = x2, Y2 = y2, RuleThickness = thickness };
        internal static LayoutCommand Rectangle(double x, double y, double width, double height) =>
            new LayoutCommand { Kind = LayoutCommandKind.Rectangle, X = x, Y = y, Width = width, Height = height };
        internal static LayoutCommand Outline(string text, double width, double height, double size,
            double baseline, IReadOnlyList<OfficePathCommand> path) => new LayoutCommand {
                Kind = LayoutCommandKind.Outline, Text = text, Width = width, Height = height,
                FontSize = size, Baseline = baseline, Path = path
            };
        internal LayoutCommand Translate(double x, double y) => new LayoutCommand {
            Kind = Kind, Text = Text, LogicalText = LogicalText, X = X + x, Y = Y + y, X2 = X2 + x, Y2 = Y2 + y,
            Width = Width, Height = Height, FontSize = FontSize, Baseline = Baseline, Advance = Advance, RuleThickness = RuleThickness, Path = Path, Color = Color, StandsOut = StandsOut
        };
    }

    private sealed class LayoutBox {
        internal LayoutBox(double width, double height, double baseline) {
            Width = Finite(width, nameof(width));
            Height = Finite(height, nameof(height));
            Baseline = Finite(baseline, nameof(baseline));
        }
        internal double Width { get; private set; }
        internal double Height { get; private set; }
        internal double Baseline { get; }
        internal double OverhangTop { get; private set; }
        internal double OverhangBottom { get; private set; }
        internal OfficeMathGlyphData? GlyphData { get; set; }
        internal int GlyphId { get; set; }
        internal double GlyphUnit { get; set; }
        internal double GlyphOrigin { get; set; }
        internal double GlyphAdvance { get; set; }
        internal double ItalicCorrection { get; set; }
        internal double? AccentAttachment { get; set; }
        internal bool LargeOperator { get; set; }
        internal double? LimitCenter { get; set; }
        internal List<LayoutCommand> Commands { get; } = new List<LayoutCommand>();

        /// <summary>Leaves room for the last digit that moves when a rule or glyph at the edge is placed on a canvas of this size.</summary>
        internal void AllowRounding() => (Width, Height) = (Width * (1D + 1E-12D), Height * (1D + 1E-12D));
        internal void Add(LayoutBox child, double x, double y) {
            for (int index = 0; index < child.Commands.Count; index++) {
                LayoutCommand command = child.Commands[index].Translate(x, y);
                Commands.Add(command);
                if (!command.StandsOut && command.Kind is LayoutCommandKind.Text or LayoutCommandKind.Outline) {
                    // Track the actual translated frames too: regrouping floating-point additions
                    // can otherwise put a last token just outside a tightly measured canvas.
                    Width = Finite(Math.Max(Width, command.X + command.Width), nameof(Width));
                    Height = Finite(Math.Max(Height, command.Y + command.Height), nameof(Height));
                }
            }
        }

        /// <summary>The box with room for everything that is drawn past it.</summary>
        internal LayoutBox Contain() {
            LayoutCommand[] loose = Commands.Where(command => command.StandsOut).ToArray();
            if (loose.Length == 0) return this;
            double top = Math.Min(0D, loose.Min(command => command.Top)), bottom = Math.Max(Height, loose.Max(command => command.Bottom));
            double width = Math.Max(Width, loose.Max(command => Math.Max(command.X + command.Width, command.X2)));
            var box = new LayoutBox(width, bottom - top, Baseline - top) { OverhangTop = -top, OverhangBottom = bottom - Height };
            box.Add(this, 0D, -top);
            return box;
        }

        // Measurement must reject nonfinite geometry even when no drawing is created.
        private static double Finite(double value, string parameterName) {
            if (double.IsNaN(value) || double.IsInfinity(value))
                throw new ArgumentOutOfRangeException(parameterName, "Mathematical layout must fit inside finite drawing bounds.");
            return value;
        }
    }
}
